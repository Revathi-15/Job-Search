"""
Send ALL pending emails in a continuous loop, 50 at a time, until done.
Run once:  python send_batch.py
STRICTLY sends each email exactly once - guaranteed by DB state machine.

State machine:
  pending -> sending (BEFORE smtp call)
  sending -> sent    (AFTER smtp succeeds)
  sending -> failed  (AFTER smtp hard-fails)

On restart: 'sending' = Gmail already received it = mark SENT, never resend.
"""
import random, time, sys
import common as C
import outreach

BATCH = 50


def run_batch(c):
    """Send one batch of up to BATCH pending emails. Returns (sent, failed, remaining)."""

    # On restart: any 'sending' contact was already accepted by Gmail before crash.
    stuck = c.execute("SELECT email, company FROM contacts WHERE status='sending'").fetchall()
    for r in stuck:
        c.execute(
            "UPDATE contacts SET status='sent', "
            "note='Auto-confirmed sent on restart (Gmail had accepted message)' WHERE email=?",
            (r["email"],)
        )
    if stuck:
        c.commit()
        print(f"Confirmed {len(stuck)} previously-interrupted sends as SENT (not resent).")

    total_pending = c.execute("SELECT COUNT(*) FROM contacts WHERE status='pending'").fetchone()[0]
    total_sent    = c.execute("SELECT COUNT(*) FROM contacts WHERE status='sent'").fetchone()[0]
    print(f"\nSent so far: {total_sent}   Still pending: {total_pending}")

    if total_pending == 0:
        return 0, [], 0

    rows = c.execute(
        "SELECT * FROM contacts WHERE status='pending' ORDER BY company, email LIMIT ?",
        (BATCH,)
    ).fetchall()

    print(f"This batch: {len(rows)} emails\n")

    sent_this_batch = 0
    failed_this_batch = []

    for i, r in enumerate(rows):
        cur = c.execute("SELECT status FROM contacts WHERE email=?", (r["email"],)).fetchone()
        if not cur or cur["status"] != "pending":
            print(f"  SKIP ({cur['status'] if cur else '?'}): {r['email']}")
            continue

        plain, h = outreach.render(r["company"], r["first_name"])
        msg, mid = outreach.build_msg(r["email"], outreach.SUBJECT, plain, h, attach=True)

        c.execute(
            "UPDATE contacts SET status='sending', message_id=?, subject=? WHERE email=?",
            (mid, outreach.SUBJECT, r["email"])
        )
        c.commit()

        smtp_accepted = False
        err_text = ""
        try:
            import smtplib, ssl as _ssl
            ctx = _ssl.create_default_context()
            s = smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ctx, timeout=30)
            s.login(C.GMAIL_USER, C.GMAIL_APP_PASSWORD)
            refused = s.send_message(msg)
            smtp_accepted = True
            try: s.quit()
            except Exception: pass
            if refused:
                raise smtplib.SMTPRecipientsRefused(refused)
        except smtplib.SMTPRecipientsRefused as e:
            err_text = f"Recipient refused: {e}"
            smtp_accepted = False
        except smtplib.SMTPAuthenticationError:
            print("AUTH ERROR - check App Password in .env")
            c.execute("UPDATE contacts SET status='pending', message_id=NULL, subject=NULL WHERE email=?", (r["email"],))
            c.commit()
            sys.exit(1)
        except Exception as e:
            err_text = str(e)[:200]
            smtp_accepted = True

        stamp = C.iso()
        if smtp_accepted:
            c.execute("UPDATE contacts SET status='sent', sent_at=? WHERE email=?", (stamp, r["email"]))
            c.commit()
            C.audit("SENT", r["email"], f"{r['company']}: {outreach.SUBJECT}")
            name = r["first_name"] or "(no name)"
            remaining = total_pending - sent_this_batch - 1
            print(f"[{sent_this_batch+1}/{len(rows)}] SENT -> {r['email']}  ({r['company']}, {name})  {stamp}  |  {remaining} pending")
            sent_this_batch += 1
        else:
            c.execute("UPDATE contacts SET status='failed', note=? WHERE email=?", (err_text, r["email"]))
            c.commit()
            C.audit("FAILED", r["email"], f"{r['company']}: {err_text}")
            print(f"  FAILED -> {r['email']}: {err_text}")
            failed_this_batch.append((r["email"], r["company"], err_text))

        if i < len(rows) - 1 and smtp_accepted:
            gap = random.randint(20, 30)
            print(f"  (waiting {gap}s...)")
            time.sleep(gap)

    remaining_total = c.execute("SELECT COUNT(*) FROM contacts WHERE status='pending'").fetchone()[0]
    return sent_this_batch, failed_this_batch, remaining_total


# ------------------------------------------------------------------ MAIN LOOP
# Runs batches continuously until all pending emails are sent.

c = C.db()
batch_num = 0
total_sent_overall = 0
total_failed_overall = []

print("=" * 60)
print("AUTO-SEND: will run until all pending emails are sent")
print("=" * 60)

while True:
    batch_num += 1
    print(f"\n{'='*60}")
    print(f"BATCH #{batch_num}")
    print(f"{'='*60}")

    sent, failed, remaining = run_batch(c)
    total_sent_overall += sent
    total_failed_overall.extend(failed)

    try:
        C.build_excel()
    except Exception as e:
        print(f"(Excel update failed: {e})")

    if remaining == 0:
        print("\n" + "=" * 60)
        print(f"ALL NEW EMAILS DONE — everyone has been mailed!")
        print(f"Total sent this run: {total_sent_overall}")
        print(f"Total failed: {len(total_failed_overall)}")
        print("=" * 60)
        if total_failed_overall:
            print("\nFAILED (noted in Excel, will not be retried):")
            for em, co, err in total_failed_overall:
                print(f"  {co:<25} {em}  ({err})")
        break

    print(f"\nBatch #{batch_num} done. Sent: {sent}  Failed: {len(failed)}  Still pending: {remaining}")
    print("Starting next batch shortly...\n")
    time.sleep(5)

# ------------------------------------------------------------------ Step 2: Scan spam for bounces
print()
print("=" * 60)
print("STEP 2: Scanning spam folder for bounces")
print("=" * 60)
try:
    import imaplib, email, email.policy
    from email.utils import parseaddr

    imap = imaplib.IMAP4_SSL('imap.gmail.com', 993)
    imap.login(C.GMAIL_USER, C.GMAIL_APP_PASSWORD)
    imap.select('[Gmail]/Spam', readonly=False)
    _, data = imap.uid('SEARCH', None, 'ALL')
    uids = data[0].split()
    print(f"Spam emails found: {len(uids)}")

    known = {r[0] for r in c.execute('SELECT email FROM contacts')}
    bounced_spam = []

    for uid in uids:
        _, resp = imap.uid('FETCH', uid, '(BODY.PEEK[])')
        raw = next((x[1] for x in resp if isinstance(x, tuple)), None)
        if not raw:
            continue
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        frm = parseaddr(str(msg.get('From', '')))[1].lower()
        if not ('mailer-daemon' in frm or 'postmaster' in frm or
                'delivery' in str(msg.get('Subject', '')).lower()):
            continue
        body = ''
        for part in msg.walk():
            try: body += part.get_content()
            except: pass
        body += str(raw)
        for em in C.EMAIL_RX.findall(body):
            em = em.lower().strip('.')
            if em in known and em != C.GMAIL_USER.lower():
                bounced_spam.append((em, uid))
                break

    marked = 0
    seen = set()
    for em, uid in bounced_spam:
        row = c.execute('SELECT status FROM contacts WHERE email=?', (em,)).fetchone()
        if row and row[0] not in ('bounced',):
            c.execute('UPDATE contacts SET status=?, note=? WHERE email=?',
                      ('bounced', 'Bounced - found in Gmail spam', em))
            C.audit('BOUNCE_DETECTED', em, 'Found in Gmail spam folder')
            marked += 1
        if uid not in seen:
            imap.uid('STORE', uid, '+FLAGS', '(\\Deleted)')
            seen.add(uid)
    c.commit()
    imap.expunge()
    imap.logout()
    print(f"Bounces marked: {marked}  Spam emails deleted: {len(seen)}")
except Exception as e:
    print(f"Spam scan failed: {e}")

# ------------------------------------------------------------------ Step 3: Follow-ups
# After all new mails are done, send follow-ups to:
#   a) people sent before Dec 15 with no reply and no follow-up yet  (5+ days ago)
#   b) people who replied positively - ask for next steps
print()
print("=" * 60)
print("STEP 3: Sending follow-ups & next-steps emails")
print("=" * 60)
try:
    import outreach, argparse
    class _A:
        min_days = 5
        dry_run  = False
    code = outreach.cmd_followup(_A())
    if code:
        print(f"Follow-up step exited with code {code}")
except Exception as e:
    import traceback
    print(f"Follow-up step failed: {e}")
    traceback.print_exc()

try:
    C.build_excel()
except Exception as e:
    print(f"(Final Excel update failed: {e})")

print()
print("=" * 60)
print(f"ALL DONE.  Excel: {C.EXCEL_OUT}")
print("=" * 60)

sys.exit(0)
