"""Email the daily file via Gmail SMTP (free; needs a Gmail app password)."""
import os, smtplib, html
from email.message import EmailMessage


def send(xlsx_path, summary, notes):
    user, pwd = os.environ.get("GMAIL_USER"), os.environ.get("GMAIL_APP_PASSWORD")
    to = os.environ.get("MAIL_TO") or user
    if not user or not pwd:
        print("Email skipped: GMAIL_USER / GMAIL_APP_PASSWORD secrets not set.")
        return False
    s = summary
    rows = "".join(
        f"<tr><td style='padding:4px 8px;text-align:right'><b>{j['score']}</b></td>"
        f"<td style='padding:4px 8px'><a href='{html.escape(j['url'])}'>{html.escape(j['title'])}</a><br>"
        f"<span style='color:#5b6b75'>{html.escape(j['company'] or '')} · {html.escape(j['loc'] or '')}</span></td>"
        f"<td style='padding:4px 8px;color:#5b6b75'>{html.escape(j['lang'])}</td></tr>" for j in s["top"][:10])
    cats = ", ".join(f"{k}: {v}" for k, v in s["by_cat"].items())
    sites = ", ".join(f"{k}: {v}" for k, v in s["by_site"].items())
    note_html = "".join(f"<li>{html.escape(n)}</li>" for n in notes)
    body = f"""<div style="font-family:Arial,sans-serif;font-size:14px;color:#17232b">
<p><b>{s['total']} entry-level full-time jobs</b> ({s['country']}, last 24h) – {s['date']}</p>
<p>English-friendly: {s['english']} · Needing the local language (reference tab only): {s['local_ref']}<br>
Average match: {s['avg']} · Strong matches (70+): {s['strong']}<br>
Skipped (already sent earlier): {s['stats'].get('already_sent_on_earlier_day', 0)}<br>
By category: {cats}<br>By site: {sites}</p>
<p><b>Top 10 by match score</b></p><table style="border-collapse:collapse">{rows}</table>
{f'<p><b>Notes</b></p><ul>{note_html}</ul>' if notes else ''}
<p style="color:#5b6b75">Full list in the attached Excel file.</p></div>"""
    msg = EmailMessage()
    msg["Subject"] = f"{s['total']} entry-level jobs in {s['country']} – {s['date']}"
    msg["From"], msg["To"] = user, to
    msg.set_content(f"{s['total']} jobs. Open the attached Excel file.")
    msg.add_alternative(body, subtype="html")
    with open(xlsx_path, "rb") as f:
        msg.add_attachment(f.read(), maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=os.path.basename(xlsx_path))
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(user, pwd)
        smtp.send_message(msg)
    print(f"Email sent to {to}")
    return True
