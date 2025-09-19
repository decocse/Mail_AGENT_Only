#!/usr/bin/env python3
"""
mail_agent_company_only.py

Minimal mail agent that delegates *everything* to your company LLM API.
- No RAG, no embeddings, no indexing.
- Supports either a company client Python module (set COMPANY_CLIENT_MODULE)
  or a generic HTTP POST to COMPANY_API_URL (set COMPANY_API_KEY if needed).
- Uses IMAP to read unread messages and SMTP to reply (works with Outlook/Office365
  via IMAP/SMTP). If your org prefers Microsoft Graph, I can add that later.

Usage:
  - Configure environment variables (see README at top of file).
  - Run: python mail_agent_company_only.py run-mail   (single pass)
         python mail_agent_company_only.py daemon     (polling loop)

"""

from __future__ import annotations
import os
import sys
import time
import json
import email
import imaplib
import smtplib
import traceback
import importlib
from pathlib import Path
from typing import Optional, Tuple
from email.message import EmailMessage
from email.header import decode_header, make_header

# Optional HTTP client
try:
    import requests
except Exception:
    requests = None

# dotenv convenience
try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

# ---------------- Config (environment variables) ----------------
# Company backend
COMPANY_CLIENT_MODULE = os.environ.get("COMPANY_CLIENT_MODULE")  # e.g. mycompany.llm_client
COMPANY_API_URL = os.environ.get("COMPANY_API_URL")              # e.g. https://internal-llm.company.com/generate
COMPANY_API_KEY = os.environ.get("COMPANY_API_KEY")
COMPANY_MODEL = os.environ.get("COMPANY_MODEL")                  # optional model identifier

# IMAP/SMTP (Outlook defaults shown)
IMAP_HOST = os.environ.get("IMAP_HOST", "outlook.office365.com")
IMAP_PORT = int(os.environ.get("IMAP_PORT", "993"))
IMAP_USER = os.environ.get("IMAP_USER")
IMAP_PASS = os.environ.get("IMAP_PASS")
SMTP_HOST = os.environ.get("SMTP_HOST", "smtp.office365.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER = os.environ.get("SMTP_USER")
SMTP_PASS = os.environ.get("SMTP_PASS")

FROM_NAME = os.environ.get("FROM_NAME", "Mail Agent")
MAIL_POLL_INTERVAL = int(os.environ.get("MAIL_POLL_INTERVAL", "30"))
MAIL_PROCESS_LIMIT = int(os.environ.get("MAIL_PROCESS_LIMIT", "10"))

# ---------------- Helpers ----------------
def _decode_mime_words(s: bytes | str) -> str:
    if isinstance(s, bytes):
        try:
            s = s.decode("utf-8")
        except Exception:
            s = s.decode("latin1", errors="ignore")
    return str(make_header(decode_header(s)))


def extract_text_from_email(msg: email.message.Message) -> str:
    # Prefer plain text, fallback to stripping HTML tags
    parts = []
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition") or "")
            if ctype == "text/plain" and "attachment" not in disp:
                payload = part.get_payload(decode=True)
                if payload:
                    parts.append(payload.decode(part.get_content_charset("utf-8"), errors="ignore"))
                    break
        else:
            for part in msg.walk():
                if part.get_content_type() == "text/html" and "attachment" not in (part.get("Content-Disposition") or ""):
                    payload = part.get_payload(decode=True)
                    if payload:
                        html = payload.decode(part.get_content_charset("utf-8"), errors="ignore")
                        text = __strip_html(html)
                        parts.append(text)
                        break
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            parts.append(payload.decode(msg.get_content_charset("utf-8"), errors="ignore"))
    return "\n\n".join(parts).strip()


def __strip_html(html: str) -> str:
    import re
    text = re.sub(r"<script.*?>.*?</script>", "", html, flags=re.S | re.I)
    text = re.sub(r"<style.*?>.*?</style>", "", text, flags=re.S | re.I)
    text = re.sub(r"<[^>]+>", "", text)
    return text

# ---------------- Company backend invocations ----------------
def _call_company_client(prompt: str, **kwargs) -> Tuple[bool, str]:
    """Try to import COMPANY_CLIENT_MODULE and call generate/chat methods."""
    if not COMPANY_CLIENT_MODULE:
        return False, "(no company client module configured)"
    try:
        mod = importlib.import_module(COMPANY_CLIENT_MODULE)
    except Exception as e:
        return False, f"import failed: {e}"
    # Try common APIs
    try:
        if hasattr(mod, "generate"):
            out = mod.generate(prompt, **kwargs)
            if isinstance(out, str):
                return True, out
            if isinstance(out, dict):
                return True, out.get("text") or out.get("generated_text") or json.dumps(out)
            return True, str(out)
        if hasattr(mod, "chat"):
            # chat(messages=[{role:user, content:...}], **kwargs)
            messages = [{"role": "user", "content": prompt}]
            out = mod.chat(messages=messages, **kwargs)
            if isinstance(out, dict):
                # try to extract text
                if out.get("choices"):
                    c = out["choices"][0]
                    return True, c.get("message", {}).get("content") or c.get("text") or str(c)
                if out.get("text"):
                    return True, out.get("text")
            return True, str(out)
    except Exception as e:
        return False, f"client call error: {e}"
    return False, "client module has no supported API"


def _call_company_api(prompt: str, timeout: int = 30, **kwargs) -> Tuple[bool, str]:
    """POST to COMPANY_API_URL with flexible payload shapes."""
    if not COMPANY_API_URL:
        return False, "(no COMPANY_API_URL configured)"
    if requests is None:
        return False, "requests library not installed"

    headers = {"Content-Type": "application/json"}
    if COMPANY_API_KEY:
        headers["Authorization"] = f"Bearer {COMPANY_API_KEY}"
        headers["X-API-KEY"] = COMPANY_API_KEY

    payloads = [
        {"prompt": prompt, "model": COMPANY_MODEL},
        {"input": prompt, "model": COMPANY_MODEL},
        {"messages": [{"role": "user", "content": prompt}], "model": COMPANY_MODEL},
    ]

    last_err = None
    for p in payloads:
        try:
            resp = requests.post(COMPANY_API_URL, json=p, headers=headers, timeout=timeout)
        except Exception as e:
            last_err = f"request failed: {e}"
            continue
        text = resp.text or ""
        try:
            j = resp.json()
        except Exception:
            if text:
                return True, text
            last_err = f"empty non-json response: status {resp.status_code}"
            continue
        # try common shapes
        if isinstance(j, dict):
            if j.get("text"):
                return True, j.get("text")
            if j.get("generated_text"):
                return True, j.get("generated_text")
            if j.get("result"):
                return True, str(j.get("result"))
            if j.get("choices"):
                c = j.get("choices")[0]
                if isinstance(c, dict):
                    if c.get("message") and isinstance(c.get("message"), dict):
                        return True, c.get("message").get("content", "")
                    if c.get("text"):
                        return True, c.get("text")
            # fallback: return first string value
            for v in j.values():
                if isinstance(v, str) and v.strip():
                    return True, v.strip()
        if isinstance(j, list) and j:
            first = j[0]
            if isinstance(first, dict):
                if first.get("generated_text"):
                    return True, first.get("generated_text")
                if first.get("text"):
                    return True, first.get("text")
            if isinstance(first, str):
                return True, first
        last_err = f"unrecognized json response: {j}"
    return False, last_err or "all attempts failed"


def generate_reply_via_company(prompt: str) -> Tuple[bool, str]:
    # Try python client module first, then generic HTTP API
    ok, out = _call_company_client(prompt)
    if ok:
        return True, out
    ok, out = _call_company_api(prompt)
    if ok:
        return True, out
    return False, out

# ---------------- Email send/receive ----------------
def send_email_reply(to_addr: str, subject: str, body: str, in_reply_to: Optional[str] = None):
    msg = EmailMessage()
    msg["From"] = f"{FROM_NAME} <{SMTP_USER}>"
    msg["To"] = to_addr
    msg["Subject"] = subject
    if in_reply_to:
        msg["In-Reply-To"] = in_reply_to
    msg.set_content(body)
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as s:
        s.starttls()
        s.login(SMTP_USER, SMTP_PASS)
        s.send_message(msg)


def process_unseen_mail_once():
    # Basic sanity checks
    if not all([IMAP_HOST, IMAP_USER, IMAP_PASS, SMTP_HOST, SMTP_USER, SMTP_PASS]):
        print("Missing IMAP/SMTP environment variables. Set IMAP_USER/IMAP_PASS and SMTP_USER/SMTP_PASS.")
        return

    try:
        M = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
        M.login(IMAP_USER, IMAP_PASS)
        M.select("INBOX")

        typ, data = M.search(None, 'UNSEEN')
        if typ != "OK":
            print("IMAP search failed:", typ)
            M.logout()
            return
        uids = data[0].split()
        if not uids:
            print("No unread messages.")
            M.logout()
            return

        print(f"Processing up to {MAIL_PROCESS_LIMIT} unread message(s).")
        for uid in uids[:MAIL_PROCESS_LIMIT]:
            try:
                typ, msg_data = M.fetch(uid, "(RFC822)")
                if typ != "OK":
                    print("Failed to fetch", uid)
                    continue
                raw = msg_data[0][1]
                parsed = email.message_from_bytes(raw)
                subject = _decode_mime_words(parsed.get("Subject", ""))
                from_addr = email.utils.parseaddr(parsed.get("From", ""))[1]
                in_reply_to = parsed.get("Message-ID")
                body_text = extract_text_from_email(parsed)
                print(f"Mail from {from_addr} subject='{subject}'")

                prompt = f"Email subject: {subject}\n\nEmail body:\n{body_text}\n\nPlease write a helpful professional reply to this email." 

                ok, answer = generate_reply_via_company(prompt)
                if not ok:
                    print("Company generation failed:", answer)
                    M.store(uid, "+FLAGS", "\\Seen")
                    continue

                reply_subject = f"Re: {subject}" if subject else "Re: your message"
                send_email_reply(to_addr=from_addr, subject=reply_subject, body=answer, in_reply_to=in_reply_to)
                M.store(uid, "+FLAGS", "\\Seen")
                print(f"Replied to {from_addr}")

            except Exception as e:
                print("Error processing message:", e)
                traceback.print_exc()

        M.logout()
    except Exception as e:
        print("Mail processing error:", e)
        traceback.print_exc()

# ---------------- CLI ----------------
def cmd_run_mail_once():
    process_unseen_mail_once()


def cmd_daemon():
    print(f"Starting mail daemon (poll every {MAIL_POLL_INTERVAL}s). Ctrl-C to stop.")
    try:
        while True:
            process_unseen_mail_once()
            time.sleep(MAIL_POLL_INTERVAL)
    except KeyboardInterrupt:
        print("Daemon stopped by user.")


def print_help():
    print("Usage: python mail_agent_company_only.py [run-mail|daemon]")
    print("Environment variables required: IMAP_USER, IMAP_PASS, SMTP_USER, SMTP_PASS, and either COMPANY_CLIENT_MODULE or COMPANY_API_URL.")


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print_help()
        sys.exit(1)
    cmd = sys.argv[1].lower()
    if cmd == "run-mail":
        cmd_run_mail_once()
    elif cmd == "daemon":
        cmd_daemon()
    else:
        print_help()