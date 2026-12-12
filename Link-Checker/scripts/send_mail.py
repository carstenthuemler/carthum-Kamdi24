#!/usr/bin/env python3
"""
Send an email (with optional file attachment) via macOS Apple Mail using osascript.
"""

from __future__ import annotations

import argparse
from pathlib import Path
import subprocess
import sys


APPLESCRIPT = r'''
on run argv
    set recipientAddr to item 1 of argv
    set subjectText to item 2 of argv
    set bodyText to item 3 of argv
    set attachmentPath to item 4 of argv
    set senderAddr to item 5 of argv
    set sendMode to item 6 of argv

    tell application "Mail"
        set newMessage to make new outgoing message with properties {subject:subjectText, content:bodyText & return & return, visible:(sendMode is not "send")}
        tell newMessage
            if senderAddr is not "" then
                set sender to senderAddr
            end if
            make new to recipient at end of to recipients with properties {address:recipientAddr}
            if attachmentPath is not "" then
                set attachAlias to (POSIX file attachmentPath) as alias
                tell content
                    make new attachment with properties {file name:attachAlias} at after the last paragraph
                end tell
            end if
        end tell
        if sendMode is "send" then
            delay 1
            send newMessage
        else
            activate
        end if
    end tell
end run
'''


def send_via_apple_mail(
    to_addr: str,
    subject: str,
    body: str,
    attachment: Path | None = None,
    sender: str = "",
    draft_only: bool = False,
) -> None:
    if not to_addr.strip():
        raise ValueError("Empfänger-E-Mail-Adresse fehlt.")

    attach_str = ""
    if attachment is not None:
        resolved = attachment.expanduser().resolve()
        if not resolved.is_file():
            raise FileNotFoundError(f"Anhang nicht gefunden: {resolved}")
        attach_str = str(resolved)

    mode = "draft" if draft_only else "send"
    cmd = [
        "osascript",
        "-e",
        APPLESCRIPT,
        to_addr.strip(),
        subject,
        body,
        attach_str,
        sender.strip(),
        mode,
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"Apple Mail Fehler (Exit {proc.returncode}): {err}")


def main() -> int:
    ap = argparse.ArgumentParser(description="Sendet eine Mail mit Anhang über macOS Apple Mail.")
    ap.add_argument("--to", required=True, help="Empfänger-E-Mail-Adresse")
    ap.add_argument("--subject", required=True, help="Betreff")
    ap.add_argument("--body", default="", help="Mail-Text")
    ap.add_argument("--body-file", help="Optional: Pfad zu einer Textdatei für den Mail-Text")
    ap.add_argument("--attachment", help="Optional: Pfad zur Anhangsdatei (z. B. .xlsx)")
    ap.add_argument("--sender", default="", help="Optional: Absender-Adresse (Apple-Mail-Konto)")
    ap.add_argument("--draft", action="store_true", help="Nur als Entwurf öffnen statt direkt zu senden")
    args = ap.parse_args()

    body = args.body
    if args.body_file:
        body = Path(args.body_file).read_text(encoding="utf-8")

    attachment = Path(args.attachment) if args.attachment else None
    try:
        send_via_apple_mail(
            to_addr=args.to,
            subject=args.subject,
            body=body,
            attachment=attachment,
            sender=args.sender,
            draft_only=args.draft,
        )
    except Exception as exc:
        print(f"Fehler beim Mail-Versand: {exc}", file=sys.stderr)
        return 1

    action = "als Entwurf in Apple Mail geöffnet" if args.draft else "über Apple Mail versendet"
    print(f"Mail erfolgreich {action} (Empfänger: {args.to}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
