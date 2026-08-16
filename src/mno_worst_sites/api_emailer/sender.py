"""Send report emails through the MNO NetOps Portal REST API.

This is the single email-sending module for the project. The daily pipeline
passes in the already-rendered HTML body and the freshly generated workbook;
this module only handles the API request shape and attachment upload.
"""

from __future__ import annotations

from pathlib import Path

import requests

MIME_BY_SUFFIX = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xlsb": "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
}
DEFAULT_MIME = "application/octet-stream"


def _recipient_list(value) -> str:
    if isinstance(value, str):
        return value.strip()
    return "; ".join(str(item).strip() for item in (value or []) if str(item).strip())


def send_report(e_cfg: dict, attachment: Path, subject: str, html_body: str) -> None:
    """POST a report email to the NetOps portal; raise on any non-200 response."""
    api = e_cfg["api"]
    attachment = Path(attachment)
    mime = MIME_BY_SUFFIX.get(attachment.suffix.lower(), DEFAULT_MIME)

    headers = {"Authorization": api["auth"]}
    if api.get("cookie"):
        headers["Cookie"] = api["cookie"]

    to = _recipient_list(e_cfg.get("to"))
    cc = _recipient_list(e_cfg.get("cc"))
    payload = {
        "content": html_body,
        "email_to": to,
        "title": subject,
        "data_type": "1",
    }
    if cc:
        payload["email_cc"] = cc

    with open(attachment, "rb") as fh:
        response = requests.post(
            api["url"],
            headers=headers,
            data=payload,
            files=[("attachment", (attachment.name, fh, mime))],
            timeout=120,
        )

    if response.status_code != 200:
        raise RuntimeError(
            f"Email send failed ({response.status_code}): {response.text[:300]}"
        )
    print(f"Email sent to {to}" + (f" (cc: {cc})" if cc else ""))
