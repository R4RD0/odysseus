"""Microsoft Graph mail helpers for Exchange Online / Outlook accounts."""

from __future__ import annotations

import base64
import email.utils
import html
import os
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import quote

import httpx

from src.secret_storage import decrypt, encrypt

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
LOGIN_BASE = "https://login.microsoftonline.com"
DEFAULT_SCOPES = "offline_access User.Read Mail.ReadWrite Mail.Send"
ROOT_DIR = Path(__file__).resolve().parents[1]
ENV_PATH = ROOT_DIR / ".env"


class GraphMailError(RuntimeError):
    pass


def client_id() -> str:
    return (os.getenv("MICROSOFT_GRAPH_CLIENT_ID") or os.getenv("MS_GRAPH_CLIENT_ID") or "").strip()


def tenant() -> str:
    return (os.getenv("MICROSOFT_GRAPH_TENANT") or "").strip()


def scopes() -> str:
    return (os.getenv("MICROSOFT_GRAPH_SCOPES") or DEFAULT_SCOPES).strip()


def setup_info() -> dict[str, Any]:
    """Return guided setup data for the Microsoft app registration."""
    return {
        "configured": bool(client_id()),
        "client_id": client_id(),
        "tenant": tenant(),
        "tenant_required": True,
        "scopes": DEFAULT_SCOPES.split(),
        "portal_url": "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade",
        "quickstart_url": "https://learn.microsoft.com/entra/identity-platform/quickstart-register-app",
        "redirect_uri": "https://login.microsoftonline.com/common/oauth2/nativeclient",
        "app_name": "Odysseus Mail",
        "admin_note": "Exchange / Microsoft 365 is for tenant-managed work or advanced setups. Personal outlook.com accounts should use the Outlook IMAP option instead.",
        "platform": "Mobile and desktop applications",
        "account_type": "Accounts in this organizational directory only (single tenant)",
        "permission_type": "Delegated permissions",
        "secret_required": False,
        "troubleshooting": [
            "AADSTS7000218 means the app is still configured as a Web/confidential client. Do not create a client secret for Odysseus.",
            "In the app registration, open Authentication.",
            "Add a Mobile and desktop applications platform if it is missing.",
            "Use redirect URI https://login.microsoftonline.com/common/oauth2/nativeclient.",
            "Under Advanced settings, set Allow public client flows to Yes.",
            "Save the app registration, then run Connect Microsoft again.",
        ],
        "manifest": {
            "isFallbackPublicClient": True,
            "publicClient": {
                "redirectUris": [
                    "https://login.microsoftonline.com/common/oauth2/nativeclient"
                ]
            },
            "requiredResourceAccess": [
                {
                    "resourceAppId": "00000003-0000-0000-c000-000000000000",
                    "resourceAccess": [
                        {"id": "570282fd-fa5c-430d-a7fd-fc8dc98a9dca", "type": "Scope"},
                        {"id": "024d486e-b451-40bb-833d-3e66d98c5c73", "type": "Scope"},
                        {"id": "e383f46e-2787-4529-855e-0e479a3ffac0", "type": "Scope"},
                        {"id": "7427e0e9-2fba-42fe-b0c0-848c9e6a8182", "type": "Scope"},
                    ],
                }
            ],
        },
        "steps": [
            "Open Microsoft Entra app registrations.",
            "Click + New registration.",
            "Name it Odysseus Mail, or any name you prefer.",
            "Set Supported account types to Accounts in this organizational directory only (single tenant).",
            "Under Redirect URI, choose platform Mobile and desktop applications.",
            "Paste redirect URI: https://login.microsoftonline.com/common/oauth2/nativeclient.",
            "Open the app registration's Authentication page. Under Advanced settings, set Allow public client flows to Yes and save.",
            "Open API permissions, click Add a permission, choose Microsoft Graph, then Delegated permissions.",
            "Add delegated permissions: User.Read, Mail.ReadWrite, Mail.Send, offline_access.",
            "Click Grant admin consent for this tenant using a Global Administrator or equivalent privileged account.",
            "Open Overview and copy both Application (client) ID and Directory (tenant) ID into Odysseus.",
        ],
    }


def _validate_single_tenant_authority(tenant_value: str) -> str:
    ten = (tenant_value or "").strip()
    if not ten:
        raise GraphMailError("Directory (tenant) ID is required for a single-tenant Microsoft app registration.")
    if ten.lower() in {"common", "organizations", "consumers"}:
        raise GraphMailError("Use the Directory (tenant) ID from Entra Overview, not 'common'. 'common' is for multi-tenant authority flows.")
    return ten


def save_local_config(client_id_value: str, tenant_value: str = "") -> dict[str, Any]:
    """Persist non-secret Microsoft OAuth config to .env and this process."""
    cid = (client_id_value or "").strip()
    ten = _validate_single_tenant_authority(tenant_value)
    if not cid:
        raise GraphMailError("Client ID is required.")
    updates = {
        "MICROSOFT_GRAPH_CLIENT_ID": cid,
        "MICROSOFT_GRAPH_TENANT": ten,
    }
    lines = []
    if ENV_PATH.exists():
        lines = ENV_PATH.read_text(encoding="utf-8").splitlines()
    seen = set()
    out = []
    for line in lines:
        stripped = line.strip()
        matched = False
        for key, value in updates.items():
            if stripped.startswith(f"{key}=") or stripped.startswith(f"# {key}=") or stripped.startswith(f"#{key}="):
                out.append(f"{key}={value}")
                os.environ[key] = value
                seen.add(key)
                matched = True
                break
        if not matched:
            out.append(line)
    missing = [k for k in updates if k not in seen]
    if missing:
        if out and out[-1].strip():
            out.append("")
        out.append("# Microsoft Graph mail (Exchange Online / Outlook OAuth)")
        for key in missing:
            out.append(f"{key}={updates[key]}")
            os.environ[key] = updates[key]
    tmp = ENV_PATH.with_suffix(".env.tmp")
    tmp.write_text("\n".join(out).rstrip() + "\n", encoding="utf-8")
    tmp.replace(ENV_PATH)
    return setup_info()


def is_graph_account(cfg_or_row: Any) -> bool:
    provider = getattr(cfg_or_row, "provider", None)
    if provider is None and isinstance(cfg_or_row, dict):
        provider = cfg_or_row.get("provider")
    return str(provider or "").lower() in {"microsoft_graph", "outlook_graph", "graph"}


def _token_url() -> str:
    return f"{LOGIN_BASE}/{tenant()}/oauth2/v2.0/token"


def _device_url() -> str:
    return f"{LOGIN_BASE}/{tenant()}/oauth2/v2.0/devicecode"


def start_device_flow() -> dict[str, Any]:
    cid = client_id()
    if not cid:
        raise GraphMailError("Set MICROSOFT_GRAPH_CLIENT_ID in .env before connecting Microsoft mail.")
    _validate_single_tenant_authority(tenant())
    with httpx.Client(timeout=20) as client:
        r = client.post(_device_url(), data={"client_id": cid, "scope": scopes()})
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))
    data = r.json()
    return {
        "device_code": data.get("device_code"),
        "user_code": data.get("user_code"),
        "verification_uri": data.get("verification_uri") or data.get("verification_url"),
        "verification_uri_complete": data.get("verification_uri_complete"),
        "expires_in": data.get("expires_in"),
        "interval": data.get("interval", 5),
        "message": data.get("message"),
    }


def complete_device_flow(device_code: str) -> dict[str, Any]:
    cid = client_id()
    if not cid:
        raise GraphMailError("Set MICROSOFT_GRAPH_CLIENT_ID in .env before connecting Microsoft mail.")
    with httpx.Client(timeout=20) as client:
        r = client.post(
            _token_url(),
            data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": cid,
                "device_code": device_code,
            },
        )
    data = r.json() if r.content else {}
    if r.status_code >= 400:
        err = data.get("error")
        if err in {"authorization_pending", "slow_down"}:
            return {"pending": True, "error": err, "error_description": data.get("error_description", "")}
        desc = data.get("error_description") or data.get("error") or r.text[:200]
        if "AADSTS7000218" in desc or "client_assertion" in desc or "client_secret" in desc:
            raise GraphMailError(
                "Microsoft says this app requires a client secret. For Odysseus, fix the app registration instead: "
                "Authentication -> add/select Mobile and desktop applications, redirect URI "
                "https://login.microsoftonline.com/common/oauth2/nativeclient, then set Advanced settings -> "
                "Allow public client flows to Yes. Do not add a client secret."
            )
        raise GraphMailError(desc)
    return data


def _graph_error(response: httpx.Response) -> str:
    try:
        data = response.json()
        err = data.get("error") or {}
        if isinstance(err, dict):
            return err.get("message") or err.get("code") or response.text[:200]
        return str(err) or response.text[:200]
    except Exception:
        return response.text[:200] or f"HTTP {response.status_code}"


def _save_refresh_token(account_id: str, refresh_token: str, access_token: str = "", expires_in: int = 0) -> None:
    from core.database import EmailAccount, SessionLocal

    db = SessionLocal()
    try:
        row = db.get(EmailAccount, account_id)
        if not row:
            raise GraphMailError("Account not found")
        row.oauth_refresh_token = encrypt(refresh_token)
        if access_token:
            row.oauth_access_token = encrypt(access_token)
        row.oauth_expires_at = int(time.time()) + int(expires_in or 0) - 60 if expires_in else 0
        db.commit()
    finally:
        db.close()


def hydrate_account_from_tokens(account_id: str, token_data: dict[str, Any]) -> dict[str, Any]:
    refresh_token = token_data.get("refresh_token") or ""
    access_token = token_data.get("access_token") or ""
    if not refresh_token or not access_token:
        raise GraphMailError("Microsoft did not return the required OAuth tokens.")
    _save_refresh_token(account_id, refresh_token, access_token, int(token_data.get("expires_in") or 0))
    me = graph_get(access_token, "/me?$select=displayName,mail,userPrincipalName")
    address = me.get("mail") or me.get("userPrincipalName") or ""
    display = me.get("displayName") or address or "Microsoft Exchange"
    return {"display_name": display, "address": address}


def access_token_for_account(account_id: str) -> str:
    from core.database import EmailAccount, SessionLocal

    db = SessionLocal()
    try:
        row = db.get(EmailAccount, account_id)
        if not row:
            raise GraphMailError("Account not found")
        token = decrypt(getattr(row, "oauth_access_token", "") or "")
        expires_at = int(getattr(row, "oauth_expires_at", 0) or 0)
        if token and expires_at > int(time.time()) + 60:
            return token
        refresh_token = decrypt(getattr(row, "oauth_refresh_token", "") or "")
        if not refresh_token:
            raise GraphMailError("Microsoft account is not connected. Reconnect it in Settings.")
        cid = client_id()
        if not cid:
            raise GraphMailError("Set MICROSOFT_GRAPH_CLIENT_ID in .env before using Microsoft mail.")
        with httpx.Client(timeout=20) as client:
            r = client.post(
                _token_url(),
                data={
                    "grant_type": "refresh_token",
                    "client_id": cid,
                    "refresh_token": refresh_token,
                    "scope": scopes(),
                },
            )
        if r.status_code >= 400:
            raise GraphMailError(_graph_error(r))
        data = r.json()
        new_access = data.get("access_token") or ""
        new_refresh = data.get("refresh_token") or refresh_token
        row.oauth_access_token = encrypt(new_access)
        row.oauth_refresh_token = encrypt(new_refresh)
        row.oauth_expires_at = int(time.time()) + int(data.get("expires_in") or 3600) - 60
        db.commit()
        return new_access
    finally:
        db.close()


def graph_get(token: str, path_or_url: str) -> dict[str, Any]:
    url = path_or_url if path_or_url.startswith("https://") else GRAPH_BASE + path_or_url
    with httpx.Client(timeout=30) as client:
        r = client.get(url, headers={"Authorization": f"Bearer {token}", "Prefer": 'outlook.body-content-type="html"'})
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))
    return r.json()


def graph_get_search(token: str, path_or_url: str) -> dict[str, Any]:
    url = path_or_url if path_or_url.startswith("https://") else GRAPH_BASE + path_or_url
    headers = {
        "Authorization": f"Bearer {token}",
        "ConsistencyLevel": "eventual",
        "Prefer": 'outlook.body-content-type="text"',
    }
    with httpx.Client(timeout=30) as client:
        r = client.get(url, headers=headers)
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))
    return r.json()


def graph_post(token: str, path: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
    with httpx.Client(timeout=30) as client:
        r = client.post(GRAPH_BASE + path, headers={"Authorization": f"Bearer {token}"}, json=payload or {})
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))
    return r.json() if r.content else {}


def graph_patch(token: str, path: str, payload: dict[str, Any]) -> dict[str, Any]:
    with httpx.Client(timeout=30) as client:
        r = client.patch(GRAPH_BASE + path, headers={"Authorization": f"Bearer {token}"}, json=payload)
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))
    return r.json() if r.content else {}


def graph_delete(token: str, path: str) -> None:
    with httpx.Client(timeout=30) as client:
        r = client.delete(GRAPH_BASE + path, headers={"Authorization": f"Bearer {token}"})
    if r.status_code >= 400:
        raise GraphMailError(_graph_error(r))


def list_messages(account_id: str, folder: str, limit: int, offset: int, filter_: str = "all") -> dict[str, Any]:
    token = access_token_for_account(account_id)
    folder_id = _folder_to_graph(folder)
    params = [
        "$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,hasAttachments,isRead,flag,importance,internetMessageId,bodyPreview",
        "$orderby=receivedDateTime desc",
        f"$top={max(1, min(int(limit or 50), 100))}",
        f"$skip={max(0, int(offset or 0))}",
    ]
    filters = []
    if filter_ == "unread":
        filters.append("isRead eq false")
    elif filter_ == "favorites":
        filters.append("flag/flagStatus eq 'flagged'")
    if filters:
        params.append("$filter=" + " and ".join(filters))
    data = graph_get(token, f"/me/mailFolders/{folder_id}/messages?" + "&".join(params))
    messages = [_message_summary(m) for m in data.get("value", [])]
    page_size = max(1, min(int(limit or 50), 100))
    next_token = str(offset + page_size) if len(messages) >= page_size else ""
    return {"emails": messages, "total": len(messages), "folder": folder, "nextPageToken": next_token}


def search_messages(
    account_id: str,
    query: str = "",
    folders: list[str] | None = None,
    max_results: int = 20,
    start: str = "",
    end: str = "",
    sender: str = "",
    page_token: str = "",
) -> dict[str, Any]:
    token = access_token_for_account(account_id)
    limit = max(1, min(int(max_results or 20), 50))
    search_text = " ".join(part for part in ((sender or "").strip(), (query or "").strip()) if part)
    if page_token:
        try:
            url = base64.urlsafe_b64decode(page_token.encode("ascii")).decode("utf-8")
            data = graph_get_search(token, url)
        except Exception:
            data = graph_get_search(token, page_token)
    else:
        params = [
            "$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,hasAttachments,isRead,flag,importance,internetMessageId,bodyPreview,parentFolderId",
            f"$top={limit}",
        ]
        if search_text:
            params.append("$search=" + quote(f'"{search_text.replace(chr(34), " ")}"', safe=""))
        else:
            params.append("$orderby=receivedDateTime desc")
        data = graph_get_search(token, "/me/messages?" + "&".join(params))

    start_s = (start or "").strip()[:10]
    end_s = (end or "").strip()[:10]
    sender_s = (sender or "").strip().lower()
    results = []
    for msg in data.get("value", []):
        item = _message_summary(msg)
        item["folder"] = msg.get("parentFolderId") or ""
        item["snippet"] = msg.get("bodyPreview") or ""
        if sender_s and sender_s not in (item.get("from_name", "") + " " + item.get("from_address", "")).lower():
            continue
        day = (item.get("date") or "")[:10]
        if start_s and day and day < start_s:
            continue
        if end_s and day and day > end_s:
            continue
        results.append(_compact_message(item))
    next_link = data.get("@odata.nextLink") or ""
    next_token = base64.urlsafe_b64encode(next_link.encode("utf-8")).decode("ascii") if next_link else ""
    return {"emails": results[:limit], "total": len(results), "nextPageToken": next_token}


def read_message(account_id: str, message_id: str, mark_seen: bool = True) -> dict[str, Any]:
    token = access_token_for_account(account_id)
    encoded = _url_id(message_id)
    data = graph_get(
        token,
        f"/me/messages/{encoded}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,hasAttachments,internetMessageId,conversationId,replyTo",
    )
    if mark_seen and not data.get("isRead"):
        try:
            graph_patch(token, f"/me/messages/{encoded}", {"isRead": True})
        except Exception:
            pass
    body = data.get("body") or {}
    body_html = body.get("content") or ""
    sender = data.get("from", {}).get("emailAddress", {})
    attachments = []
    if data.get("hasAttachments"):
        try:
            attachments = list_attachments(account_id, message_id)
        except Exception:
            attachments = []
    return {
        "uid": data.get("id") or message_id,
        "message_id": data.get("internetMessageId") or data.get("id") or message_id,
        "subject": data.get("subject") or "(no subject)",
        "from_name": sender.get("name") or sender.get("address") or "",
        "from_address": sender.get("address") or "",
        "to": _recipients(data.get("toRecipients")),
        "cc": _recipients(data.get("ccRecipients")),
        "date": data.get("receivedDateTime") or "",
        "in_reply_to": "",
        "references": data.get("conversationId") or "",
        "body": _html_to_text(body_html),
        "body_html": body_html,
        "attachments": attachments,
    }


def send_message(account_id: str, to: str, cc: str, bcc: str, subject: str, body: str, attachments: list[tuple[str, str, bytes]] | None = None) -> None:
    token = access_token_for_account(account_id)
    message: dict[str, Any] = {
        "subject": subject or "",
        "body": {"contentType": "HTML", "content": _plain_to_html(body or "")},
        "toRecipients": _recipient_payload(to),
        "ccRecipients": _recipient_payload(cc),
        "bccRecipients": _recipient_payload(bcc),
    }
    if attachments:
        message["attachments"] = [
            {
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": name,
                "contentType": ctype or "application/octet-stream",
                "contentBytes": base64.b64encode(content).decode("ascii"),
            }
            for name, ctype, content in attachments
        ]
    graph_post(token, "/me/sendMail", {"message": message, "saveToSentItems": True})


def list_attachments(account_id: str, message_id: str) -> list[dict[str, Any]]:
    token = access_token_for_account(account_id)
    encoded = _url_id(message_id)
    data = graph_get(token, f"/me/messages/{encoded}/attachments?$select=id,name,contentType,size,isInline")
    out = []
    for idx, a in enumerate(data.get("value", [])):
        out.append({
            "index": idx,
            "filename": a.get("name") or f"attachment_{idx}",
            "content_type": a.get("contentType") or "application/octet-stream",
            "size": int(a.get("size") or 0),
            "is_inline": bool(a.get("isInline")),
        })
    return out


def get_attachment(account_id: str, message_id: str, index: int) -> tuple[str, str, bytes]:
    token = access_token_for_account(account_id)
    encoded = _url_id(message_id)
    data = graph_get(token, f"/me/messages/{encoded}/attachments?$select=id,name,contentType,size,isInline")
    items = data.get("value", [])
    if index < 0 or index >= len(items):
        raise GraphMailError(f"Attachment index {index} not found")
    att = items[index]
    full = graph_get(token, f"/me/messages/{encoded}/attachments/{att['id']}")
    content = full.get("contentBytes")
    if content is None:
        raise GraphMailError("Attachment has no downloadable content")
    name = att.get("name") or f"attachment_{index}"
    ctype = att.get("contentType") or "application/octet-stream"
    return name, ctype, base64.b64decode(content)


def delete(account_id: str, message_id: str, permanent: bool = False) -> None:
    token = access_token_for_account(account_id)
    encoded = _url_id(message_id)
    if permanent:
        graph_delete(token, f"/me/messages/{encoded}")
    else:
        graph_post(token, f"/me/messages/{encoded}/move", {"destinationId": "deleteditems"})


def mark_read(account_id: str, message_id: str, read: bool = True) -> None:
    graph_patch(access_token_for_account(account_id), f"/me/messages/{_url_id(message_id)}", {"isRead": bool(read)})


def archive(account_id: str, message_id: str) -> None:
    graph_post(access_token_for_account(account_id), f"/me/messages/{_url_id(message_id)}/move", {"destinationId": "archive"})


def move(account_id: str, message_id: str, destination: str) -> None:
    graph_post(access_token_for_account(account_id), f"/me/messages/{_url_id(message_id)}/move", {"destinationId": _folder_to_graph(destination)})


def folders(account_id: str) -> list[str]:
    token = access_token_for_account(account_id)
    data = graph_get(token, "/me/mailFolders?$top=100&$select=id,displayName")
    names = ["INBOX"]
    for f in data.get("value", []):
        name = f.get("displayName") or f.get("id") or ""
        if name and name not in names:
            names.append(name)
    return names


def _message_summary(m: dict[str, Any]) -> dict[str, Any]:
    sender = (m.get("from") or {}).get("emailAddress") or {}
    received = m.get("receivedDateTime") or m.get("sentDateTime") or ""
    epoch = 0.0
    try:
        epoch = datetime.fromisoformat(received.replace("Z", "+00:00")).timestamp()
    except Exception:
        pass
    flag = (m.get("flag") or {}).get("flagStatus") == "flagged"
    return {
        "uid": m.get("id") or "",
        "message_id": m.get("internetMessageId") or m.get("id") or "",
        "subject": m.get("subject") or "(no subject)",
        "from_name": sender.get("name") or sender.get("address") or "",
        "from_address": sender.get("address") or "",
        "to": _recipients(m.get("toRecipients")),
        "cc": _recipients(m.get("ccRecipients")),
        "date": received,
        "date_display": received,
        "date_epoch": epoch,
        "size": 0,
        "is_read": bool(m.get("isRead")),
        "is_answered": False,
        "is_flagged": flag,
        "flags": "\\Seen" if m.get("isRead") else "",
        "has_attachments": bool(m.get("hasAttachments")),
        "tags": [],
        "is_spam_verdict": False,
    }


def _compact_message(m: dict[str, Any]) -> dict[str, Any]:
    return {
        "uid": m.get("uid") or "",
        "message_id": m.get("message_id") or "",
        "from": email.utils.formataddr((m.get("from_name") or "", m.get("from_address") or "")) if m.get("from_address") else (m.get("from_name") or ""),
        "from_name": m.get("from_name") or "",
        "from_address": m.get("from_address") or "",
        "subject": m.get("subject") or "(no subject)",
        "received": m.get("date") or "",
        "folder": m.get("folder") or "",
        "snippet": m.get("snippet") or "",
        "has_attachments": bool(m.get("has_attachments")),
    }


def _folder_to_graph(folder: str) -> str:
    f = (folder or "INBOX").strip()
    mapping = {
        "inbox": "inbox",
        "sent": "sentitems",
        "sent items": "sentitems",
        "drafts": "drafts",
        "archive": "archive",
        "deleted": "deleteditems",
        "deleted items": "deleteditems",
        "trash": "deleteditems",
        "junk": "junkemail",
        "junk email": "junkemail",
    }
    return mapping.get(f.lower(), f)


def _url_id(value: str) -> str:
    from urllib.parse import quote

    return quote(value or "", safe="")


def _recipients(values: Any) -> str:
    out = []
    for r in values or []:
        e = (r or {}).get("emailAddress") or {}
        addr = e.get("address") or ""
        name = e.get("name") or ""
        if addr:
            out.append(email.utils.formataddr((name, addr)) if name else addr)
    return ", ".join(out)


def _recipient_payload(raw: str) -> list[dict[str, Any]]:
    recipients = []
    for name, addr in email.utils.getaddresses([raw or ""]):
        if addr:
            recipients.append({"emailAddress": {"address": addr, "name": name or addr}})
    return recipients


def _plain_to_html(text: str) -> str:
    return "<html><body>" + html.escape(text).replace("\n", "<br>") + "</body></html>"


def _html_to_text(raw: str) -> str:
    import re

    text = re.sub(r"(?i)<br\s*/?>", "\n", raw or "")
    text = re.sub(r"(?is)</p\s*>", "\n\n", text)
    text = re.sub(r"(?is)<[^>]+>", "", text)
    return html.unescape(text).strip()
