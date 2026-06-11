"""Tests for src/microsoft_graph_mail.py — the Microsoft Graph mail backend
for Exchange Online / Outlook accounts.

Covers:
- folder-name -> Graph well-known id mapping
- recipient / address helpers and HTML <-> plain conversions
- list/search/read message shaping (matches IMAP sync helper key sets)
- send (with and without attachments), mark_read/archive/move/delete
- attachment listing + download
- access token caching vs. refresh-token flow
- device code flow error handling

Graph HTTP calls are exercised by monkeypatching the thin `graph_get` /
`graph_post` / `graph_patch` / `graph_delete` wrappers (or `httpx.Client`
for the OAuth token endpoints), so there's no network and no FastAPI boot.
"""

import base64
import sys
import types

import pytest

from src import microsoft_graph_mail as gm


# ── pure helpers ─────────────────────────────────────────────────

def test_folder_to_graph_maps_well_known_names():
    assert gm._folder_to_graph("INBOX") == "inbox"
    assert gm._folder_to_graph("Sent") == "sentitems"
    assert gm._folder_to_graph("Sent Items") == "sentitems"
    assert gm._folder_to_graph("Drafts") == "drafts"
    assert gm._folder_to_graph("Trash") == "deleteditems"
    assert gm._folder_to_graph("Deleted Items") == "deleteditems"
    assert gm._folder_to_graph("Junk") == "junkemail"
    assert gm._folder_to_graph("Archive") == "archive"
    # Unknown names pass through unchanged so custom folders still work.
    assert gm._folder_to_graph("Projects/2026") == "Projects/2026"


def test_recipients_formats_name_and_address():
    values = [
        {"emailAddress": {"name": "Jane", "address": "j@x.com"}},
        {"emailAddress": {"address": "k@x.com"}},
        {"emailAddress": {"address": ""}},
    ]
    assert gm._recipients(values) == "Jane <j@x.com>, k@x.com"
    assert gm._recipients(None) == ""
    assert gm._recipients([]) == ""


def test_recipient_payload_parses_addresses():
    payload = gm._recipient_payload("Jane <j@x.com>, k@x.com")
    assert payload == [
        {"emailAddress": {"address": "j@x.com", "name": "Jane"}},
        {"emailAddress": {"address": "k@x.com", "name": "k@x.com"}},
    ]
    assert gm._recipient_payload("") == []
    assert gm._recipient_payload(None) == []


def test_plain_to_html_escapes_and_breaks_lines():
    out = gm._plain_to_html("Hi <there>\nSecond line")
    assert "&lt;there&gt;" in out
    assert "<br>" in out
    assert out.startswith("<html><body>")


def test_html_to_text_strips_tags_and_unescapes():
    html = "<p>Hello&nbsp;<b>world</b></p><br>Bye"
    text = gm._html_to_text(html)
    assert "Hello" in text and "world" in text and "Bye" in text
    assert "<" not in text


def test_url_id_quotes_special_characters():
    assert gm._url_id("AAA/BBB") == "AAA%2FBBB"
    assert gm._url_id("") == ""


def test_is_graph_account_recognizes_provider_dict_and_object():
    assert gm.is_graph_account({"provider": "microsoft_graph"}) is True
    assert gm.is_graph_account({"provider": "outlook_graph"}) is True
    assert gm.is_graph_account({"provider": "imap_smtp"}) is False
    assert gm.is_graph_account({}) is False

    class Row:
        provider = "graph"

    assert gm.is_graph_account(Row()) is True


# ── message shaping ──────────────────────────────────────────────

_LIST_KEYS = {
    "uid", "message_id", "subject", "from_name", "from_address", "to", "cc",
    "date", "date_display", "date_epoch", "size", "is_read", "is_answered",
    "is_flagged", "flags", "has_attachments", "tags", "is_spam_verdict",
}


def _sample_message(**overrides):
    msg = {
        "id": "AAA",
        "internetMessageId": "<m1@x>",
        "subject": "Hi",
        "from": {"emailAddress": {"name": "Jane", "address": "j@x.com"}},
        "toRecipients": [{"emailAddress": {"address": "me@x.com"}}],
        "ccRecipients": [],
        "receivedDateTime": "2026-06-01T12:30:00Z",
        "isRead": False,
        "hasAttachments": True,
        "flag": {"flagStatus": "flagged"},
    }
    msg.update(overrides)
    return msg


def test_message_summary_matches_imap_shape():
    d = gm._message_summary(_sample_message())
    assert set(d) == _LIST_KEYS
    assert d["uid"] == "AAA"
    assert d["message_id"] == "<m1@x>"
    assert d["from_name"] == "Jane"
    assert d["from_address"] == "j@x.com"
    assert d["is_read"] is False
    assert d["has_attachments"] is True
    assert d["is_flagged"] is True
    assert d["date_epoch"] > 0


def test_compact_message_shape():
    d = gm._message_summary(_sample_message())
    d["folder"] = "inbox"
    d["snippet"] = "preview text"
    c = gm._compact_message(d)
    assert c["uid"] == "AAA"
    assert c["from"] == "Jane <j@x.com>"
    assert c["folder"] == "inbox"
    assert c["snippet"] == "preview text"
    assert c["has_attachments"] is True


# ── list / search / read ─────────────────────────────────────────

def test_list_messages_builds_request_and_shapes_output(monkeypatch):
    captured = {}

    def fake_graph_get(token, path):
        captured["token"] = token
        captured["path"] = path
        return {"value": [_sample_message()]}

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_get", fake_graph_get)

    out = gm.list_messages("acct-1", "Sent", limit=10, offset=0, filter_="unread")

    assert captured["token"] == "tok-1"
    assert "/me/mailFolders/sentitems/messages" in captured["path"]
    assert "%24filter=isRead+eq+false" in captured["path"] or "$filter=isRead eq false" in captured["path"]
    assert out["folder"] == "Sent"
    assert out["total"] == 1
    assert out["emails"][0]["uid"] == "AAA"


def test_read_message_marks_seen_and_fetches_attachments(monkeypatch):
    calls = {"patch": [], "list_attachments": 0}

    def fake_graph_get(token, path):
        return {
            "id": "AAA",
            "internetMessageId": "<m1@x>",
            "subject": "Hi",
            "from": {"emailAddress": {"name": "Jane", "address": "j@x.com"}},
            "toRecipients": [],
            "ccRecipients": [],
            "receivedDateTime": "2026-06-01T12:30:00Z",
            "isRead": False,
            "hasAttachments": True,
            "body": {"content": "<p>Hello</p>"},
            "conversationId": "conv-1",
        }

    def fake_graph_patch(token, path, payload):
        calls["patch"].append((path, payload))
        return {}

    def fake_list_attachments(account_id, message_id):
        calls["list_attachments"] += 1
        return [{"index": 0, "filename": "f.txt", "content_type": "text/plain", "size": 3, "is_inline": False}]

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_get", fake_graph_get)
    monkeypatch.setattr(gm, "graph_patch", fake_graph_patch)
    monkeypatch.setattr(gm, "list_attachments", fake_list_attachments)

    out = gm.read_message("acct-1", "AAA", mark_seen=True)

    assert out["uid"] == "AAA"
    assert out["body_html"] == "<p>Hello</p>"
    assert out["body"] == "Hello"
    assert out["references"] == "conv-1"
    assert len(calls["patch"]) == 1
    assert calls["patch"][0][1] == {"isRead": True}
    assert calls["list_attachments"] == 1
    assert out["attachments"][0]["filename"] == "f.txt"


# ── send ──────────────────────────────────────────────────────────

def test_send_message_without_attachments(monkeypatch):
    captured = {}

    def fake_graph_post(token, path, payload=None):
        captured["path"] = path
        captured["payload"] = payload
        return {}

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_post", fake_graph_post)

    gm.send_message("acct-1", "to@x.com", "", "", "Subj", "body text")

    assert captured["path"] == "/me/sendMail"
    msg = captured["payload"]["message"]
    assert msg["subject"] == "Subj"
    assert msg["toRecipients"] == [{"emailAddress": {"address": "to@x.com", "name": "to@x.com"}}]
    assert "attachments" not in msg
    assert captured["payload"]["saveToSentItems"] is True


def test_send_message_with_attachments_encodes_base64(monkeypatch):
    captured = {}

    def fake_graph_post(token, path, payload=None):
        captured["payload"] = payload
        return {}

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_post", fake_graph_post)

    gm.send_message("acct-1", "to@x.com", "", "", "Subj", "body", attachments=[("f.txt", "text/plain", b"abc")])

    atts = captured["payload"]["message"]["attachments"]
    assert atts[0]["@odata.type"] == "#microsoft.graph.fileAttachment"
    assert atts[0]["name"] == "f.txt"
    assert atts[0]["contentType"] == "text/plain"
    assert base64.b64decode(atts[0]["contentBytes"]) == b"abc"


# ── mark / archive / move / delete ───────────────────────────────

def test_mark_read_and_archive_and_move(monkeypatch):
    calls = {}

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_patch", lambda token, path, payload: calls.setdefault("patch", (path, payload)))
    monkeypatch.setattr(gm, "graph_post", lambda token, path, payload=None: calls.setdefault("post", []).append((path, payload)))

    gm.mark_read("acct-1", "AAA", read=False)
    assert calls["patch"] == ("/me/messages/AAA", {"isRead": False})

    gm.archive("acct-1", "AAA")
    assert calls["post"][-1] == ("/me/messages/AAA/move", {"destinationId": "archive"})

    gm.move("acct-1", "AAA", "Junk")
    assert calls["post"][-1] == ("/me/messages/AAA/move", {"destinationId": "junkemail"})


def test_delete_soft_moves_to_deleted_items(monkeypatch):
    captured = {}
    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_post", lambda token, path, payload=None: captured.update(path=path, payload=payload))
    monkeypatch.setattr(gm, "graph_delete", lambda token, path: pytest.fail("should not hard-delete"))

    gm.delete("acct-1", "AAA", permanent=False)

    assert captured["path"] == "/me/messages/AAA/move"
    assert captured["payload"] == {"destinationId": "deleteditems"}


def test_delete_permanent_calls_graph_delete(monkeypatch):
    captured = {}
    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_post", lambda token, path, payload=None: pytest.fail("should not move"))
    monkeypatch.setattr(gm, "graph_delete", lambda token, path: captured.update(path=path))

    gm.delete("acct-1", "AAA", permanent=True)

    assert captured["path"] == "/me/messages/AAA"


# ── attachments ───────────────────────────────────────────────────

def test_list_attachments_returns_metadata(monkeypatch):
    def fake_graph_get(token, path):
        assert "/me/messages/AAA/attachments" in path
        return {"value": [
            {"id": "att1", "name": "f.txt", "contentType": "text/plain", "size": 3, "isInline": False},
            {"id": "att2", "name": "img.png", "contentType": "image/png", "size": 100, "isInline": True},
        ]}

    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_get", fake_graph_get)

    out = gm.list_attachments("acct-1", "AAA")

    assert out == [
        {"index": 0, "filename": "f.txt", "content_type": "text/plain", "size": 3, "is_inline": False},
        {"index": 1, "filename": "img.png", "content_type": "image/png", "size": 100, "is_inline": True},
    ]


def test_get_attachment_decodes_content_bytes(monkeypatch):
    listing = {"value": [{"id": "att1", "name": "f.txt", "contentType": "text/plain", "size": 3, "isInline": False}]}
    full = {"contentBytes": base64.b64encode(b"abc").decode()}

    responses = iter([listing, full])
    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_get", lambda token, path: next(responses))

    name, ctype, blob = gm.get_attachment("acct-1", "AAA", 0)

    assert name == "f.txt"
    assert ctype == "text/plain"
    assert blob == b"abc"


def test_get_attachment_out_of_range_raises(monkeypatch):
    monkeypatch.setattr(gm, "access_token_for_account", lambda account_id: "tok-1")
    monkeypatch.setattr(gm, "graph_get", lambda token, path: {"value": []})

    with pytest.raises(gm.GraphMailError):
        gm.get_attachment("acct-1", "AAA", 0)


# ── access token caching / refresh ────────────────────────────────

class _FakeRow:
    def __init__(self, access_token="", refresh_token="", expires_at=0):
        self.oauth_access_token = access_token
        self.oauth_refresh_token = refresh_token
        self.oauth_expires_at = expires_at


class _FakeDB:
    def __init__(self, row):
        self._row = row
        self.committed = False

    def get(self, model, account_id):
        return self._row

    def commit(self):
        self.committed = True

    def close(self):
        pass


def _stub_database(monkeypatch, row):
    db_mod = types.ModuleType("core.database")
    db_mod.EmailAccount = object
    db_mod.SessionLocal = lambda: _FakeDB(row)
    monkeypatch.setitem(sys.modules, "core.database", db_mod)


def _stub_secret_storage(monkeypatch):
    monkeypatch.setattr(gm, "encrypt", lambda value: f"enc:{value}")
    monkeypatch.setattr(gm, "decrypt", lambda value: value[len("enc:"):] if value.startswith("enc:") else value)


def test_access_token_returns_cached_token_when_not_expired(monkeypatch):
    import time

    row = _FakeRow(access_token="enc:fresh-token", refresh_token="enc:refresh", expires_at=int(time.time()) + 3600)
    _stub_database(monkeypatch, row)
    _stub_secret_storage(monkeypatch)

    monkeypatch.setattr(gm.httpx, "Client", lambda *a, **k: pytest.fail("should not refresh"))

    token = gm.access_token_for_account("acct-1")
    assert token == "fresh-token"


def test_access_token_refreshes_when_expired(monkeypatch):
    row = _FakeRow(access_token="enc:stale-token", refresh_token="enc:refresh-1", expires_at=0)
    _stub_database(monkeypatch, row)
    _stub_secret_storage(monkeypatch)

    monkeypatch.setattr(gm, "client_id", lambda: "client-123")
    monkeypatch.setattr(gm, "tenant", lambda: "tenant-abc")

    class _Resp:
        status_code = 200

        def json(self):
            return {"access_token": "new-token", "refresh_token": "new-refresh", "expires_in": 3600}

    class _FakeHttpxClient:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def post(self, url, data=None):
            assert data["grant_type"] == "refresh_token"
            assert data["refresh_token"] == "refresh-1"
            return _Resp()

    monkeypatch.setattr(gm.httpx, "Client", _FakeHttpxClient)

    token = gm.access_token_for_account("acct-1")

    assert token == "new-token"
    assert row.oauth_access_token == "enc:new-token"
    assert row.oauth_refresh_token == "enc:new-refresh"


def test_access_token_raises_when_account_not_connected(monkeypatch):
    row = _FakeRow(access_token="", refresh_token="", expires_at=0)
    _stub_database(monkeypatch, row)
    _stub_secret_storage(monkeypatch)

    with pytest.raises(gm.GraphMailError):
        gm.access_token_for_account("acct-1")


# ── device code flow ───────────────────────────────────────────────

def test_start_device_flow_requires_client_id(monkeypatch):
    monkeypatch.setattr(gm, "client_id", lambda: "")

    with pytest.raises(gm.GraphMailError):
        gm.start_device_flow()


def test_complete_device_flow_reports_pending(monkeypatch):
    monkeypatch.setattr(gm, "client_id", lambda: "client-123")

    class _Resp:
        status_code = 400
        content = b"{}"
        text = ""

        def json(self):
            return {"error": "authorization_pending", "error_description": "still waiting"}

    class _FakeHttpxClient:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def post(self, url, data=None):
            return _Resp()

    monkeypatch.setattr(gm.httpx, "Client", _FakeHttpxClient)

    out = gm.complete_device_flow("device-code-1")
    assert out["pending"] is True
    assert out["error"] == "authorization_pending"


def test_validate_single_tenant_authority_rejects_common():
    with pytest.raises(gm.GraphMailError):
        gm._validate_single_tenant_authority("common")
    with pytest.raises(gm.GraphMailError):
        gm._validate_single_tenant_authority("")
    assert gm._validate_single_tenant_authority(" my-tenant-id ") == "my-tenant-id"
