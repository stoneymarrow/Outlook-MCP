"""Agents must find the attachment tools from the tool list and mail results alone."""

import asyncio
import json
import os
import unittest

import httpx

os.environ.setdefault("AZURE_TENANT_ID", "synthetic-tenant")
os.environ.setdefault("AZURE_CLIENT_ID", "synthetic-client")
os.environ.setdefault("AZURE_CLIENT_SECRET", "synthetic-secret")
os.environ.setdefault("OUTLOOK_USER_EMAIL", "mailbox@example.invalid")

import main
from tests.test_attachments import synthetic_graph


def message(message_id: str, has_attachments: bool) -> dict:
    return {
        "id": message_id,
        "subject": "Quarterly numbers",
        "from": {"emailAddress": {"address": "a@example.invalid", "name": "A"}},
        "receivedDateTime": "2026-12-01T09:00:00Z",
        "isRead": False,
        "hasAttachments": has_attachments,
        "body": {"contentType": "text", "content": "see attached"},
        "toRecipients": [],
        "ccRecipients": [],
    }


XLSX = {
    "@odata.type": "#microsoft.graph.fileAttachment",
    "id": "att-1",
    "name": "numbers.xlsx",
    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "size": 4096,
    "isInline": False,
}


async def mailbox(request: httpx.Request) -> httpx.Response:
    path = request.url.path
    if path.endswith("/messages/msg-1/attachments"):
        return httpx.Response(200, json={"value": [XLSX]})
    if path.endswith("/messages/msg-1"):
        return httpx.Response(200, json=message("msg-1", True))
    if path.endswith("/messages/msg-2"):
        return httpx.Response(200, json=message("msg-2", False))
    if path.endswith("/messages"):
        return httpx.Response(
            200, json={"value": [message("msg-1", True), message("msg-2", False)]}
        )
    return httpx.Response(404, json={"error": {"code": "NotFound", "message": path}})


def run(coro):
    async def wrapped():
        async with synthetic_graph(mailbox):
            return await coro()

    return asyncio.run(wrapped())


class ToolOrderTests(unittest.TestCase):
    def test_attachment_tools_follow_the_read_tools(self):
        names = [t.name for t in asyncio.run(main.mcp.list_tools())]
        self.assertEqual(
            names[:6],
            [
                "read_inbox",
                "read_email",
                "list_folder_messages",
                "search_emails",
                "list_attachments",
                "download_attachment",
            ],
        )

    def test_tool_descriptions_name_the_download_path(self):
        tools = {t.name: t.description for t in asyncio.run(main.mcp.list_tools())}
        self.assertIn("download_attachment", tools["list_attachments"])
        self.assertIn("xlsx", tools["download_attachment"])
        self.assertIn("download_attachment", tools["read_email"])


class AttachmentHintTests(unittest.TestCase):
    def test_read_email_lists_attachments_and_hints_download(self):
        out = json.loads(run(lambda: main.read_email("msg-1")))
        self.assertEqual(
            out["attachments"],
            [
                {
                    "id": "att-1",
                    "name": "numbers.xlsx",
                    "contentType": XLSX["contentType"],
                    "size": 4096,
                    "kind": "fileAttachment",
                    "isInline": False,
                }
            ],
        )
        self.assertEqual(
            out["attachmentHint"],
            "has 1 attachment(s): call download_attachment(message_id, "
            "attachment_id, destination_directory) with an id above to save a "
            "fileAttachment locally",
        )

    def test_read_email_without_attachments_has_no_hint(self):
        out = json.loads(run(lambda: main.read_email("msg-2")))
        self.assertNotIn("attachments", out)
        self.assertNotIn("attachmentHint", out)

    def test_search_results_hint_only_on_messages_with_attachments(self):
        out = json.loads(run(lambda: main.search_emails("numbers")))
        self.assertEqual(out[0]["attachmentHint"], main._ATTACHMENT_HINT)
        self.assertIn("list_attachments(message_id)", out[0]["attachmentHint"])
        self.assertNotIn("attachmentHint", out[1])


if __name__ == "__main__":
    unittest.main()
