"""Verify paginated Graph reads and timestamp precision without a tenant."""

from datetime import datetime
from unittest import TestCase
from unittest.mock import MagicMock

from sharepoint2text.sharepoint_io import (
    EntraIDAppCredentials,
    FileFilter,
    SharePointFileMetadata,
    SharePointRestClient,
)
from sharepoint2text.tests.test_sharepoint_io import _make_mock_response

tc = TestCase()
SITE = "https://graph.microsoft.com/v1.0/sites/site"
EXPAND = "?$expand=listItem($expand=fields)"


def _client(*pages: dict[str, object]) -> tuple[SharePointRestClient, MagicMock]:
    """Provide one response per expected HTTP request."""
    data = [{"access_token": "token"}, {"id": "site"}, *pages]
    request = MagicMock(side_effect=[_make_mock_response(page) for page in data])
    client = SharePointRestClient(
        "https://example.sharepoint.com/sites/test",
        EntraIDAppCredentials("tenant", "client", "secret"),
        request_func=request,
    )
    return client, request


def test_recursive_walk_reads_each_page_once() -> None:
    """Yield root files before nested files across paginated folders."""
    client, request = _client(
        {
            "value": [{"folder": {}, "id": "sub", "name": "Sales"}],
            "@odata.nextLink": SITE + "/next",
        },
        {"value": [{"file": {}, "name": "index.txt"}]},
        {"value": [{"file": {}, "name": "Q4.pdf"}]},
    )
    files = client.list_all_files()
    tc.assertEqual(
        ["index.txt", "Sales/Q4.pdf"], [item.get_full_path() for item in files]
    )
    tc.assertEqual(
        [
            SITE + "/drive/root/children" + EXPAND,
            SITE + "/next",
            SITE + "/drive/items/sub/children" + EXPAND,
        ],
        [call.args[0].full_url for call in request.call_args_list[2:]],
    )


def test_folder_listing_keeps_parent_and_escapes_segments() -> None:
    """Keep the original drive-relative path on all pages without recursing."""
    for drive, prefix in ((None, "drive"), ("abc", "drives/abc")):
        with tc.subTest(drive=drive):
            client, request = _client(
                {"value": [{"folder": {}}], "@odata.nextLink": SITE + "/next"},
                {"value": [{"name": "Report.docx", "file": {}}]},
            )
            (item,) = client.list_files_in_folder("/Sales/Q4 #1/", drive_id=drive)
            tc.assertEqual("Sales/Q4 #1/Report.docx", item.get_full_path())
            tc.assertEqual(
                f"{SITE}/{prefix}/root:/Sales/Q4%20%231:/children{EXPAND}",
                request.call_args_list[2].args[0].full_url,
            )


def test_drive_pagination() -> None:
    """Follow opaque continuation URLs across empty pages."""
    client, request = _client(
        {"value": [{"id": "one"}], "@odata.nextLink": SITE + "/next?skip=a%2Bb"},
        {"value": [], "@odata.nextLink": SITE + "/last"},
        {"value": [{"id": "two"}]},
    )
    tc.assertEqual([{"id": "one"}, {"id": "two"}], client.list_drives())
    tc.assertEqual(
        [SITE + "/drives", SITE + "/next?skip=a%2Bb", SITE + "/last"],
        [call.args[0].full_url for call in request.call_args_list[2:]],
    )


def test_fractional_date_filter_boundaries() -> None:
    """Compare creation and modification times with inclusive start and exclusive end."""
    cutoff = datetime.fromisoformat("2025-01-02T03:04:05.123456Z")
    item = SharePointFileMetadata(
        "a",
        "id",
        "url",
        created="2025-01-02T03:04:05.123456Z",
        last_modified="2025-01-02T04:04:05.123457+01:00",
    )
    tc.assertTrue(FileFilter(created_after=cutoff).matches(item))
    tc.assertFalse(FileFilter(created_before=cutoff).matches(item))
    tc.assertTrue(FileFilter(modified_after=cutoff).matches(item))
    tc.assertFalse(FileFilter(modified_before=cutoff).matches(item))
