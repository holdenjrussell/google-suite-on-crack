import importlib.util
from pathlib import Path
import unittest

SCRIPT = Path(__file__).parents[1] / "skills/google-workspace/scripts/drive_inventory.py"
spec = importlib.util.spec_from_file_location("drive_inventory", SCRIPT)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


def item(identity, mime="video/mp4"):
    return {"id": identity, "name": identity, "mimeType": mime}


class Request:
    def __init__(self, response):
        self.response = response

    def execute(self):
        if isinstance(self.response, Exception):
            raise self.response
        return self.response


class Drive:
    def __init__(self, responses, root=None):
        self.responses = iter(responses)
        self.root = root or {"id": "root", "name": "root", "mimeType": module.FOLDER_MIME, "trashed": False}
        self.calls = []

    def files(self):
        return self

    def get(self, **kwargs):
        self.calls.append(("get", kwargs))
        return Request(self.root)

    def list(self, **kwargs):
        self.calls.append(("list", kwargs))
        return Request(next(self.responses))


class InventoryTests(unittest.TestCase):
    def test_every_page_and_nested_folder(self):
        drive = Drive([
            {"files": [item("first"), item("child", module.FOLDER_MIME)], "nextPageToken": "page2"},
            {"files": [item("second")]},
            {"files": [item("nested", "image/png")], "nextPageToken": "child2"},
            {"files": [item("last")]},
        ])
        result = module.inventory(drive, "root")
        self.assertEqual(result["media_count"], 4)
        self.assertEqual(result["pages"], 4)
        self.assertEqual(result["folders"], 2)
        self.assertEqual([x["path"] for x in result["media"]], ["first", "second", "child/nested", "child/last"])
        calls = [call[1] for call in drive.calls if call[0] == "list"]
        self.assertEqual([x["pageToken"] for x in calls], [None, "page2", None, "child2"])
        self.assertTrue(all(x["supportsAllDrives"] and x["includeItemsFromAllDrives"] for x in calls))

    def test_reject_partial_invalid_or_looping_provider_results(self):
        cases = [
            [{"files": [], "incompleteSearch": True}],
            [{}],
            [{"files": [{"id": "bad"}]}],
            [{"files": [], "nextPageToken": "repeat"}, {"files": [], "nextPageToken": "repeat"}],
            [{"files": [item("root", module.FOLDER_MIME)]}],
        ]
        for responses in cases:
            with self.subTest(responses=responses), self.assertRaises(ValueError):
                module.inventory(Drive(responses), "root")

    def test_provider_error_propagates(self):
        with self.assertRaisesRegex(RuntimeError, "403"):
            module.inventory(Drive([RuntimeError("403")]), "root")

    def test_folder_map_keeps_empty_descendants_beyond_five_levels(self):
        responses = [{"files": [item("child" + str(i), module.FOLDER_MIME)]} for i in range(8)]
        result = module.inventory(Drive(responses + [{"files": []}]), "root")
        self.assertEqual(result["media_count"], 0)
        self.assertEqual(len(result["folder_tree"]), 9)
        self.assertEqual(result["folder_tree"][-1]["path"], "/".join("child" + str(i) for i in range(8)))
        self.assertEqual(result["folder_tree"][-1]["parent_folder_id"], "child6")

    def test_invalid_or_unavailable_root_is_not_complete(self):
        for root in [{"id": "wrong", "mimeType": module.FOLDER_MIME}, item("root"), {"id": "root", "mimeType": module.FOLDER_MIME, "trashed": True}]:
            with self.subTest(root=root), self.assertRaises(ValueError):
                module.inventory(Drive([], root), "root")
        with self.assertRaises(ValueError):
            module.inventory(Drive([]), "bad'query")

    def test_shortcuts_remain_explicit_unresolved_entries(self):
        result = module.inventory(Drive([{"files": [item("shortcut", "application/vnd.google-apps.shortcut")]}]), "root")
        self.assertEqual(result["media_count"], 0)
        self.assertEqual(result["shortcuts_not_followed"][0]["id"], "shortcut")


if __name__ == "__main__":
    unittest.main()
