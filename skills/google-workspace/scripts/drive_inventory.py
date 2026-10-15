#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "google-api-python-client>=2.100.0",
#   "google-auth>=2.20.0",
#   "google-auth-oauthlib>=1.0.0",
#   "google-auth-httplib2>=0.2.0",
# ]
# ///
"""Read a complete recursive Drive inventory through the owning gog profile."""

import argparse
from datetime import datetime, timezone
import json
import re


FOLDER_MIME = "application/vnd.google-apps.folder"
ITEM_FIELDS = "id,name,mimeType,md5Checksum,size,modifiedTime,webViewLink,shortcutDetails"


def inventory(drive, folder_id):
    if not re.fullmatch(r"[A-Za-z0-9_-]+", folder_id):
        raise ValueError("Invalid Drive folder ID")
    root = drive.files().get(
        fileId=folder_id, fields="id,name,mimeType,trashed", supportsAllDrives=True
    ).execute()
    if root.get("id") != folder_id or root.get("mimeType") != FOLDER_MIME or root.get("trashed"):
        raise ValueError("The requested root is not an accessible current folder")
    stack, visited, items, pages = [(folder_id, "")], set(), [], 0
    while stack:
        current, prefix = stack.pop()
        if current in visited:
            raise ValueError("Repeated folder encountered; coverage is ambiguous")
        visited.add(current)
        token, seen_tokens = None, set()
        while True:
            response = drive.files().list(
                q=f"'{current}' in parents and trashed = false",
                fields=f"nextPageToken,incompleteSearch,files({ITEM_FIELDS})",
                pageToken=token, pageSize=1000,
                supportsAllDrives=True, includeItemsFromAllDrives=True,
            ).execute()
            pages += 1
            if response.get("incompleteSearch"):
                raise ValueError("Drive reported an incomplete search")
            rows = response.get("files")
            if not isinstance(rows, list):
                raise ValueError("Drive response lacks a file inventory")
            for item in rows:
                if not item.get("id") or not item.get("name") or not item.get("mimeType"):
                    raise ValueError("A Drive entry lacks required identity fields")
                path = f"{prefix}/{item['name']}" if prefix else item["name"]
                items.append({**item, "path": path, "parent_folder_id": current})
                if item["mimeType"] == FOLDER_MIME:
                    if not re.fullmatch(r"[A-Za-z0-9_-]+", item["id"]):
                        raise ValueError("Invalid child folder ID")
                    stack.append((item["id"], path))
            token = response.get("nextPageToken")
            if not token:
                break
            if token in seen_tokens:
                raise ValueError("Drive repeated a pagination token")
            seen_tokens.add(token)
    media = [item for item in items if item["mimeType"].startswith(("video/", "image/"))]
    shortcuts = [item for item in items if item["mimeType"] == "application/vnd.google-apps.shortcut"]
    return {
        "folder_id": folder_id, "root": root,
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "complete_for_direct_folder_tree": True,
        "pages": pages, "folders": len(visited),
        "folder_tree": [{**root, "path": "", "parent_folder_id": None}]
            + [item for item in items if item["mimeType"] == FOLDER_MIME],
        "media_count": len(media), "media": media,
        "shortcuts_not_followed": shortcuts,
        "other_files": [item for item in items if item not in media and item["mimeType"] != FOLDER_MIME],
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", required=True, help="Root folder ID; reads every page and child folder")
    args = parser.parse_args()
    # Keep auth and client construction in the existing profile-aware gog helper.
    from google_workspace import _drive_service

    print(json.dumps(inventory(_drive_service(), args.folder), indent=2))


if __name__ == "__main__":
    main()
