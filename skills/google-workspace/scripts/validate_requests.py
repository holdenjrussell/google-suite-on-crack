#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Offline validator for Sheets/Slides/Docs batchUpdate request payloads.

Validates request JSON against Google's official discovery documents
(cached locally), catching unknown fields, wrong types, and bad enums
before any API call. Used by `--dry-run` QA and the codex audit loop.

Usage:
  validate_requests.py --api sheets requests.json          # [{...}, ...] or {"requests": [...]}
  validate_requests.py --api sheets --dry-run-output out.json   # output of gog sheets build-native --dry-run
"""

import argparse
import json
import pathlib
import sys
import urllib.request

DISCOVERY_URLS = {
    "sheets": "https://sheets.googleapis.com/$discovery/rest?version=v4",
    "slides": "https://slides.googleapis.com/$discovery/rest?version=v1",
    "docs": "https://docs.googleapis.com/$discovery/rest?version=v1",
}
REQUEST_SCHEMA = {"sheets": "Request", "slides": "Request", "docs": "Request"}
CACHE_DIR = pathlib.Path.home() / ".cache" / "gog-discovery"


def load_discovery(api):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache = CACHE_DIR / f"{api}.json"
    if cache.exists():
        return json.loads(cache.read_text())
    with urllib.request.urlopen(DISCOVERY_URLS[api], timeout=30) as resp:
        data = json.load(resp)
    cache.write_text(json.dumps(data))
    return data


class Validator:
    def __init__(self, discovery):
        self.schemas = discovery["schemas"]
        self.errors = []
        self.warnings = []

    def check(self, value, schema, path):
        if "$ref" in schema:
            ref = schema["$ref"]
            if ref not in self.schemas:
                self.warnings.append(f"{path}: unknown schema ref {ref}")
                return
            self.check(value, self.schemas[ref], path)
            return
        stype = schema.get("type")
        if stype == "object":
            if not isinstance(value, dict):
                self.errors.append(f"{path}: expected object, got {type(value).__name__}")
                return
            props = schema.get("properties", {})
            additional = schema.get("additionalProperties")
            for k, v in value.items():
                if k in props:
                    self.check(v, props[k], f"{path}.{k}")
                elif additional:
                    self.check(v, additional, f"{path}.{k}")
                else:
                    self.errors.append(f"{path}.{k}: unknown field")
        elif stype == "array":
            if not isinstance(value, list):
                self.errors.append(f"{path}: expected array, got {type(value).__name__}")
                return
            for i, item in enumerate(value):
                self.check(item, schema.get("items", {}), f"{path}[{i}]")
        elif stype == "string":
            if isinstance(value, (dict, list, bool)) or value is None:
                self.errors.append(f"{path}: expected string, got {value!r}")
                return
            enum = schema.get("enum")
            if enum and isinstance(value, str) and value not in enum:
                self.errors.append(f"{path}: {value!r} not in enum {enum[:8]}{'...' if len(enum) > 8 else ''}")
            fmt = schema.get("format")
            if fmt in ("int32", "int64", "uint32", "uint64") and not isinstance(value, (int, str)):
                if not isinstance(value, float) or int(value) != value:
                    self.errors.append(f"{path}: expected integer-format string/number, got {value!r}")
        elif stype == "integer":
            if isinstance(value, bool) or not isinstance(value, int):
                if isinstance(value, float) and int(value) == value:
                    self.warnings.append(f"{path}: float {value} where integer expected")
                else:
                    self.errors.append(f"{path}: expected integer, got {value!r}")
        elif stype == "number":
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                self.errors.append(f"{path}: expected number, got {value!r}")
        elif stype == "boolean":
            if not isinstance(value, bool):
                self.errors.append(f"{path}: expected boolean, got {value!r}")
        elif stype == "any" or stype is None:
            pass


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("payload", help="JSON file with requests")
    ap.add_argument("--api", choices=("sheets", "slides", "docs"), default="sheets")
    ap.add_argument("--dry-run-output", action="store_true",
                    help="Payload is the output of a --dry-run command (validates .requests and .createBody)")
    args = ap.parse_args()

    data = json.loads(pathlib.Path(args.payload).read_text())
    discovery = load_discovery(args.api)
    v = Validator(discovery)

    if args.dry_run_output or (isinstance(data, dict) and "requests" in data):
        requests = data.get("requests", [])
        if args.api == "sheets" and isinstance(data.get("createBody"), dict):
            v.check(data["createBody"], {"$ref": "Spreadsheet"}, "createBody")
    elif isinstance(data, list):
        requests = data
    else:
        requests = [data]

    for i, req in enumerate(requests):
        keys = list(req.keys())
        label = keys[0] if keys else "?"
        if len(keys) != 1:
            v.errors.append(f"requests[{i}]: must contain exactly one request kind, got {keys}")
        v.check(req, {"$ref": REQUEST_SCHEMA[args.api]}, f"requests[{i}]<{label}>")
        if args.api == "sheets" and label == "updateCells":
            u = req["updateCells"]
            if ("start" in u) == ("range" in u):
                v.errors.append(f"requests[{i}]<updateCells>: exactly one of start|range required")
        if args.api == "sheets" and label == "addChart":
            spec = req["addChart"].get("chart", {}).get("spec", {})
            unions = [k for k in spec if k.endswith("Chart") or k == "basicChart"]
            if len(unions) != 1:
                v.errors.append(f"requests[{i}]<addChart>: expected exactly one chart union member, got {unions}")

    result = {"api": args.api, "requestsChecked": len(requests),
              "errors": v.errors, "warnings": v.warnings,
              "ok": not v.errors}
    print(json.dumps(result, indent=2))
    sys.exit(0 if result["ok"] else 1)


if __name__ == "__main__":
    main()
