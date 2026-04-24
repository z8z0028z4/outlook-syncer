import argparse
import gc
import json
import os
import sys
import time

import pythoncom
import win32com.client


def load_account(config_path):
    with open(config_path, "r", encoding="utf-8") as handle:
        config = json.load(handle)
    account = config.get("mirror_account_email")
    if not account:
        raise ValueError("mirror_account_email is missing in config.json")
    return account


def main():
    parser = argparse.ArgumentParser(description="Read-only probe for the configured Dynamic Mirror Outlook account.")
    parser.add_argument("--config", default="config.json")
    parser.add_argument("--max-folders", type=int, default=10)
    args = parser.parse_args()

    account = load_account(args.config)
    started_at = time.time()
    pythoncom.CoInitialize()
    outlook_app = None
    namespace = None
    root_folder = None
    folder = None

    try:
        outlook_app = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook_app.GetNamespace("MAPI")

        print(f"Looking for account root: {account}")
        for i in range(1, namespace.Folders.Count + 1):
            folder = namespace.Folders.Item(i)
            print(f"Top folder {i}: {folder.Name}")
            if folder.Name == account:
                root_folder = folder
                folder = None
                break
            folder = None

        if not root_folder:
            print(f"FAILED: account root not found: {account}")
            return 1

        print(f"Root found: {root_folder.Name}")
        try:
            print(f"Root items count: {root_folder.Items.Count}")
        except Exception as exc:
            print(f"Root items unavailable: {exc}")

        child_count = root_folder.Folders.Count
        print(f"Root child folders: {child_count}")
        checked = min(child_count, args.max_folders)
        for i in range(1, checked + 1):
            child = None
            try:
                child = root_folder.Folders.Item(i)
                try:
                    item_count = child.Items.Count
                except Exception as exc:
                    item_count = f"unavailable: {exc}"
                print(f"Child folder {i}: {child.Name} | items={item_count} | subfolders={child.Folders.Count}")
            finally:
                child = None

        print(f"READ PROBE OK in {time.time() - started_at:.2f}s")
        return 0
    except Exception as exc:
        print(f"READ PROBE FAILED: {exc}")
        return 1
    finally:
        root_folder = None
        folder = None
        namespace = None
        outlook_app = None
        gc.collect()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
