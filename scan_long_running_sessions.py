import argparse
import csv
import os
import sys
from typing import List, Optional

try:
    import win32com.client as win32
except ImportError:  # pragma: no cover - import guard for environments without pywin32
    win32 = None


class OutlookScannerError(RuntimeError):
    pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Scan an Outlook folder for long-running active session emails and export them to CSV."
    )
    parser.add_argument(
        "--folder",
        default="Long Running Active Sessions",
        help="Folder name to search for in Outlook (default: Long Running Active Sessions)",
    )
    parser.add_argument(
        "--folder-path",
        default=None,
        help="Optional Outlook folder path such as 'Personal Folders\\My Folder\\Long Running Active Sessions'",
    )
    parser.add_argument(
        "--output",
        default="long_running_sessions.csv",
        help="CSV file to write (default: long_running_sessions.csv)",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="Optional maximum number of items to export (0 = all)",
    )
    return parser


def get_outlook_application():
    if win32 is None:
        raise OutlookScannerError(
            "pywin32 is not installed. Install it with: pip install pywin32"
        )

    try:
        return win32.Dispatch("Outlook.Application")
    except Exception as exc:  # pragma: no cover - depends on Outlook availability
        raise OutlookScannerError(
            "Could not start Outlook. Make sure Outlook is installed and running."
        ) from exc


def find_folder_recursive(parent_folder, target_name: str):
    if getattr(parent_folder, "Name", "").strip().lower() == target_name.strip().lower():
        return parent_folder

    try:
        subfolders = parent_folder.Folders
    except Exception:
        return None

    for index in range(1, subfolders.Count + 1):
        subfolder = subfolders.Item(index)
        found = find_folder_recursive(subfolder, target_name)
        if found is not None:
            return found

    return None


def resolve_folder(namespace, folder_name: Optional[str], folder_path: Optional[str]):
    if folder_path:
        current = namespace.Folders
        parts = [part.strip() for part in folder_path.split("\\") if part.strip()]
        for part in parts:
            matched = None
            try:
                for index in range(1, current.Count + 1):
                    candidate = current.Item(index)
                    if getattr(candidate, "Name", "").strip().lower() == part.lower():
                        matched = candidate
                        break
            except Exception as exc:
                raise OutlookScannerError(f"Unable to resolve folder path segment: {part}") from exc

            if matched is None:
                raise OutlookScannerError(f"Folder not found: {folder_path}")
            current = matched.Folders
        return matched

    if not folder_name:
        raise OutlookScannerError("A folder name must be provided")

    for index in range(1, namespace.Folders.Count + 1):
        root_folder = namespace.Folders.Item(index)
        found = find_folder_recursive(root_folder, folder_name)
        if found is not None:
            return found

    raise OutlookScannerError(f"Folder not found: {folder_name}")


def collect_mail_items(folder, limit: int = 0) -> List[dict]:
    records: List[dict] = []
    try:
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
    except Exception as exc:
        raise OutlookScannerError(f"Unable to read items from folder: {exc}") from exc

    for item in items:
        if item.Class != 43:  # MailItem
            continue

        record = {
            "subject": getattr(item, "Subject", "") or "",
            "sender_name": getattr(item, "SenderName", "") or "",
            "sender_email": getattr(item, "SenderEmailAddress", "") or "",
            "received_time": getattr(item, "ReceivedTime", None),
            "conversation_topic": getattr(item, "ConversationTopic", "") or "",
            "categories": getattr(item, "Categories", "") or "",
            "entry_id": getattr(item, "EntryID", "") or "",
            "body_preview": (getattr(item, "Body", "") or "")[:500].replace("\n", " ").strip(),
        }
        records.append(record)
        if limit and len(records) >= limit:
            break

    return records


def write_csv(records: List[dict], output_path: str) -> None:
    folder = os.path.dirname(output_path) or "."
    os.makedirs(folder, exist_ok=True)

    with open(output_path, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "subject",
                "sender_name",
                "sender_email",
                "received_time",
                "conversation_topic",
                "categories",
                "entry_id",
                "body_preview",
            ],
        )
        writer.writeheader()
        for record in records:
            record_copy = dict(record)
            if record_copy["received_time"] is not None:
                record_copy["received_time"] = record_copy["received_time"].strftime("%Y-%m-%d %H:%M:%S")
            writer.writerow(record_copy)


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    try:
        outlook = get_outlook_application()
        namespace = outlook.GetNamespace("MAPI")
        folder = resolve_folder(namespace, args.folder, args.folder_path)
        records = collect_mail_items(folder, limit=args.limit)
        output_path = os.path.abspath(args.output)
        write_csv(records, output_path)
        print(f"Scanned folder: {folder.Name}")
        print(f"Exported {len(records)} items to {output_path}")
        return 0
    except OutlookScannerError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # pragma: no cover - defensive fallback
        print(f"Unexpected error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
