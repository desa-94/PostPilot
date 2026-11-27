from __future__ import annotations

import logging
from collections.abc import Sequence
from pathlib import Path

log = logging.getLogger("postpilot.outlook_client")

_OL_MAIL_ITEM = 0

# Outlook FlagStatus values (OlFlagStatus)
_OL_FLAG_COMPLETE = 1  # green check mark
_OL_FLAG_MARKED = 2  # red follow-up flag
_OL_NO_FLAG = 0  # no flag

# Category name delimiter differs by Windows locale (often ";" on German
# installs, "," elsewhere). We split on both when reading.
_CAT_SPLIT = (";", ",")


def _get_outlook():
    try:
        import win32com.client
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError(
            "pywin32 required: pip install pywin32 (Windows + Outlook only)"
        ) from exc
    return win32com.client.Dispatch("Outlook.Application")


def _resolve_folder(namespace, folder_path: str):
    parts = [p for p in folder_path.replace("\\", "/").split("/") if p]

    if len(parts) == 1:
        inbox = namespace.GetDefaultFolder(6)
        if inbox.Name.lower() == parts[0].lower():
            return inbox
        found = _find_subfolder(inbox, parts[0])
        if found is not None:
            return found
        try:
            root = inbox.Parent
            found = _find_subfolder(root, parts[0])
            if found is not None:
                return found
        except Exception:
            pass
        raise RuntimeError(
            f"Outlook folder '{folder_path}' not found. Tip: pass an explicit "
            f"path, e.g. 'Inbox/{parts[0]}'."
        )

    current = None
    for store in namespace.Folders:
        if store.Name.lower() == parts[0].lower():
            current = store
            parts = parts[1:]
            break
    if current is None:
        current = namespace.GetDefaultFolder(6).Parent

    for part in parts:
        nxt = _find_subfolder(current, part, recursive=False)
        if nxt is None:
            raise RuntimeError(
                f"Outlook folder '{folder_path}' not found (part '{part}' missing)."
            )
        current = nxt
    return current


def _find_subfolder(folder, name: str, recursive: bool = True):
    try:
        subfolders = folder.Folders
    except Exception:
        return None
    for sub in subfolders:
        if sub.Name.lower() == name.lower():
            return sub
    if recursive:
        for sub in subfolders:
            hit = _find_subfolder(sub, name, recursive=True)
            if hit is not None:
                return hit
    return None


def list_all_folders(max_depth: int = 4) -> list[str]:
    outlook = _get_outlook()
    namespace = outlook.GetNamespace("MAPI")
    paths: list[str] = []

    def walk(folder, prefix: str, depth: int):
        name = f"{prefix}/{folder.Name}" if prefix else folder.Name
        paths.append(name)
        if depth >= max_depth:
            return
        try:
            for sub in folder.Folders:
                walk(sub, name, depth + 1)
        except Exception:
            pass

    for store in namespace.Folders:
        walk(store, "", 0)
    return paths


def fetch_pdf_attachments(
    out_dir: str | Path,
    *,
    folder_path: str = "ScanToMe",
    only_unread: bool = True,
    mark_read: bool = True,
) -> list[dict]:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    outlook = _get_outlook()
    namespace = outlook.GetNamespace("MAPI")
    folder = _resolve_folder(namespace, folder_path)
    total = folder.Items.Count

    results: list[dict] = []
    if only_unread:
        try:
            filtered = folder.Items.Restrict("[UnRead] = True")
            items = list(filtered)
            log.info(
                "reading '%s' (%d unread of %d total)", folder.Name, len(items), total
            )
        except Exception as exc:
            log.warning("Restrict failed (%s) - reading all %d items.", exc, total)
            items = list(folder.Items)
    else:
        items = list(folder.Items)
        log.info("reading '%s' (%d items)", folder.Name, total)

    for item in items:
        try:
            if only_unread and not item.UnRead:
                continue
        except Exception:
            continue

        entry_id = getattr(item, "EntryID", "")
        subject = getattr(item, "Subject", "") or ""
        received = str(getattr(item, "ReceivedTime", "") or "")
        sender = getattr(item, "SenderName", "") or ""

        saved_any = False
        try:
            for att in item.Attachments:
                fname = att.FileName or ""
                if not fname.lower().endswith(".pdf"):
                    continue
                safe = f"{entry_id[:12]}_{fname}" if entry_id else fname
                dest = out_dir / safe
                counter = 1
                while dest.exists():
                    dest = out_dir / f"{entry_id[:12]}_{counter}_{fname}"
                    counter += 1
                att.SaveAsFile(str(dest.resolve()))
                results.append(
                    {
                        "pdf_path": str(dest),
                        "message_id": entry_id,
                        "subject": subject,
                        "received": received,
                        "sender": sender,
                    }
                )
                saved_any = True
                log.info("saved attachment: %s (mail: %s)", dest.name, subject[:50])
        except Exception as exc:
            log.warning("error reading a mail '%s': %s", subject[:50], exc)
            continue

        if saved_any and mark_read:
            try:
                item.UnRead = False
                item.Save()
            except Exception as exc:  # pragma: no cover
                log.warning("could not mark mail as read: %s", exc)

    log.info("fetch: %d PDF attachment(s) saved.", len(results))
    return results


def mark_message_complete(
    entry_id: str,
    *,
    complete: bool = True,
) -> bool:
    """Turn a mail's follow-up flag into a green check mark (or back to red).

    Resolves the mail by its EntryID and sets FlagStatus. Used to show
    processing progress directly in Outlook: red flag = still open,
    green check = processed cleanly.

    Args:
        entry_id: The mail's EntryID (captured during fetch).
        complete: True -> green check (olFlagComplete). False -> red
            follow-up flag (olFlagMarked).

    Returns:
        True if the flag was set, False otherwise (e.g. mail not found).
    """
    # Thin wrapper over the generic set_message_flag (kept for callers in
    # __main__.py that predate the dashboard work).
    return set_message_flag(entry_id, "complete" if complete else "marked")


def _split_categories(raw: str | None) -> list[str]:
    """Split Outlook's category string on either ';' or ',' (locale-safe)."""
    if not raw:
        return []
    sep = ";" if ";" in raw else ","
    return [c.strip() for c in raw.split(sep) if c.strip()]


def _flag_label(status: int) -> str:
    return {
        _OL_FLAG_COMPLETE: "complete",
        _OL_FLAG_MARKED: "marked",
        _OL_NO_FLAG: "none",
    }.get(status, "unknown")


def list_messages(
    folder_path: str,
    *,
    max_count: int = 50,
    only_unread: bool = False,
) -> list[dict]:
    """List messages in a folder with the metadata a dashboard needs.

    Returns newest-first. Each row has entry_id, subject, sender, received
    (ISO-ish string), unread (bool), flag ("none"/"marked"/"complete") and
    categories (list[str]). Read-only: nothing is modified.

    Args:
        folder_path: Outlook folder path (e.g. "Inbox" or
            "sasdenis@amazon.de/Scan 2 Me").
        max_count: Maximum number of messages to return.
        only_unread: If True, only unread mails are returned.
    """
    outlook = _get_outlook()
    namespace = outlook.GetNamespace("MAPI")
    folder = _resolve_folder(namespace, folder_path)

    items = folder.Items
    try:
        items.Sort("[ReceivedTime]", True)  # newest first
    except Exception:
        pass
    if only_unread:
        try:
            items = items.Restrict("[UnRead] = True")
        except Exception as exc:
            log.warning("Restrict(unread) failed: %s", exc)

    rows: list[dict] = []
    for item in items:
        if len(rows) >= max_count:
            break
        try:
            # Skip non-mail items (meeting requests, reports) defensively
            entry_id = getattr(item, "EntryID", "") or ""
            subject = getattr(item, "Subject", "") or ""
            received = str(getattr(item, "ReceivedTime", "") or "")
            sender = getattr(item, "SenderName", "") or ""
            try:
                unread = bool(item.UnRead)
            except Exception:
                unread = False
            try:
                flag = _flag_label(int(getattr(item, "FlagStatus", 0) or 0))
            except Exception:
                flag = "unknown"
            cats = _split_categories(getattr(item, "Categories", "") or "")
            rows.append(
                {
                    "entry_id": entry_id,
                    "subject": subject,
                    "sender": sender,
                    "received": received,
                    "unread": unread,
                    "flag": flag,
                    "categories": cats,
                }
            )
        except Exception as exc:
            log.warning("skipped an item while listing: %s", exc)
            continue

    log.info("listed %d message(s) from '%s'", len(rows), folder_path)
    return rows


def set_message_flag(entry_id: str, state: str = "complete") -> bool:
    """Set a mail's follow-up flag to 'marked' (red), 'complete' (green) or 'none'.

    Generalises mark_message_complete so the dashboard can set any flag
    state. Returns True on success, False otherwise.
    """
    mapping = {
        "marked": _OL_FLAG_MARKED,
        "complete": _OL_FLAG_COMPLETE,
        "none": _OL_NO_FLAG,
    }
    if state not in mapping:
        log.warning("unknown flag state %r (use marked/complete/none)", state)
        return False
    if not entry_id:
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        item = namespace.GetItemFromID(entry_id)
    except Exception as exc:
        log.warning("could not resolve mail %s: %s", entry_id[:12], exc)
        return False
    try:
        item.FlagStatus = mapping[state]
        if state == "complete":
            try:
                from datetime import datetime

                item.TaskCompletedDate = datetime.now()
            except Exception:
                pass
        item.Save()
        log.info("flag -> %s (mail: %s)", state, entry_id[:12])
        return True
    except Exception as exc:  # pragma: no cover
        log.warning("could not set flag on mail %s: %s", entry_id[:12], exc)
        return False


def set_message_categories(entry_id: str, categories: Sequence[str]) -> bool:
    """Replace a mail's categories with the given list (locale-safe)."""
    if not entry_id:
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        item = namespace.GetItemFromID(entry_id)
    except Exception as exc:
        log.warning("could not resolve mail %s: %s", entry_id[:12], exc)
        return False
    try:
        # Outlook accepts a comma-separated string; it normalises internally.
        item.Categories = ", ".join(c.strip() for c in categories if c.strip())
        item.Save()
        log.info("categories set on %s: %s", entry_id[:12], list(categories))
        return True
    except Exception as exc:  # pragma: no cover
        log.warning("could not set categories on %s: %s", entry_id[:12], exc)
        return False


def add_message_category(entry_id: str, category: str) -> bool:
    """Add a single category to a mail (keeping existing ones)."""
    if not entry_id or not category.strip():
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        item = namespace.GetItemFromID(entry_id)
        current = _split_categories(getattr(item, "Categories", "") or "")
    except Exception as exc:
        log.warning("could not resolve mail %s: %s", entry_id[:12], exc)
        return False
    if category.strip() in current:
        return True  # already present
    current.append(category.strip())
    return set_message_categories(entry_id, current)


def remove_message_category(entry_id: str, category: str) -> bool:
    """Remove a single category from a mail (keeping the others)."""
    if not entry_id:
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        item = namespace.GetItemFromID(entry_id)
        current = _split_categories(getattr(item, "Categories", "") or "")
    except Exception as exc:
        log.warning("could not resolve mail %s: %s", entry_id[:12], exc)
        return False
    remaining = [c for c in current if c.lower() != category.strip().lower()]
    if len(remaining) == len(current):
        return True  # nothing to remove
    return set_message_categories(entry_id, remaining)


def list_master_categories() -> list[dict]:
    """List the master category list (name + color index + id)."""
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        cats = namespace.Categories
    except Exception as exc:
        log.warning("could not read master categories: %s", exc)
        return []
    rows: list[dict] = []
    for c in cats:
        try:
            rows.append(
                {
                    "name": c.Name,
                    "color": int(getattr(c, "Color", 0) or 0),
                    "category_id": getattr(c, "CategoryID", "") or "",
                }
            )
        except Exception:
            continue
    return rows


def add_master_category(name: str, color: int = 0) -> bool:
    """Add a category to the master list. color is an OlCategoryColor int.

    color=0 (olCategoryColorNone) lets Outlook pick the first unused color.
    """
    if not name.strip():
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        cats = namespace.Categories
        # Avoid duplicates (Outlook would raise)
        for c in cats:
            if c.Name.lower() == name.strip().lower():
                log.info("master category already exists: %s", name)
                return True
        if color:
            cats.Add(name.strip(), color)
        else:
            cats.Add(name.strip())
        log.info("master category added: %s (color=%s)", name, color)
        return True
    except Exception as exc:  # pragma: no cover
        log.warning("could not add master category %r: %s", name, exc)
        return False


def remove_master_category(name: str) -> bool:
    """Remove a category from the master list by name."""
    if not name.strip():
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        cats = namespace.Categories
        target = None
        for c in cats:
            if c.Name.lower() == name.strip().lower():
                target = c
                break
        if target is None:
            log.info("master category not found: %s", name)
            return False
        cats.Remove(target.CategoryID)
        log.info("master category removed: %s", name)
        return True
    except Exception as exc:  # pragma: no cover
        log.warning("could not remove master category %r: %s", name, exc)
        return False


def rename_master_category(old_name: str, new_name: str) -> bool:
    """Rename a category in the master list (color/shortcut preserved)."""
    if not old_name.strip() or not new_name.strip():
        return False
    try:
        outlook = _get_outlook()
        namespace = outlook.GetNamespace("MAPI")
        cats = namespace.Categories
        for c in cats:
            if c.Name.lower() == old_name.strip().lower():
                c.Name = new_name.strip()
                log.info("master category renamed: %s -> %s", old_name, new_name)
                return True
        log.info("master category not found: %s", old_name)
        return False
    except Exception as exc:  # pragma: no cover
        log.warning("could not rename master category: %s", exc)
        return False


def send_message(
    to: str,
    subject: str,
    body: str,
    attachments: Sequence[str | Path] | None = None,
    *,
    dry_run: bool = True,
) -> dict:
    attachments = attachments or []
    missing = [str(a) for a in attachments if not Path(a).is_file()]
    if missing:
        raise FileNotFoundError(f"attachment missing: {missing}")

    outlook = _get_outlook()
    mail = outlook.CreateItem(_OL_MAIL_ITEM)
    mail.To = to
    mail.Subject = subject
    mail.Body = body
    for a in attachments:
        mail.Attachments.Add(str(Path(a).resolve()))

    status = "sent" if not dry_run else "draft"
    if dry_run:
        mail.Save()
    else:
        mail.Send()

    log.info(
        "mail %s -> %s | subject: %s | attachments: %d",
        status,
        to,
        subject,
        len(attachments),
    )
    return {
        "to": to,
        "subject": subject,
        "attachments": [str(a) for a in attachments],
        "dry_run": dry_run,
        "status": status,
    }


def _main() -> None:
    import argparse

    parser = argparse.ArgumentParser(
        description="Outlook helper (draft / fetch / list)."
    )
    parser.add_argument(
        "--list-folders",
        action="store_true",
        help="List all Outlook folders (diagnostic) and exit.",
    )
    parser.add_argument(
        "--fetch",
        metavar="OUTDIR",
        help="Instead of a draft: fetch PDF attachments from the folder to OUTDIR.",
    )
    parser.add_argument(
        "--folder", default="ScanToMe", help="Outlook folder (default ScanToMe)"
    )
    parser.add_argument("--all", action="store_true", help="also fetch read mails")
    parser.add_argument("--to", help="recipient (only needed for draft/send)")
    parser.add_argument("--subject", default="PostPilot Test")
    parser.add_argument("--body", default="PostPilot test draft.")
    parser.add_argument("--attach", nargs="*", default=[])
    parser.add_argument(
        "--send", action="store_true", help="actually send (else draft)"
    )
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO, format="%(levelname)s %(name)s: %(message)s"
    )
    if args.list_folders:
        for p in list_all_folders():
            print(p)
        return
    if args.fetch:
        rows = fetch_pdf_attachments(
            args.fetch, folder_path=args.folder, only_unread=not args.all
        )
        for r in rows:
            print(r["pdf_path"])
        print(f"\n{len(rows)} PDF attachment(s) saved.")
        return
    if not args.to:
        parser.error("--to is required (except with --fetch)")
    res = send_message(
        args.to, args.subject, args.body, args.attach, dry_run=not args.send
    )
    print(res)


if __name__ == "__main__":
    _main()
