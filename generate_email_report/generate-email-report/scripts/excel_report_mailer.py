#!/usr/bin/env python
"""Refresh an Excel report from config and optionally prepare/send Outlook mail."""

from __future__ import annotations

import argparse
import csv
import json
import shutil
import sys
import urllib.request
from pathlib import Path
from typing import Any

try:
    import openpyxl
    from openpyxl.drawing.image import Image as OpenpyxlImage
except ImportError as exc:  # pragma: no cover - environment dependent
    raise SystemExit("Missing dependency: install openpyxl to use this script.") from exc


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def fetch_text(url: str) -> str:
    with urllib.request.urlopen(url, timeout=60) as response:
        charset = response.headers.get_content_charset() or "utf-8"
        return response.read().decode(charset)


def load_source(name: str, spec: dict[str, Any]) -> Any:
    source_type = spec["type"]
    if source_type == "json":
        return load_json(Path(spec["path"]))
    if source_type == "csv":
        with Path(spec["path"]).open("r", encoding=spec.get("encoding", "utf-8-sig"), newline="") as handle:
            return list(csv.DictReader(handle))
    if source_type == "xlsx":
        wb = openpyxl.load_workbook(spec["path"], data_only=True)
        ws = wb[spec.get("sheet") or wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        headers = [str(value) if value is not None else f"column_{idx + 1}" for idx, value in enumerate(rows[0])]
        return [dict(zip(headers, row)) for row in rows[1:]]
    if source_type == "web_json":
        return json.loads(fetch_text(spec["url"]))
    if source_type == "web_text":
        return fetch_text(spec["url"])
    raise ValueError(f"Unsupported data source type for {name}: {source_type}")


def load_sources(config: dict[str, Any]) -> dict[str, Any]:
    return {name: load_source(name, spec) for name, spec in config.get("data_sources", {}).items()}


def resolve_path(root: dict[str, Any], dotted_path: str) -> Any:
    value: Any = root
    for part in dotted_path.split("."):
        if isinstance(value, list):
            value = value[int(part)]
        else:
            value = value[part]
    return value


def resolve_value(spec: dict[str, Any], data: dict[str, Any]) -> Any:
    if "value" in spec:
        return spec["value"]
    if "formula" in spec:
        return spec["formula"]
    if "value_from" in spec:
        return resolve_path(data, spec["value_from"])
    return ""


def replace_placeholders(wb: openpyxl.Workbook, placeholders: list[dict[str, Any]], data: dict[str, Any]) -> list[str]:
    missing: list[str] = []
    for placeholder in placeholders:
        token = placeholder["token"]
        replaced = False
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if not isinstance(cell.value, str) or token not in cell.value:
                        continue
                    replaced = True
                    if placeholder.get("type") == "image":
                        cell.value = None
                        image = OpenpyxlImage(placeholder["path"])
                        if "width" in placeholder:
                            image.width = placeholder["width"]
                        if "height" in placeholder:
                            image.height = placeholder["height"]
                        ws.add_image(image, cell.coordinate)
                    else:
                        value = resolve_value(placeholder, data)
                        cell.value = value if cell.value == token else cell.value.replace(token, str(value))
        if not replaced:
            missing.append(token)
    return missing


def apply_cell_updates(wb: openpyxl.Workbook, updates: list[dict[str, Any]], data: dict[str, Any]) -> None:
    for update in updates:
        ws = wb[update["sheet"]]
        ws[update["cell"]].value = resolve_value(update, data)


def refresh_workbook(config: dict[str, Any]) -> tuple[Path, list[str], dict[str, Any]]:
    workbook_path = Path(config["workbook_path"])
    output_path = Path(config.get("output_path") or workbook_path.with_name(f"{workbook_path.stem}_refreshed{workbook_path.suffix}"))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if workbook_path.resolve() != output_path.resolve():
        shutil.copy2(workbook_path, output_path)

    data = load_sources(config)
    keep_vba = output_path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(output_path, keep_vba=keep_vba)
    missing = replace_placeholders(wb, config.get("placeholders", []), data)
    apply_cell_updates(wb, config.get("cell_updates", []), data)
    wb.save(output_path)
    return output_path, missing, data


def calculate_with_excel(path: Path) -> None:
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:  # pragma: no cover - Windows dependent
        raise SystemExit("Missing dependency: install pywin32 to calculate with Excel COM.") from exc

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(path.resolve()))
        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        excel.CalculateFullRebuild()
        wb.Save()
        wb.Close(False)
    finally:
        excel.Quit()


def create_outlook_mail(path: Path, config: dict[str, Any], data: dict[str, Any], send_override: str | None) -> None:
    email = config.get("email", {})
    if not email.get("enabled"):
        return

    try:
        import win32com.client  # type: ignore
    except ImportError as exc:  # pragma: no cover - Windows dependent
        raise SystemExit("Missing dependency: install pywin32 to create Outlook mail.") from exc

    mode = send_override or email.get("mode", "draft")
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = ";".join(email.get("to", []))
    mail.CC = ";".join(email.get("cc", []))
    mail.Subject = render_text(email.get("subject", ""), config, data)
    if email.get("attach_workbook", False):
        mail.Attachments.Add(str(path.resolve()))

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(path.resolve()))
        ws = wb.Worksheets(email["paste_sheet"]) if email.get("paste_sheet") else wb.Worksheets(1)
        paste_range = ws.Range(email["paste_range"]) if email.get("paste_range") else ws.UsedRange
        paste_range.Copy()
        mail.Display()
        editor = mail.GetInspector.WordEditor
        selection = editor.Application.Selection
        before = render_text(email.get("body_before", ""), config, data)
        after = render_text(email.get("body_after", ""), config, data)
        if before:
            selection.TypeText(before)
        selection.PasteExcelTable(False, False, False)
        if after:
            selection.EndKey(6)
            selection.TypeText(after)
        wb.Close(False)
    finally:
        excel.Quit()

    if mode == "send":
        mail.Send()
    else:
        mail.Save()


def render_text(text: str, config: dict[str, Any], data: dict[str, Any]) -> str:
    for item in config.get("placeholders", []):
        if item.get("type") == "image":
            continue
        if item["token"] in text:
            text = text.replace(item["token"], str(resolve_value(item, data)))
    return text


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", required=True, help="Path to report JSON config.")
    parser.add_argument("--refresh-only", action="store_true", help="Only refresh and save the workbook.")
    parser.add_argument("--draft-email", action="store_true", help="Create an Outlook draft after refreshing.")
    parser.add_argument("--send-email", action="store_true", help="Send through Outlook after refreshing.")
    args = parser.parse_args()

    config = load_json(Path(args.config))
    output_path, missing, data = refresh_workbook(config)

    if config.get("calculation_mode") == "excel":
        calculate_with_excel(output_path)

    send_override = None
    if args.send_email:
        send_override = "send"
    elif args.draft_email:
        send_override = "draft"

    if not args.refresh_only:
        create_outlook_mail(output_path, config, data, send_override)

    print(f"Workbook refreshed: {output_path}")
    if missing:
        print("Unreplaced placeholders: " + ", ".join(missing), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
