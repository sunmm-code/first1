#!/usr/bin/env python3
"""Fetch location supervisor relation data and export to an Excel file (.xlsx)."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import pathlib
import urllib.error
import urllib.request
from typing import Any
import zipfile
from xml.sax.saxutils import escape

DEFAULT_URL = "https://dks360.dicos.com.cn/prod-api/sheet/store/locationList"


def parse_headers(header_args: list[str]) -> dict[str, str]:
    headers: dict[str, str] = {}
    for item in header_args:
        if ":" not in item:
            raise ValueError(f"Header format is invalid: {item!r}. Use 'Key: Value'.")
        key, value = item.split(":", 1)
        headers[key.strip()] = value.strip()
    return headers


def fetch_json(url: str, headers: dict[str, str], timeout: int) -> Any:
    request = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(request, timeout=timeout) as response:
        content_type = response.headers.get("Content-Type", "")
        body = response.read()
    try:
        return json.loads(body.decode("utf-8"))
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Response is not valid JSON. Content-Type={content_type!r}") from exc


def find_record_list(payload: Any) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return [item if isinstance(item, dict) else {"value": item} for item in payload]

    if isinstance(payload, dict):
        for key in ("rows", "list", "data", "result"):
            value = payload.get(key)
            if isinstance(value, list):
                return [item if isinstance(item, dict) else {"value": item} for item in value]
            if isinstance(value, dict):
                nested = find_record_list(value)
                if nested:
                    return nested

    flattened = flatten_object(payload)
    return [flattened]


def flatten_object(obj: Any, prefix: str = "") -> dict[str, Any]:
    flat: dict[str, Any] = {}
    if isinstance(obj, dict):
        for key, value in obj.items():
            new_prefix = f"{prefix}.{key}" if prefix else str(key)
            flat.update(flatten_object(value, new_prefix))
    elif isinstance(obj, list):
        if all(not isinstance(x, (dict, list)) for x in obj):
            flat[prefix or "value"] = json.dumps(obj, ensure_ascii=False)
        else:
            for idx, value in enumerate(obj):
                new_prefix = f"{prefix}[{idx}]" if prefix else f"[{idx}]"
                flat.update(flatten_object(value, new_prefix))
    else:
        flat[prefix or "value"] = obj
    return flat


def normalize_rows(records: list[dict[str, Any]]) -> tuple[list[str], list[dict[str, Any]]]:
    flattened_rows = [flatten_object(record) for record in records]
    columns: list[str] = []
    seen = set()
    for row in flattened_rows:
        for key in row.keys():
            if key not in seen:
                columns.append(key)
                seen.add(key)
    return columns, flattened_rows


def col_letter(n: int) -> str:
    letters = ""
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def cell_xml(ref: str, value: Any) -> str:
    if value is None:
        return f'<c r="{ref}"/>'
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"><v>{value}</v></c>'
    text = escape(str(value))
    return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'


def build_sheet_xml(columns: list[str], rows: list[dict[str, Any]]) -> str:
    all_rows: list[str] = []
    header_cells = [cell_xml(f"{col_letter(i+1)}1", col) for i, col in enumerate(columns)]
    all_rows.append(f'<row r="1">{"".join(header_cells)}</row>')

    for ridx, row_data in enumerate(rows, start=2):
        cells = []
        for cidx, col in enumerate(columns, start=1):
            cells.append(cell_xml(f"{col_letter(cidx)}{ridx}", row_data.get(col)))
        all_rows.append(f'<row r="{ridx}">{"".join(cells)}</row>')

    dimension = f"A1:{col_letter(max(len(columns),1))}{max(len(rows)+1,1)}"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dimension}"/>'
        '<sheetData>'
        f'{"".join(all_rows)}'
        '</sheetData>'
        '</worksheet>'
    )


def write_xlsx(columns: list[str], rows: list[dict[str, Any]], output_path: pathlib.Path) -> None:
    sheet_xml = build_sheet_xml(columns, rows)
    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''
    root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''
    workbook = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="督导关系" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>'''
    workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>'''

    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def main() -> int:
    parser = argparse.ArgumentParser(description="Fetch督导关系并导出Excel")
    parser.add_argument("--url", default=DEFAULT_URL, help="接口地址")
    parser.add_argument("--timeout", type=int, default=30, help="请求超时（秒）")
    parser.add_argument("--header", action="append", default=[], help="请求头，格式：'Key: Value'，可重复")
    parser.add_argument(
        "--output",
        default=f"location_relations_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        help="输出Excel路径",
    )
    parser.add_argument("--input-json", help="从本地JSON文件读取（跳过网络请求）")
    args = parser.parse_args()

    headers = parse_headers(args.header)

    try:
        if args.input_json:
            payload = json.loads(pathlib.Path(args.input_json).read_text(encoding="utf-8"))
        else:
            payload = fetch_json(args.url, headers, args.timeout)
    except (urllib.error.URLError, TimeoutError) as exc:
        raise SystemExit(f"请求失败：{exc}")

    records = find_record_list(payload)
    columns, rows = normalize_rows(records)

    output_path = pathlib.Path(args.output)
    write_xlsx(columns, rows, output_path)
    print(f"已生成：{output_path}（{len(rows)} 条记录，{len(columns)} 列）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
