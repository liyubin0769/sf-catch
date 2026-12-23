#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""顺丰香港网点数据抓取工具。

数据来源：
  1. 顺丰站地址     https://hk.sf-express.com/hk/tc/more/sf-store-address
  2. 顺丰自助柜地址 https://hk.sf-express.com/hk/tc/more/sf-locker
  3. 顺丰合作点地址 https://hk.sf-express.com/hk/tc/more/sf-service-partner-address
     - 1. OK便利店
     - 2. 小型連鎖店及個體商店（截图中的四个地区：香港島 / 九龍 / 新界 / 離島）

用法示例：
  python sf_hk_scraper.py
  python sf_hk_scraper.py --types partner --partner-sections 2
  python sf_hk_scraper.py --types all --partner-sections all --format csv xlsx json
  python sf_hk_scraper.py --regions 香港島 九龍 新界 離島
  python sf_hk_scraper.py --types store --format json --json-style grouped

JSON 默认结构（grouped）：
  {"香港島": [{"地區": "...", "點碼": "...", "網點簡稱": "...", "地址": "...", ...}], ...}
  即：顶层按地区分组，内层字段保留网页原始繁体表头。

依赖（抓取 PDF 和 Excel 时需要）：
  pip install pypdf openpyxl
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
import time
import urllib.request
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Iterable

BASE_URL = "https://hk.sf-express.com"
PAGES = {
    "store": BASE_URL + "/hk/tc/more/sf-store-address",
    "locker": BASE_URL + "/hk/tc/more/sf-locker",
    "partner": BASE_URL + "/hk/tc/more/sf-service-partner-address",
}
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "zh-Hant,zh;q=0.9,en;q=0.8",
}

FIELDS = [
    "类别",
    "地区分类",
    "地区",
    "网点名称",
    "代码",
    "地址",
    "服务范围",
    "服务时间",
    "限制",
    "来源",
    "来源网址",
    "PDF链接",
]

CODE_STORE = re.compile(r"^85[23][A-Z]{1,6}\d{0,6}$")
CODE_LOCKER = re.compile(r"^H85[23][A-Z0-9]+$")
CODE_PDF = re.compile(r"\b(85[23][A-Z]{0,4}\d{3,6})\b")
RECORD_START = re.compile(r"^\s*(\S.*?)\s+(85[23][A-Z]{0,4}\d{3,6})\s+(\S.*)$")


_LOG_CALLBACK = None


def set_log_callback(callback) -> None:
    """把日志转发给 GUI 等调用方；传入 None 恢复打印到控制台。"""
    global _LOG_CALLBACK
    _LOG_CALLBACK = callback


def log(msg: str) -> None:
    if _LOG_CALLBACK is not None:
        _LOG_CALLBACK(msg)
    else:
        print(msg, flush=True)


def clean(text: str) -> str:
    text = (
        text.replace("\xa0", " ")
        .replace("\u200b", "")
        .replace("\u3000", " ")
        .replace("\u2009", " ")
        .replace("\u202f", " ")
    )
    return re.sub(r"\s+", " ", text).strip()


def decode_next_payload(html_text: str) -> str:
    """把 Next.js 内嵌 JSON 中的转义 HTML 还原，方便统一解析。"""
    return (
        html_text.replace("\\u003c", "<")
        .replace("\\u003e", ">")
        .replace("\\u0026", "&")
        .replace("\\u002F", "/")
        .replace('\\"', '"')
    )


def fetch(url: str, timeout: int = 25, retries: int = 3) -> bytes:
    last_error: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            request = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(request, timeout=timeout) as response:
                return response.read()
        except Exception as exc:  # noqa: BLE001 - 网络错误需要重试
            last_error = exc
            log(f"  下载失败（第 {attempt}/{retries} 次）：{url} -> {exc}")
            if attempt < retries:
                time.sleep(attempt)
    raise RuntimeError(f"下载失败：{url}") from last_error


DISTRICT_REGION = {
    "上環": "香港島", "中環": "香港島", "西環": "香港島", "西營盤": "香港島",
    "堅尼地城": "香港島", "北角": "香港島", "炮台山": "香港島", "柴灣": "香港島",
    "筲箕灣": "香港島", "西灣河": "香港島", "灣仔": "香港島", "銅鑼灣": "香港島",
    "金鐘": "香港島", "香港仔": "香港島", "黃竹坑": "香港島", "薄扶林": "香港島",
    "尖沙咀": "九龍", "佐敦": "九龍", "油麻地": "九龍", "旺角": "九龍",
    "太子": "九龍", "深水埗": "九龍", "長沙灣": "九龍", "荔枝角": "九龍",
    "美孚": "九龍", "九龍城": "九龍", "土瓜灣": "九龍", "紅磡": "九龍",
    "黃大仙": "九龍", "慈雲山": "九龍", "新蒲崗": "九龍", "鑽石山": "九龍",
    "觀塘": "九龍", "牛頭角": "九龍", "藍田": "九龍", "油塘": "九龍",
    "秀茂坪": "九龍", "大角咀": "九龍", "九龍灣": "九龍", "何文田": "九龍",
    "沙田": "新界", "大圍": "新界", "馬鞍山": "新界", "荃灣": "新界",
    "青衣": "新界", "葵涌": "新界", "屯門": "新界", "元朗": "新界",
    "天水圍": "新界", "上水": "新界", "粉嶺": "新界", "大埔": "新界",
    "將軍澳": "新界", "西貢": "新界", "八鄉": "新界", "錦田": "新界",
    "赤鱲角": "離島", "東涌": "離島", "長洲": "離島", "南丫島": "離島",
    "坪洲": "離島", "梅窩": "離島", "大嶼山": "離島",
}


def classify_region(text: str, district: str = "") -> str:
    """按地址关键词归类，离岛需先于新界判断；地址无关键词时用地区名兜底。"""
    for keyword in ("澳門", "離島", "香港島", "九龍", "新界"):
        if keyword in text:
            return keyword
    return DISTRICT_REGION.get(district, "")


class TableParser(HTMLParser):
    """提取页面中所有 <table> 的二维文本。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._table: list[list[str]] | None = None
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs: Any) -> None:
        if tag in ("script", "style"):
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        if tag == "table":
            self._table = []
        elif tag == "tr" and self._table is not None:
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style"):
            self._skip_depth = max(0, self._skip_depth - 1)
            return
        if self._skip_depth:
            return
        if tag in ("td", "th") and self._cell is not None and self._row is not None:
            self._row.append(clean("".join(self._cell)))
            self._cell = None
        elif tag == "tr" and self._row is not None and self._table is not None:
            if any(self._row):
                self._table.append(self._row)
            self._row = None
        elif tag == "table" and self._table is not None:
            self.tables.append(self._table)
            self._table = None

    def handle_data(self, data: str) -> None:
        if not self._skip_depth and self._cell is not None:
            self._cell.append(data)


def parse_html_tables(html_text: str) -> list[list[list[str]]]:
    parser = TableParser()
    parser.feed(decode_next_payload(html_text))
    return parser.tables


def make_row(
    category: str,
    region_group: str,
    district: str,
    name: str,
    code: str,
    address: str,
    scope: str,
    hours: str,
    limits: str,
    source: str,
    source_url: str,
    pdf_url: str = "",
) -> dict[str, str]:
    return {
        "类别": category,
        "地区分类": region_group,
        "地区": district,
        "网点名称": name,
        "代码": code,
        "地址": address,
        "服务范围": scope,
        "服务时间": hours,
        "限制": limits,
        "来源": source,
        "来源网址": source_url,
        "PDF链接": pdf_url,
    }


STORE_TABLE_GROUPS = ("香港島", "九龍", "新界")


def store_group_name(index: int, table: list[list[str]]) -> str:
    """顺丰站页面按表格分区：香港島 / 九龍 / 新界 / 赤鱲角機場 / 澳門。"""
    preview = " ".join(" ".join(row) for row in table[:6])
    if "赤鱲角" in preview:
        return "赤鱲角機場"
    if "澳門" in preview:
        return "澳門"
    return STORE_TABLE_GROUPS[index] if index < len(STORE_TABLE_GROUPS) else f"表格{index + 1}"


def parse_store(html_text: str) -> list[dict[str, str]]:
    url = PAGES["store"]
    tables = parse_html_tables(html_text)
    results: list[dict[str, str]] = []
    for table_index, table in enumerate(tables):
        group = store_group_name(table_index, table)
        six_column_table = max((len(row) for row in table), default=0) <= 6
        last_district = ""
        for row in table:
            cells = list(row)
            # 合并单元格导致地区为空：首格本身就是点码时，补上上一行的地区
            if cells and CODE_STORE.match(cells[0]):
                cells.insert(0, last_district)
            cells = (cells + [""] * 10)[:10]
            district, code, name, address = cells[0], cells[1], cells[2], cells[3]
            address = re.sub(r"\s+\^", "^", address)
            if not CODE_STORE.match(code):
                continue
            if district:
                last_district = district
            hours = " / ".join(x for x in cells[4:7] if x)
            scope = " / ".join(x for x in cells[7:9] if x and x != "/")
            joined = " ".join(cells)
            if six_column_table:
                # 赤鱲角機場/澳門表格只有“星期一至六 / 星期日及勞工假期”两列营业时间
                weekday, saturday, holiday = cells[4], cells[4], cells[5]
            else:
                weekday, saturday, holiday = cells[4], cells[5], cells[6]
            raw = {
                "地區": district,
                "點碼": code,
                "網點簡稱": name,
                "地址": address,
                "星期一至五": weekday,
                "星期六": saturday,
                "星期日/假期": holiday,
                "冷運服務": cells[7],
                "行李服務": cells[8],
                "重量及尺寸限制": cells[9],
            }
            row = make_row(
                "顺丰站",
                classify_region(joined, district),
                district,
                name,
                code,
                address,
                scope,
                hours,
                cells[9],
                "顺丰站地址",
                url,
            )
            row["_group"] = group
            row["_raw"] = raw  # type: ignore[assignment]
            results.append(row)
    return results


LOCKER_TABLE_GROUPS = ("冷凍櫃", "新界", "九龍", "香港島", "澳門")


def locker_group_name(index: int, table: list[list[str]]) -> str:
    """自助柜页面按表格分区：冷凍櫃 / 新界 / 九龍 / 香港島 / 澳門。"""
    codes: list[str] = []
    first_addr = ""
    for row in table[1:]:
        cells = list(row)
        if cells and CODE_LOCKER.match(cells[0]):
            cells.insert(0, "")
        cells = (cells + [""] * 6)[:6]
        if CODE_LOCKER.match(cells[1]):
            codes.append(cells[1])
            if not first_addr:
                first_addr = cells[2]
    if codes and sum(1 for code in codes if code.endswith("S")) > len(codes) / 2:
        return "冷凍櫃"
    for keyword, name in (
        ("澳門", "澳門"),
        ("香港島", "香港島"),
        ("九龍", "九龍"),
        ("新界", "新界"),
    ):
        if keyword in first_addr:
            return name
    return LOCKER_TABLE_GROUPS[index] if index < len(LOCKER_TABLE_GROUPS) else f"表格{index + 1}"


def parse_locker(html_text: str) -> list[dict[str, str]]:
    url = PAGES["locker"]
    tables = parse_html_tables(html_text)
    results: list[dict[str, str]] = []
    for table_index, table in enumerate(tables):
        group = locker_group_name(table_index, table)
        has_self_send = len(table[0]) >= 6
        last_district = ""
        for row in table:
            cells = list(row)
            # 合并单元格导致地区为空：若首格本身就是网点代码，补上上一行地区
            if cells and CODE_LOCKER.match(cells[0]):
                cells.insert(0, last_district)
            cells = (cells + [""] * 6)[:6]
            district, code, address = cells[0], cells[1], cells[2]
            if not CODE_LOCKER.match(code):
                continue
            if district:
                last_district = district
            row = make_row(
                "顺丰自助柜",
                classify_region(address, district),
                district or last_district,
                "",
                code,
                address,
                cells[5],
                " / ".join(x for x in cells[3:5] if x),
                "",
                "顺丰自助柜地址",
                url,
            )
            raw: dict[str, str] = {
                "網點代碼": code,
                "自助櫃詳細地址": address,
                "開放時間(星期一至六)": cells[3],
                "開放時間(星期日／公眾假期)": cells[4],
            }
            if group != "冷凍櫃":
                raw = {"地區": district or last_district, **raw}
            if has_self_send:
                raw["是否開放自寄"] = cells[5]
            row["_group"] = group
            row["_raw"] = raw  # type: ignore[assignment]
            results.append(row)
    return results


def parse_partner_links(html_text: str) -> list[dict[str, str]]:
    """返回合作点页面里的 PDF 链接，含章节与地区标签。"""
    decoded = decode_next_payload(html_text)
    sections: list[tuple[int, str, str]] = []
    for match in re.finditer(
        r"<p[^>]*>(?:\s|&nbsp;|<[^>]+>)*([12])[\.．]\s*([^<:：]{1,30})[:：]?", decoded
    ):
        sections.append((match.start(), match.group(1), clean(match.group(2))))

    links: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()
    for match in re.finditer(r'<a href="([^"]+\.pdf)"[^>]*>(.*?)</a>', decoded, re.S):
        href = match.group(1)
        label = clean(re.sub(r"<[^>]+>", "", match.group(2)))
        section_no, section_name = "", ""
        for position, no, name in sections:
            if position < match.start():
                section_no, section_name = no, name
            else:
                break
        key = (section_no, href)
        if key in seen:
            continue
        seen.add(key)
        links.append(
            {
                "section_no": section_no,
                "section_name": section_name,
                "label": label,
                "url": BASE_URL + href if href.startswith("/") else href,
            }
        )
    return links


def split_hours_and_limits(rest: str) -> tuple[str, str, str]:
    """把 PDF 中地址之后的文字拆成：服务范围 / 服务时间 / 快件限制。"""
    rest = clean(rest)
    scope = ""
    scope_match = re.match(
        r"^(?:\([^)]*\)|（[^）]*）)?\s*"
        r"((?:取件|本地寄件|派件|寄件)(?:\s*/\s*(?:取件|本地寄件|派件|寄件))*)",
        rest,
    )
    if scope_match:
        scope = clean(scope_match.group(1))
        rest = rest[scope_match.end() :]

    limit_pos = re.search(r"(?:取件|最大)?體積[:：]?|(?:取件)?重量(?:限制)?[:：]?", rest)
    if limit_pos:
        hours = clean(rest[: limit_pos.start()])
        limits = clean(rest[limit_pos.start() :])
    else:
        hours, limits = clean(rest), ""
    return scope, hours, limits


def parse_pdf(data: bytes, link: dict[str, str]) -> list[dict[str, str]]:
    try:
        from pypdf import PdfReader
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError(
            "解析 PDF 需要 pypdf，请先执行：pip install pypdf"
        ) from exc

    reader = PdfReader(io.BytesIO(data))
    text = "\n".join((page.extract_text() or "") for page in reader.pages)
    is_asp = "小型連鎖店" in text or link["section_no"] == "2"
    category = link["section_name"] or ("小型連鎖店及個體商店" if is_asp else "OK便利店")
    region_group = ""
    for word in ("香港島", "九龍", "新界", "離島", "澳門"):
        if word in link["label"]:
            region_group = word
            break

    records: list[dict[str, str]] = []
    current: dict[str, Any] | None = None
    for raw_line in text.splitlines():
        line = clean(raw_line)
        if not line:
            continue
        if (
            "快件限制" in line
            or ("地區" in line and "點碼" in line)
            or "順豐速運" in line
            or line.startswith("服務範圍")
            or re.fullmatch(r"\d+\s*/\s*\d+", line)
        ):
            continue
        match = RECORD_START.match(line)
        if match:
            if current:
                records.append(current)
            current = {
                "prefix": match.group(1),
                "code": match.group(2),
                "parts": [match.group(3)],
            }
        elif current is not None:
            current["parts"].append(line)
    if current:
        records.append(current)

    results: list[dict[str, str]] = []
    for record in records:
        code = record["code"]
        full = " ".join(record["parts"])
        marker = re.search(r"\^\s*" + re.escape(code) + r"\s*\^", full)
        if marker:
            address = clean(full[: marker.start()])
            rest = full[marker.end() :]
        else:
            # 少数记录缺少结尾的 ^点码^，用“取件”等内容作为分界
            fallback = re.search(r"\b(?:取件|本地寄件|24小時|\d{1,2}:\d{2})", full)
            address = clean(full[: fallback.start()]) if fallback else full
            rest = full[fallback.start() :] if fallback else ""
        tokens = clean(record["prefix"]).split(" ")
        district = tokens[0] if tokens else ""
        name = " ".join(tokens[1:]) if is_asp and len(tokens) > 1 else ""
        scope, hours, limits = split_hours_and_limits(rest)
        row = make_row(
            category,
            classify_region(address, district) or region_group,
            district,
            name,
            code,
            address,
            scope,
            hours,
            limits,
            "顺丰合作点地址",
            PAGES["partner"],
            link["url"],
        )
        row["_group"] = classify_region(address, district) or region_group or "其他"
        row["_raw"] = {  # type: ignore[assignment]
            "地區": district,
            "店鋪名稱": name,
            "點碼": code,
            "地址": address,
            "服務範圍": scope,
            "服務時間": hours,
            "快件限制": limits,
        }
        results.append(row)
    return results


def parse_partner(
    html_text: str,
    sections: Iterable[str],
    cache_dir: Path | None = None,
) -> list[dict[str, str]]:
    links = parse_partner_links(html_text)
    wanted = set(sections)
    links = [link for link in links if not wanted or link["section_no"] in wanted]
    if not links:
        log("  警告：没有找到符合条件的 PDF 链接")
        return []

    results: list[dict[str, str]] = []
    for index, link in enumerate(links, 1):
        name = link["url"].rsplit("/", 1)[-1]
        log(f"  [{index}/{len(links)}] {link['section_name']} {link['label']} -> {name}")
        cache_file = cache_dir / name if cache_dir else None
        if cache_file and cache_file.exists():
            data = cache_file.read_bytes()
        else:
            data = fetch(link["url"])
            if cache_file:
                cache_file.write_bytes(data)
        rows = parse_pdf(data, link)
        log(f"      解析到 {len(rows)} 条记录")
        results.extend(rows)
    return results


def write_grouped_json(rows: list[dict[str, str]], path: Path) -> None:
    """按地区分组、保留网页原始繁体表头的 JSON 结构。"""
    multiple_categories = len({row["类别"] for row in rows}) > 1
    grouped: dict[str, list[dict[str, str]]] = {}
    for row in rows:
        group = row.get("_group") or row["地区分类"] or "其他"
        raw = dict(row.get("_raw") or {})  # type: ignore[arg-type]
        if multiple_categories:
            raw = {"类别": row["类别"], **raw}
        grouped.setdefault(group, []).append(raw)
    path.write_text(
        json.dumps(grouped, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def write_outputs(
    rows: list[dict[str, str]],
    out_dir: Path,
    formats: list[str],
    json_style: str = "grouped",
) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    if "csv" in formats:
        path = out_dir / "sf_outlets.csv"
        with path.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.DictWriter(handle, fieldnames=FIELDS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(rows)
        log(f"已输出 CSV：{path}")

    if "json" in formats:
        path = out_dir / "sf_outlets.json"
        if json_style == "grouped":
            write_grouped_json(rows, path)
        else:
            path.write_text(
                json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        log(f"已输出 JSON：{path}")

    if "xlsx" in formats:
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Alignment, Font, PatternFill
            from openpyxl.utils import get_column_letter
        except ImportError:  # pragma: no cover
            log("跳过 XLSX：请先执行 pip install openpyxl")
        else:
            path = out_dir / "sf_outlets.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "全部网点"
            sheet.append(FIELDS)
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="D32F2F")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for row in rows:
                sheet.append([row[field] for field in FIELDS])
            widths = [18, 12, 14, 30, 16, 60, 20, 40, 36, 20, 60, 60]
            for index, width in enumerate(widths, 1):
                sheet.column_dimensions[get_column_letter(index)].width = width
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for row_cells in sheet.iter_rows(min_row=2):
                for cell in row_cells:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)

            categories: dict[str, list[dict[str, str]]] = {}
            for row in rows:
                categories.setdefault(row["类别"] or "其他", []).append(row)
            for category, items in categories.items():
                sub = workbook.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", category)[:31])
                sub.append(FIELDS)
                for cell in sub[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="D32F2F")
                for item in items:
                    sub.append([item[field] for field in FIELDS])
                for index, width in enumerate(widths, 1):
                    sub.column_dimensions[get_column_letter(index)].width = width
                sub.freeze_panes = "A2"
                sub.auto_filter.ref = sub.dimensions

            workbook.save(path)
            log(f"已输出 XLSX：{path}")


def run_scrape(
    types: Iterable[str],
    sections: Iterable[str],
    regions: Iterable[str],
    formats: Iterable[str],
    out_dir: Path,
    timeout: int = 25,
    no_cache: bool = False,
    json_style: str = "grouped",
) -> tuple[list[dict[str, str]], int]:
    """供命令行和图形界面共用的抓取入口，返回（数据行, 状态）。"""
    out_dir = Path(out_dir).expanduser().resolve()
    cache_dir = out_dir / "pdf_cache"
    if not no_cache:
        cache_dir.mkdir(parents=True, exist_ok=True)

    selected = set(types)
    if "all" in selected:
        selected = {"store", "locker", "partner"}
    section_list = [] if "all" in sections else list(sections)

    rows: list[dict[str, str]] = []
    for kind in ("store", "locker", "partner"):
        if kind not in selected:
            continue
        url = PAGES[kind]
        log(f"正在抓取：{url}")
        try:
            html_bytes = fetch(url, timeout=timeout)
        except RuntimeError as exc:
            log(f"  跳过：{exc}")
            continue
        html_text = html_bytes.decode("utf-8", errors="replace")
        if kind == "store":
            found = parse_store(html_text)
        elif kind == "locker":
            found = parse_locker(html_text)
        else:
            found = parse_partner(
                html_text, section_list, None if no_cache else cache_dir
            )
        log(f"  共 {len(found)} 条记录")
        rows.extend(found)

    if regions:
        wanted_regions = set(regions)
        rows = [row for row in rows if row["地区分类"] in wanted_regions]
        log(f"按地区筛选后剩余 {len(rows)} 条记录")

    if not rows:
        log("没有抓取到任何数据，未生成文件。")
        return [], 1

    log(f"总计 {len(rows)} 条记录，正在写出文件……")
    write_outputs(rows, out_dir, list(formats), json_style=json_style)
    return rows, 0


def main() -> int:
    if hasattr(sys.stdout, "reconfigure") and sys.stdout is not None:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="顺丰香港网点数据抓取工具")
    parser.add_argument(
        "--types",
        nargs="+",
        choices=["all", "store", "locker", "partner"],
        default=["all"],
        help="要抓取的网点类型，默认全部",
    )
    parser.add_argument(
        "--partner-sections",
        nargs="+",
        choices=["1", "2", "all"],
        default=["2"],
        help="合作点页面要解析的章节：1=OK便利店，2=小型連鎖店及個體商店，默认 2",
    )
    parser.add_argument("--out", default="sf_data", help="输出目录，默认 sf_data")
    parser.add_argument(
        "--format",
        nargs="+",
        choices=["csv", "xlsx", "json"],
        default=["csv", "xlsx", "json"],
        help="输出格式，默认 csv、xlsx 和 json",
    )
    parser.add_argument(
        "--regions",
        nargs="+",
        default=[],
        help="只保留指定地区（如：香港島 九龍 新界 離島），默认保留全部",
    )
    parser.add_argument(
        "--json-style",
        choices=["grouped", "flat"],
        default="grouped",
        help="JSON 结构：grouped=按地区分组且保留原始表头（默认），flat=扁平统一字段",
    )
    parser.add_argument("--timeout", type=int, default=25, help="网络超时秒数")
    parser.add_argument(
        "--no-cache", action="store_true", help="不缓存已下载的 PDF"
    )
    args = parser.parse_args()

    _, status = run_scrape(
        types=args.types,
        sections=args.partner_sections,
        regions=args.regions,
        formats=args.format,
        out_dir=Path(args.out),
        timeout=args.timeout,
        no_cache=args.no_cache,
        json_style=args.json_style,
    )
    return status


if __name__ == "__main__":
    raise SystemExit(main())
