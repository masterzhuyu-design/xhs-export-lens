#!/usr/bin/env python3
"""Analyze a user-selected Xiaohongshu account export without network or writes."""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import math
import re
import statistics
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable


ALIASES: dict[str, tuple[str, ...]] = {
    "title": ("标题", "笔记标题", "作品标题", "title", "note_title"),
    "author": ("作者", "博主", "账号", "author", "creator"),
    "note_id": ("笔记id", "作品id", "note_id", "item_id"),
    "published_at": (
        "发布时间",
        "发布日期",
        "发布时刻",
        "publish_time",
        "published_at",
        "publish_date",
    ),
    "impressions": ("曝光量", "曝光", "展现量", "impressions", "impression"),
    "reads": ("阅读量", "观看量", "播放量", "阅读", "views", "reads", "read"),
    "likes": ("点赞量", "点赞数", "点赞", "likes", "like"),
    "saves": ("收藏量", "收藏数", "收藏", "saves", "save", "collects", "collect"),
    "comments": ("评论量", "评论数", "评论", "comments", "comment"),
    "shares": ("分享量", "分享数", "分享", "shares", "share"),
    "follows": ("涨粉数", "新增关注", "关注转化", "follows", "follow"),
    "completion_rate": (
        "完播率",
        "阅读完成率",
        "完成率",
        "completion_rate",
        "finish_rate",
    ),
}

COUNT_METRICS = (
    "impressions",
    "reads",
    "likes",
    "saves",
    "comments",
    "shares",
    "follows",
)
RATE_METRICS = ("completion_rate",)
SENSITIVE_FIELDS = ("title", "author", "note_id")
MAX_INPUT_BYTES = 64 * 1024 * 1024
MAX_XLSX_UNCOMPRESSED_BYTES = 256 * 1024 * 1024
MAX_XLSX_ENTRY_COUNT = 10000


def normalize_header(value: Any) -> str:
    return re.sub(r"[\s_\-（）()]+", "", str(value or "").strip().casefold())


ALIAS_LOOKUP = {
    normalize_header(alias): canonical
    for canonical, aliases in ALIASES.items()
    for alias in aliases
}


def sha256_file(path: Path) -> str:
    return "sha256:" + hashlib.sha256(path.read_bytes()).hexdigest()


def decode_csv(raw: bytes) -> tuple[str, str]:
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    raise ValueError("CSV is not valid UTF-8, UTF-8 BOM, or GB18030 text")


def read_csv(path: Path) -> tuple[list[str], list[dict[str, Any]], str]:
    text, encoding = decode_csv(path.read_bytes())
    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
    except csv.Error:
        dialect = csv.excel
    reader = csv.DictReader(io.StringIO(text, newline=""), dialect=dialect)
    if not reader.fieldnames:
        raise ValueError("CSV has no header row")
    headers = [str(header or "").strip() for header in reader.fieldnames]
    reader.fieldnames = headers
    rows = [dict(row) for row in reader]
    return headers, rows, encoding


def read_xlsx(path: Path) -> tuple[list[str], list[dict[str, Any]], str]:
    try:
        with zipfile.ZipFile(path) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_XLSX_ENTRY_COUNT:
                raise ValueError("XLSX contains too many archive entries")
            if sum(entry.file_size for entry in entries) > MAX_XLSX_UNCOMPRESSED_BYTES:
                raise ValueError("XLSX expands beyond the local analysis safety limit")
    except zipfile.BadZipFile as exc:
        raise ValueError("XLSX is not a valid Office archive") from exc

    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError(
            "XLSX input requires openpyxl; install it explicitly or export CSV"
        ) from exc

    workbook = load_workbook(filename=path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        iterator = sheet.iter_rows(values_only=True)
        first = next(iterator, None)
        if first is None:
            raise ValueError("XLSX has no header row")
        headers = [
            str(value).strip() if value is not None and str(value).strip() else f"column_{index + 1}"
            for index, value in enumerate(first)
        ]
        rows: list[dict[str, Any]] = []
        for values in iterator:
            rows.append(
                {
                    header: values[index] if index < len(values) else None
                    for index, header in enumerate(headers)
                }
            )
        return headers, rows, "xlsx"
    finally:
        workbook.close()


def read_table(path: Path) -> tuple[list[str], list[dict[str, Any]], str, str]:
    suffix = path.suffix.casefold()
    if suffix in (".csv", ".tsv", ".txt"):
        headers, rows, encoding = read_csv(path)
        return headers, rows, "csv", encoding
    if suffix == ".xlsx":
        headers, rows, encoding = read_xlsx(path)
        return headers, rows, "xlsx", encoding
    raise ValueError("Supported account exports are CSV, TSV, TXT, and XLSX")


def map_columns(headers: Iterable[str]) -> tuple[dict[str, str], list[str], list[str]]:
    mapped: dict[str, str] = {}
    unmapped: list[str] = []
    duplicates: list[str] = []
    for header in headers:
        canonical = ALIAS_LOOKUP.get(normalize_header(header))
        if canonical is None:
            unmapped.append(header)
        elif canonical in mapped:
            duplicates.append(header)
        else:
            mapped[canonical] = header
    return mapped, unmapped, duplicates


def parse_number(value: Any, *, rate: bool = False) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        if not math.isfinite(number):
            return None
        if rate and 1 < number <= 100:
            return number / 100.0
        return number

    text = str(value).strip().casefold()
    if not text or text in {"-", "--", "n/a", "na", "null", "none"}:
        return None
    text = text.replace(",", "").replace("，", "").replace(" ", "")
    is_percent = text.endswith("%")
    if is_percent:
        text = text[:-1]
    multiplier = 1.0
    suffixes = (("万", 10000.0), ("w", 10000.0), ("千", 1000.0), ("k", 1000.0))
    for suffix, factor in suffixes:
        if text.endswith(suffix):
            multiplier = factor
            text = text[: -len(suffix)]
            break
    if not re.fullmatch(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        return None
    number = float(text) * multiplier
    if not math.isfinite(number):
        return None
    if is_percent:
        return number / 100.0
    if rate and multiplier == 1.0 and 1 < number <= 100:
        return number / 100.0
    return number


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    normalized = text.replace("年", "-").replace("月", "-").replace("日", "")
    try:
        return datetime.fromisoformat(normalized.replace("Z", "+00:00")).date()
    except ValueError:
        pass
    for pattern in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(normalized, pattern).date()
        except ValueError:
            continue
    return None


def percentile(values: list[float], quantile: float) -> float:
    ordered = sorted(values)
    if len(ordered) == 1:
        return ordered[0]
    position = (len(ordered) - 1) * quantile
    lower = math.floor(position)
    upper = math.ceil(position)
    if lower == upper:
        return ordered[lower]
    weight = position - lower
    return ordered[lower] * (1.0 - weight) + ordered[upper] * weight


def compact_number(value: float) -> float | int:
    rounded = round(value, 6)
    return int(rounded) if rounded.is_integer() else rounded


def distribution(values: list[float]) -> dict[str, float | int] | None:
    clean = [value for value in values if math.isfinite(value)]
    if not clean:
        return None
    median = statistics.median(clean)
    result: dict[str, float | int] = {
        "n": len(clean),
        "p25": compact_number(percentile(clean, 0.25)),
        "median": compact_number(float(median)),
        "p75": compact_number(percentile(clean, 0.75)),
        "max": compact_number(max(clean)),
    }
    if median > 0:
        result["max_to_median"] = compact_number(max(clean) / median)
    return result


def sample_guard(row_count: int) -> dict[str, Any]:
    if row_count < 5:
        level = "row_only_no_pattern_claim"
    elif row_count < 15:
        level = "hypothesis_only"
    else:
        level = "descriptive_pattern_candidate"
    return {
        "level": level,
        "row_count": row_count,
        "may_generate_hypothesis": row_count >= 5,
        "may_select_primary_change": False,
    }


def analyze(path: Path) -> dict[str, Any]:
    if not path.is_file():
        raise FileNotFoundError(f"Account export not found: {path}")
    input_bytes = path.stat().st_size
    if input_bytes > MAX_INPUT_BYTES:
        raise ValueError("Account export exceeds the 64 MiB local analysis limit")

    headers, rows, file_format, encoding = read_table(path)
    mapped, unmapped, duplicate_mappings = map_columns(headers)
    metric_values: dict[str, list[float]] = {name: [] for name in COUNT_METRICS + RATE_METRICS}
    derived_values: dict[str, list[float]] = {
        "read_per_impression": [],
        "like_per_read": [],
        "save_per_read": [],
        "comment_per_read": [],
        "share_per_read": [],
        "follow_per_read": [],
    }
    published_dates: list[date] = []

    for row in rows:
        parsed: dict[str, float | None] = {}
        for metric in COUNT_METRICS:
            header = mapped.get(metric)
            value = parse_number(row.get(header)) if header else None
            parsed[metric] = value
            if value is not None:
                metric_values[metric].append(value)
        for metric in RATE_METRICS:
            header = mapped.get(metric)
            value = parse_number(row.get(header), rate=True) if header else None
            parsed[metric] = value
            if value is not None:
                metric_values[metric].append(value)

        date_header = mapped.get("published_at")
        published = parse_date(row.get(date_header)) if date_header else None
        if published is not None:
            published_dates.append(published)

        impressions = parsed.get("impressions")
        reads = parsed.get("reads")
        if impressions is not None and impressions > 0 and reads is not None:
            derived_values["read_per_impression"].append(reads / impressions)
        if reads is not None and reads > 0:
            for numerator, rate_name in (
                ("likes", "like_per_read"),
                ("saves", "save_per_read"),
                ("comments", "comment_per_read"),
                ("shares", "share_per_read"),
                ("follows", "follow_per_read"),
            ):
                value = parsed.get(numerator)
                if value is not None:
                    derived_values[rate_name].append(value / reads)

    metric_distributions = {
        name: summary
        for name, values in metric_values.items()
        if (summary := distribution(values)) is not None
    }
    derived_distributions = {
        name: summary
        for name, values in derived_values.items()
        if (summary := distribution(values)) is not None
    }
    date_range = {
        "n": len(published_dates),
        "from": min(published_dates).isoformat() if published_dates else None,
        "to": max(published_dates).isoformat() if published_dates else None,
    }

    return {
        "schema": "xhs-local-account-export-analytics-v1",
        "status": "ready" if metric_distributions else "insufficient_fields",
        "input": {
            "file_sha256": sha256_file(path),
            "bytes": input_bytes,
            "format": file_format,
            "encoding": encoding,
        },
        "row_count": len(rows),
        "column_mapping": {
            "mapped_fields": list(mapped.keys()),
            "unmapped_count": len(unmapped),
            "duplicate_mapping_count": len(duplicate_mappings),
            "sensitive_fields_detected": [name for name in SENSITIVE_FIELDS if name in mapped],
        },
        "published_date_range": date_range,
        "metric_distributions": metric_distributions,
        "derived_rate_distributions": derived_distributions,
        "sample_guard": sample_guard(len(rows)),
        "decision_boundary": {
            "causal_authority": "descriptive_only",
            "non_overlapping_window_replacement": False,
            "may_replace_live_account_snapshot": False,
            "may_enter_single_change_decision": False,
        },
        "safety": {
            "network_access": False,
            "filesystem_writes": [],
            "row_level_content_emitted": False,
            "secret_values_emitted": False,
            "max_input_bytes": MAX_INPUT_BYTES,
            "max_xlsx_uncompressed_bytes": MAX_XLSX_UNCOMPRESSED_BYTES,
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Read-only local analytics for a user-selected Xiaohongshu export."
    )
    parser.add_argument("input_path", help="CSV, TSV, TXT, or XLSX account export")
    parser.add_argument("--pretty", action="store_true", help="indent stdout JSON")
    args = parser.parse_args()

    result = analyze(Path(args.input_path).expanduser().resolve())
    print(
        json.dumps(
            result,
            ensure_ascii=False,
            sort_keys=True,
            indent=2 if args.pretty else None,
            separators=None if args.pretty else (",", ":"),
        )
    )
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, RuntimeError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(2)
