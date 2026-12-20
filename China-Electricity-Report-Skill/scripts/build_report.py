#!/usr/bin/env python3
"""Build the four-sheet report from evidence supplied by the research agent."""

import argparse
from collections import Counter, defaultdict
import csv
from datetime import date
import json
from pathlib import Path
import re
import sys
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "assets" / "template.xlsx"
ROSTER = ROOT / "references" / "suppliers.csv"
CATEGORIES = (
    "Transmission and Distribution Transformer",
    "Transmission and Distribution Switchgear",
    "Transmission and Distribution Cable",
    "Transmission and Distribution Overhead Lines",
    "Electricity Metering",
    "Electronics for Substation Protection and Control System",
    "Other Electricity Market",
)
HEADERS = {
    "RunControl": ("WeekKey", "StartDate", "EndDate"),
    "SourceRegister": (
        "SourceID", "WeekKey", "PublishedDate", "Publisher", "ArticleTitle",
        "SourceURL", "Geography", "MarketCategory", "SupplierName",
    ),
    "MarketInsight": (
        "MarketInsightID", "WeekKey", "MarketCategory", "ArticleTitle",
        "SupplierName", "SourceID", "SourceURL",
    ),
    "SupplierInsight": (
        "SupplierInsightID", "WeekKey", "SupplierID", "SupplierName",
        "SupplierNameCN", "MarketCategory", "ArticleTitle", "SourceID",
        "SourceURL",
    ),
}
WIDTHS = {
    "RunControl": (22, 16.7, 16.7),
    "SourceRegister": (11, 22, 15, 20, 39, 35, 17, 36, 47),
    "MarketInsight": (18, 22, 38, 47, 40, 11, 35),
    "SupplierInsight": (18, 22, 11, 30, 30, 38, 47, 11, 35),
}
HEADER_FILL = PatternFill("solid", fgColor="163A50")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
BODY_FILLS = (
    PatternFill("solid", fgColor="FFFFFF"),
    PatternFill("solid", fgColor="F1F6F8"),
)
BODY_FONT = Font(name="Arial", size=10, color="1E3444")
LINK_FONT = Font(name="Arial", size=10, color="176E97", underline="single")
BODY_ALIGNMENT = Alignment(vertical="top", wrap_text=True)
TRACKING_PARAMETERS = {"fbclid", "gclid", "msclkid"}
VALID_SOURCE_TYPES = {"bidding", "nonbidding"}
VALID_COVERAGE_STATUSES = {"hit", "no_hit", "incomplete"}


def require_text(value, field):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{field} must be nonempty text")
    text = value.strip()
    if len(text) > 32767 or ILLEGAL_CHARACTERS_RE.search(text):
        raise ValueError(f"{field} contains text Excel cannot store")
    return text


def iso_date(value, field):
    value = require_text(value, field)
    if not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
        raise ValueError(f"{field} must use YYYY-MM-DD")
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise ValueError(f"{field} is not a valid calendar date") from exc


def require_list(value, field):
    if not isinstance(value, list):
        raise ValueError(f"{field} must be an array")
    return value


def load_roster():
    with ROSTER.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    names = {}
    for row in rows:
        supplier_id = require_text(row.get("supplier_id"), "supplier_id")
        name = require_text(row.get("name_cn"), "name_cn")
        if supplier_id in names or name in names.values():
            raise ValueError(f"The roster repeats {supplier_id} or {name}")
        names[supplier_id] = name
    if len(names) != 63:
        raise ValueError(f"The roster has {len(names)} suppliers and requires 63")
    return names


def canonical_url(url):
    parts = urlsplit(url)
    if (
        parts.scheme not in {"http", "https"} or not parts.hostname
        or parts.username is not None or any(char.isspace() for char in url)
    ):
        raise ValueError("url must point directly to a public HTTP(S) source")
    if not parts.path.rstrip("/") and not parts.query:
        raise ValueError("url must point to an article or notice, not a homepage")
    allowed_query = [
        (key, value)
        for key, value in parse_qsl(parts.query, keep_blank_values=True)
        if key.lower() not in TRACKING_PARAMETERS and not key.lower().startswith("utm_")
    ]
    return urlunsplit(("https", parts.netloc.lower(), parts.path.rstrip("/"),
                       urlencode(sorted(allowed_query)), ""))


def parse_source(raw, start, end, names):
    if not isinstance(raw, dict):
        raise ValueError("source must be an object")
    published = iso_date(raw.get("published_date"), "published_date")
    if not start <= published <= end:
        raise ValueError(f"published_date {published} is outside the reporting period")
    url = require_text(raw.get("url"), "url")
    source_type = require_text(raw.get("type"), "type")
    if source_type not in VALID_SOURCE_TYPES:
        raise ValueError("type must be bidding or nonbidding")
    categories = {
        require_text(value, "category")
        for value in require_list(raw.get("categories"), "categories")
    }
    if not categories or categories.difference(CATEGORIES):
        raise ValueError("categories must contain one or more recognized labels")
    supplier_ids = {
        require_text(value, "supplier_id")
        for value in require_list(raw.get("supplier_ids"), "supplier_ids")
    }
    if supplier_ids.difference(names):
        raise ValueError("supplier_ids contains an ID outside the roster")
    return canonical_url(url), {
        "published_date": published,
        "publisher": require_text(raw.get("publisher"), "publisher"),
        "title": require_text(raw.get("title"), "title"),
        "url": url,
        "geography": require_text(raw.get("geography"), "geography"),
        "type": source_type,
        "categories": categories,
        "supplier_ids": supplier_ids,
        "verification": [require_text(raw.get("verification"), "verification")],
    }


def collect_sources(raw_sources, start, end, names, issues):
    by_url = {}
    conflicted_urls = set()
    duplicates = 0
    by_fields = ("published_date", "publisher", "title", "type", "geography")
    for index, raw in enumerate(raw_sources, 1):
        try:
            key, source = parse_source(raw, start, end, names)
        except ValueError as exc:
            issues.append(f"Evidence source {index} was omitted because {exc}.")
            continue
        if key in conflicted_urls:
            continue
        if key not in by_url:
            by_url[key] = source
            continue
        existing = by_url[key]
        if any(existing[field] != source[field] for field in by_fields):
            issues.append(f"Evidence source {index} conflicts with another row for {key}. "
                          "The URL was omitted pending verification.")
            del by_url[key]
            conflicted_urls.add(key)
            continue
        duplicates += 1
        existing["categories"].update(source["categories"])
        existing["supplier_ids"].update(source["supplier_ids"])
        existing["verification"].extend(source["verification"])
    ordered = sorted(
        by_url.values(),
        key=lambda row: (-row["published_date"].toordinal(), row["publisher"], row["url"]),
    )
    for index, row in enumerate(ordered, 1):
        row["source_id"] = f"SRC{index:02d}"
    return ordered, duplicates


def audit_coverage(raw_coverage, names, sources, issues):
    submitted = defaultdict(list)
    for index, row in enumerate(raw_coverage, 1):
        supplier_id = row.get("supplier_id") if isinstance(row, dict) else None
        if not isinstance(supplier_id, str) or supplier_id not in names:
            issues.append(f"Coverage row {index} lacks a recognized supplier_id.")
            continue
        submitted[supplier_id].append(row)
    hits = defaultdict(list)
    for row in sources:
        for supplier_id in row["supplier_ids"]:
            hits[supplier_id].append({"source_id": row["source_id"], "url": row["url"]})

    coverage = []
    for supplier_id, name in names.items():
        rows = submitted[supplier_id]
        first = rows[0] if rows else {}
        searches = {}
        problems = []
        if len(rows) != 1:
            problems.append(f"expected one search record, received {len(rows)}")
        for field in ("bidding_search", "nonbidding_search"):
            try:
                searches[field] = require_text(first.get(field), field)
            except ValueError as exc:
                searches[field] = None
                problems.append(str(exc))
        stated_status = first.get("status")
        if not isinstance(stated_status, str) or stated_status not in VALID_COVERAGE_STATUSES:
            problems.append("status must be hit, no_hit, or incomplete")
        if stated_status == "incomplete":
            problems.append("research is incomplete")
        if stated_status == "hit" and not hits[supplier_id]:
            problems.append("reported a hit without an accepted source")
        if stated_status == "no_hit" and hits[supplier_id]:
            problems.append("reported no hit despite an accepted source")
        if problems:
            issues.append(f"{supplier_id} {name} has incomplete coverage ({', '.join(problems)}).")
        coverage.append({
            "supplier_id": supplier_id,
            "name_cn": name,
            **searches,
            "status": "incomplete" if problems else stated_status,
            "source_matches": hits[supplier_id],
            "issues": problems,
        })
    return coverage


def report_tables(start, end, sources, names):
    period_key = f"{start:%Y%m%d}_{end:%Y%m%d}"
    rows = {name: [] for name in HEADERS}
    rows["RunControl"].append((period_key, start, end))
    for record in sources:
        source_id = record["source_id"]
        title = record["title"]
        url = record["url"]
        categories = [category for category in CATEGORIES if category in record["categories"]]
        category_list = "；".join(categories)
        suppliers = [supplier_id for supplier_id in names if supplier_id in record["supplier_ids"]]
        supplier_list = "；".join(names[supplier_id] for supplier_id in suppliers) or "None"
        rows["SourceRegister"].append((
            source_id, period_key, record["published_date"], record["publisher"], title,
            url, record["geography"], category_list, supplier_list,
        ))
        for category in categories:
            market_id = f"MI{len(rows['MarketInsight']) + 1:03d}"
            rows["MarketInsight"].append((
                market_id, period_key, category, title, supplier_list, source_id, url,
            ))
        for supplier_id in suppliers:
            insight_id = f"SI{len(rows['SupplierInsight']) + 1:03d}"
            supplier_name = names[supplier_id]
            rows["SupplierInsight"].append((
                insight_id, period_key, supplier_id, supplier_name, supplier_name,
                category_list, title, source_id, url,
            ))
    return rows


def create_template(path):
    workbook = Workbook()
    workbook.remove(workbook.active)
    workbook.properties.title = "China Electricity Market"
    for name, headers in HEADERS.items():
        sheet = workbook.create_sheet(name)
        sheet.sheet_view.showGridLines = False
        sheet.append(headers)
        sheet.row_dimensions[1].height = 15 if name == "RunControl" else 33.75
        sheet.freeze_panes = "A2"
        for index, cell in enumerate(sheet[1], 1):
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            sheet.column_dimensions[get_column_letter(index)].width = WIDTHS[name][index - 1]
        for index in range(1, len(headers) + 1):
            cell = sheet.cell(2, index)
            cell.alignment = BODY_ALIGNMENT
            cell.font = BODY_FONT
        ref = f"A1:{get_column_letter(len(headers))}2"
        table = Table(displayName=f"Tbl{name}", ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        sheet.add_table(table)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def render_workbook(rows, output):
    workbook = load_workbook(TEMPLATE, keep_links=False)
    for name, values in rows.items():
        sheet = workbook[name]
        headers = HEADERS[name]
        for row_number, values_in_row in enumerate(values, 2):
            sheet.row_dimensions[row_number].height = 15 if name == "RunControl" else 40.5
            for index, value in enumerate(values_in_row, 1):
                cell = sheet.cell(row_number, index, value)
                cell.font = BODY_FONT
                cell.fill = BODY_FILLS[(row_number - 2) % 2]
                cell.alignment = BODY_ALIGNMENT
                if isinstance(value, str):
                    cell.data_type = "s"
                if isinstance(value, date):
                    cell.number_format = "yyyy-mm-dd"
                if headers[index - 1] == "SourceURL":
                    cell.hyperlink = value
                    cell.font = LINK_FONT
        table = sheet.tables[f"Tbl{name}"]
        table.ref = f"A1:{get_column_letter(len(headers))}{max(2, len(values) + 1)}"
        table.autoFilter = AutoFilter(ref=table.ref)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    with output.open("rb") as handle:
        reopened = load_workbook(handle)
        if reopened.sheetnames != list(HEADERS):
            raise ValueError("The saved workbook does not have the four expected worksheets")
        for name, expected_rows in rows.items():
            sheet = reopened[name]
            actual = list(sheet.values)
            populated_rows = sum(any(value is not None for value in row) for row in actual[1:])
            if actual[0] != HEADERS[name] or populated_rows != len(expected_rows):
                raise ValueError(f"The saved workbook did not preserve the {name} table")
        reopened.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("evidence", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--audit", type=Path, help="audit path, defaulting beside the workbook")
    args = parser.parse_args()
    audit_path = args.audit or args.output.with_name("Supplier_Search_Audit.json")
    if args.output.suffix.lower() != ".xlsx" or audit_path.suffix.lower() != ".json":
        raise ValueError("The workbook path must end in .xlsx and the audit path in .json")
    if args.evidence.resolve() in {args.output.resolve(), audit_path.resolve()}:
        raise ValueError("Input evidence and the output paths must be distinct")
    if args.output.resolve() == TEMPLATE.resolve():
        raise ValueError("Choose an output path outside the input template")

    evidence = json.loads(args.evidence.read_text(encoding="utf-8-sig"))
    if not isinstance(evidence, dict):
        raise ValueError("The evidence JSON must contain an object")
    start = iso_date(evidence.get("start_date"), "start_date")
    end = iso_date(evidence.get("end_date"), "end_date")
    if start > end:
        raise ValueError("start_date must be on or before end_date")
    names = load_roster()
    issues = []
    raw_sources = require_list(evidence.get("sources"), "sources")
    raw_coverage = require_list(evidence.get("coverage"), "coverage")
    sources, duplicates = collect_sources(raw_sources, start, end, names, issues)
    coverage = audit_coverage(raw_coverage, names, sources, issues)
    rows = report_tables(start, end, sources, names)

    counts = Counter(record["type"] for record in sources)
    source_total = len(sources)
    supplier_total = len(rows["SupplierInsight"])
    coverage_complete = sum(row["status"] != "incomplete" for row in coverage)
    bidding = counts["bidding"]
    nonbidding = counts["nonbidding"]
    if source_total < 10:
        issues.append(f"Only {source_total} distinct source URLs passed evidence validation. At least 10 are required.")
    if supplier_total < 10:
        issues.append(f"Only {supplier_total} distinct supplier and source pairs are present. At least 10 are required.")
    if not source_total or not 3 * source_total <= 10 * bidding <= 7 * source_total:
        issues.append(f"The mix of {bidding} bidding and {nonbidding} nonbidding sources is outside 30–70%.")
    summary = {
        "status": "partial" if issues else "passed_evidence_checks",
        "date_start": str(start),
        "date_end": str(end),
        "days_inclusive": (end - start).days + 1,
        "distinct_sources": source_total,
        "distinct_publishers": len({row["publisher"] for row in sources}),
        "market_insights": len(rows["MarketInsight"]),
        "supplier_insights": supplier_total,
        "bidding_sources": bidding,
        "nonbidding_sources": nonbidding,
        "bidding_percent": round(100 * bidding / source_total, 2) if source_total else None,
        "duplicate_source_rows_merged": duplicates,
        "suppliers_complete": coverage_complete,
        "suppliers_with_hits": sum(row["status"] == "hit" for row in coverage),
        "suppliers_with_no_eligible_hits": sum(row["status"] == "no_hit" for row in coverage),
        "suppliers_incomplete": len(names) - coverage_complete,
        "issues": issues,
    }
    audit_sources = [
        {
            "source_id": row["source_id"],
            "published_date": str(row["published_date"]),
            "publisher": row["publisher"],
            "title": row["title"],
            "url": row["url"],
            "type": row["type"],
            "supplier_ids": sorted(row["supplier_ids"]),
            "verification": list(dict.fromkeys(row["verification"])),
        }
        for row in sources
    ]
    render_workbook(rows, args.output)
    audit_path.parent.mkdir(parents=True, exist_ok=True)
    audit_path.write_text(json.dumps({
        **summary,
        "verification_method": "The research agent supplies the recorded direct-page checks.",
        "sources": audit_sources,
        "coverage": coverage,
    }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({**summary, "workbook": str(args.output), "audit": str(audit_path)}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as error:
        print(f"Could not build the report. {error}", file=sys.stderr)
        sys.exit(1)
