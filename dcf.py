"""Create and validate portable Excel valuation workbooks using the Python standard library."""

import argparse
import json
import math
import os
import re
import sys
import tempfile
from datetime import date
from pathlib import Path
from urllib.parse import urlsplit
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parent
FIELDS = json.loads((ROOT / "templates/fields.json").read_text(encoding="utf-8"))
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
ET.register_namespace("x", NS)
ET.register_namespace("r", DOC_REL)


def tag(name):
    return f"{{{NS}}}{name}"


def serial(value):
    return (date.fromisoformat(value) - date(1899, 12, 30)).days


def blank_profile(ticker):
    inputs = {}
    for field in FIELDS:
        count = {"history": 3, "forecast": 5}.get(field["group"])
        inputs[field["key"]] = {"value": [None] * count if count else None, "note": "", "sources": []}
    return {
        "company": "",
        "ticker": ticker,
        "currency": "USD",
        "as_of": "",
        "history_start": "",
        "period_ends": [""] * 8,
        "streams": ["Stream 1", "Stream 2", "Stream 3", "Stream 4"],
        "inputs": inputs,
        "sources": {},
        "filing_detail": [],
    }


def is_number(value):
    return type(value) in (int, float) and math.isfinite(value)


def validate(profile):
    """Reject incomplete inputs, historical accounting gaps and future-dated evidence."""
    issues = []
    for key in ["company", "ticker", "currency"]:
        if not isinstance(profile.get(key), str) or not profile[key].strip():
            issues.append(f"Enter {key}.")
    streams = profile.get("streams")
    if (
        not isinstance(streams, list)
        or len(streams) != 4
        or not all(isinstance(x, str) and x for x in streams)
    ):
        issues.append("Supply four stream labels. Set any unused stream's sales and growth to zero.")
    try:
        as_of = date.fromisoformat(profile["as_of"])
        start = date.fromisoformat(profile["history_start"])
        ends = [date.fromisoformat(x) for x in profile["period_ends"]]
        if (
            len(ends) != 8
            or start >= ends[0]
            or any(a >= b for a, b in zip(ends, ends[1:]))
            or not ends[2] <= as_of < ends[3]
        ):
            issues.append(
                "Use eight increasing year-ends and a valuation date within the first forecast year."
            )
    except (KeyError, ValueError, TypeError):
        as_of = None
        issues.append("Enter ISO dates (YYYY-MM-DD) for as_of and all eight period_ends.")
    sources = profile.get("sources", {})
    if not isinstance(sources, dict):
        return issues + ["sources must be an object."]
    for key, src in sources.items():
        try:
            parsed = urlsplit(src["url"])
            if not src["title"] or parsed.scheme not in ("https", "http") or not parsed.netloc:
                issues.append(f"{key}: supply a title and a direct HTTP(S) source URL.")
            if as_of and date.fromisoformat(src["published"]) > as_of:
                issues.append(f"{key}: the source postdates the valuation.")
            date.fromisoformat(src["published"])
        except (KeyError, ValueError, TypeError):
            issues.append(f"{key}: invalid source record or publication date.")
    data = profile.get("inputs", {})
    if not isinstance(data, dict):
        return issues + ["inputs must be an object."]
    expected = {field["key"] for field in FIELDS}
    for name in sorted(set(data) - expected):
        issues.append(f"Unrecognized input {name}.")
    for field in FIELDS:
        key = field["key"]
        record = data.get(key, {})
        if not isinstance(record, dict):
            issues.append(f"{key}: expected an input record.")
            continue
        count = {"history": 3, "forecast": 5}.get(field["group"], 1)
        value = record.get("value")
        values = [value] if field["group"] == "market" else value
        if not isinstance(values, list) or len(values) != count or not all(is_number(x) for x in values):
            issues.append(f"{key}: enter {count} finite numeric value(s).")
        refs = record.get("sources")
        if not isinstance(refs, list) or not 1 <= len(refs) <= 2 or any(x not in sources for x in refs):
            issues.append(f"{key}: cite one or two registered source IDs.")
        if not isinstance(record.get("note"), str) or not record["note"].strip():
            issues.append(f"{key}: add the filing section or estimate rationale.")
    for row in profile.get("filing_detail", []):
        if (
            not isinstance(row, dict)
            or not isinstance(row.get("line"), str)
            or not row.get("section")
            or row.get("source") not in sources
            or not isinstance(row.get("values"), list)
            or len(row["values"]) != 3
            or any(x is not None and not is_number(x) for x in row["values"])
        ):
            issues.append(
                "Invalid filing_detail row. Use three amounts (null where unavailable) and a registered source ID."
            )
    if issues:
        return issues
    x = {k: v["value"] for k, v in data.items()}

    def difference(label, actual, expected):
        if not math.isclose(actual, expected, abs_tol=0.011, rel_tol=1e-9):
            issues.append(f"{label}: difference {actual-expected:,.4f} million.")

    for i in range(3):
        year = ends[i].year

        def total(keys):
            return sum(x[key][i] for key in keys.split())

        difference(
            f"{year} revenue streams", total("revenue_1 revenue_2 revenue_3 revenue_4"), x["revenue"][i]
        )
        difference(
            f"{year} EBIT", x["revenue"][i] - total("cogs research sga amort special"), x["ebit"][i]
        )
        difference(
            f"{year} earnings",
            total("ebit other_income below_tax") - total("interest tax"),
            x["net_income"][i],
        )
        difference(
            f"{year} assets",
            total("cash st_invest ar inventory other_ca ppe goodwill intangibles other_assets"),
            x["assets"][i],
        )
        difference(f"{year} equity", total("common_cap treasury retained oci"), x["equity"][i])
        difference(f"{year} balance sheet", total("ap accruals debt other_liab equity"), x["assets"][i])
        difference(f"{year} CFO", total("net_income da cf_amort sbc wc_cf other_cfo"), x["cfo"][i])
        difference(f"{year} CFI", x["other_cfi"][i] - x["capex"][i], x["cfi"][i])
        difference(f"{year} CFF", total("debt_cf buybacks dividends other_cff"), x["cff"][i])
        difference(f"{year} cash flow", total("startcash cfo cfi cff fx"), x["endcash"][i])
        difference(f"{year} restricted cash", total("cash rcash"), x["endcash"][i])
        if i:
            difference(f"{year} opening cash", x["startcash"][i], x["endcash"][i - 1])
    if x["shares"] <= 0 or x["close"] <= 0 or x["roic"] <= 0 or x["debt_fv"] < 0:
        issues.append(
            "Shares, closing price and terminal ROIC must be positive. Market debt must be nonnegative."
        )
    if not 0 <= x["warrant_probability"] <= 1 or min(x["warrant_max"], x["incremental"]) < 0:
        issues.append(
            "Warrant vesting must be between 0 and 1 and incremental shares must be nonnegative."
        )
    if min(x["revenue"]) <= 0 or min(x["cogs"]) <= 0:
        issues.append("Operating turnover ratios require positive historical revenue and cost of sales.")
    for key in (
        "repay",
        "debt_raise",
        "receivable_days",
        "inventory_days",
        "payable_days",
        "acq_amort",
        "capex_rate",
    ):
        if min(x[key]) < 0:
            issues.append(f"{key}: enter nonnegative amounts.")
    for key in ("tax_rate", "payout", "dep_rate"):
        if min(x[key]) < 0 or max(x[key]) > 1:
            issues.append(f"{key}: use rates between 0 and 1.")
    if max(x["gross_margin"]) > 1:
        issues.append("Gross margin cannot exceed 100%.")
    if any(v <= -1 for i in range(1, 5) for k in ("volume_", "price_") for v in x[k + str(i)]):
        issues.append("Projected stream growth must be greater than -100%.")
    if x["growth_step"] <= 0 or x["wacc_step"] <= 0:
        issues.append("Sensitivity increments must be positive.")
    if x["shares"] > 0 and x["close"] > 0 and x["debt_fv"] >= 0:
        equity = x["shares"] * x["close"]
        debt = x["debt_fv"]
        tax = x["tax_rate"][0]
        ke = x["rf"] + x["beta"] * (1 + (1 - tax) * debt / equity) * x["erp"]
        wacc = (equity * ke + debt * (x["rf"] + x["spread"]) * (1 - tax)) / (equity + debt)
        max_g = x["g"] + 2 * x["growth_step"]
        if max_g >= wacc - 2 * x["wacc_step"] or max_g >= x["roic"]:
            issues.append("Every sensitivity corner must have growth below WACC and terminal ROIC.")
    closing = x["debt"][-1]
    for repay, draw in zip(x["repay"], x["debt_raise"]):
        closing += draw - repay
        if closing < -0.01:
            issues.append("Debt repayments exceed available funded debt.")
            break
    return issues


def xml_bytes(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def put(sheet, addr, value, style=None):
    """Write an Excel cell as a literal, preserving its formatting and sorted position."""
    letters, row_id = re.fullmatch(r"([A-Z]+)(\d+)", addr).groups()
    data = sheet.find(tag("sheetData"))
    row = data.find(f"{tag('row')}[@r='{row_id}']")
    if row is None:
        row = ET.Element(tag("row"), r=row_id)
        data.insert(
            next((i for i, y in enumerate(data) if int(y.get("r")) > int(row_id)), len(data)), row
        )
    cell = row.find(f"{tag('c')}[@r='{addr}']")
    if cell is None:
        cell = ET.Element(tag("c"), r=addr)

        def order(ref):
            col = ref.rstrip("0123456789")
            return len(col), col

        row.insert(
            next((i for i, y in enumerate(row) if order(y.get("r")) > order(letters)), len(row)), cell
        )
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    if style is not None:
        cell.set("s", style)
    if value is None:
        return
    if is_number(value):
        cell.set("t", "n")
        ET.SubElement(cell, tag("v")).text = str(value)
    else:
        cell.set("t", "inlineStr")
        ET.SubElement(ET.SubElement(cell, tag("is")), tag("t")).text = str(value)


def add_links(sheet, links):
    old = sheet.find(tag("hyperlinks"))
    if old is not None:
        sheet.remove(old)
    container = ET.Element(tag("hyperlinks"))
    rels = ET.Element(f"{{{PKG_REL}}}Relationships")
    for i, (addr, url) in enumerate(links, 1):
        rid = f"link{i}"
        ET.SubElement(container, tag("hyperlink"), {"ref": addr, f"{{{DOC_REL}}}id": rid})
        ET.SubElement(
            rels,
            f"{{{PKG_REL}}}Relationship",
            Id=rid,
            Type=DOC_REL + "/hyperlink",
            Target=url,
            TargetMode="External",
        )
    after = {
        tag(x)
        for x in "printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks drawing extLst".split()
    }
    if links:
        sheet.insert(next((i for i, y in enumerate(sheet) if y.tag in after), len(sheet)), container)
    return rels


def populate(profile, output, template=None, keep_caches=False):
    template = template or ROOT / "templates/Operating Company DCF.xlsx"
    fields = profile["inputs"]
    sources = profile["sources"]
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
        target = Path(tmp) / "book.xlsx"
        with ZipFile(template) as src, ZipFile(target, "w", ZIP_DEFLATED) as dest:
            for name in src.namelist():
                if re.fullmatch(r"xl/worksheets/_rels/sheet[678]\.xml\.rels", name):
                    continue
                raw = src.read(name)
                if name == "xl/workbook.xml":
                    tree = ET.fromstring(raw)
                    calc = tree.find(tag("calcPr"))
                    if calc is None:
                        calc = ET.SubElement(tree, tag("calcPr"))
                    calc.attrib.update(calcMode="auto", fullCalcOnLoad="1")
                    raw = xml_bytes(tree)
                match = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", name)
                if match:
                    idx = int(match[1])
                    tree = ET.fromstring(raw)
                    links = []
                    if not keep_caches:
                        for cell in tree.iter(tag("c")):
                            if cell.find(tag("f")) is not None:
                                val = cell.find(tag("v"))
                                if val is not None:
                                    cell.remove(val)
                                cell.attrib.pop("t", None)
                        if idx in (1, 2):
                            body, rows = (
                                ("DEFGH", range(47, 52)) if idx == 1 else ("DEFGHIJKL", range(9, 14))
                            )
                            for c in body:
                                for r in rows:
                                    if c == body[0] and r == rows[0]:
                                        continue
                                    put(tree, c + str(r), None)
                    if idx == 6:
                        for addr, value in [
                            ("B2", profile["company"]),
                            ("C2", profile["ticker"]),
                            ("C3", profile["currency"]),
                            ("E2", serial(profile["as_of"]) if profile["as_of"] else None),
                            ("F3", "Historical start date"),
                            (
                                "G3",
                                serial(profile["history_start"]) if profile["history_start"] else None,
                            ),
                        ]:
                            put(tree, addr, value)
                        for c, dt in zip("CDEFGHIJ", profile["period_ends"]):
                            put(tree, c + "6", serial(dt) if dt else None)
                        for f in FIELDS:
                            row = str(f["row"])
                            record = fields[f["key"]]
                            values = record["value"]
                            put(tree, "K" + row, f["unit"].replace("USD M", profile["currency"] + " M"))
                            axis = {"history": "CDE", "forecast": "FGHIJ", "market": "E"}[f["group"]]
                            for c, value in zip(axis, values if isinstance(values, list) else [values]):
                                put(tree, c + row, value)
                            put(tree, "L" + row, record["note"])
                            for i, c in enumerate("MN"):
                                ids = record["sources"]
                                key = ids[i] if i < len(ids) else None
                                put(tree, c + row, key)
                                if key:
                                    links.append((c + row, sources[key]["url"]))
                        for i, stream in enumerate(profile["streams"]):
                            put(tree, "B" + str(8 + i), stream)
                            put(tree, "B" + str(70 + i * 2), stream + " volume / sales growth")
                            put(tree, "B" + str(71 + i * 2), stream + " price / mix growth")
                    if idx in (7, 8):
                        rows = tree.find(tag("sheetData"))
                        for row in list(rows):
                            if int(row.get("r")) >= 7:
                                rows.remove(row)
                        if idx == 7:
                            for r, item in enumerate(profile.get("filing_detail", []), 7):
                                for c, value in zip(
                                    "B C D E F G".split(),
                                    [item["line"], *item["values"], item["section"], item["source"]],
                                ):
                                    put(tree, c + str(r), value)
                                links.append(("G" + str(r), sources[item["source"]]["url"]))
                        else:
                            for r, (key, src_record) in enumerate(sources.items(), 7):
                                for c, value in zip(
                                    "BCDE",
                                    [
                                        key,
                                        src_record["title"],
                                        src_record["published"],
                                        src_record["url"],
                                    ],
                                ):
                                    put(tree, c + str(r), value)
                                links.append(("E" + str(r), src_record["url"]))
                    if idx in (6, 7, 8):
                        rels = add_links(tree, links)
                        if links:
                            dest.writestr(f"xl/worksheets/_rels/sheet{idx}.xml.rels", xml_bytes(rels))
                    raw = xml_bytes(tree)
                dest.writestr(name, raw)
        os.replace(target, output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    init = commands.add_parser("init", help="create an empty issuer input file")
    init.add_argument("ticker")
    init.add_argument("output", type=Path)
    for cmd in ("check", "build"):
        sub = commands.add_parser(cmd)
        sub.add_argument("profile", type=Path)
        if cmd == "build":
            sub.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        if args.command == "init":
            args.output.parent.mkdir(parents=True, exist_ok=True)
            with args.output.open("x", encoding="utf-8") as handle:
                json.dump(blank_profile(args.ticker), handle, indent=2)
                handle.write("\n")
        else:
            profile = json.loads(args.profile.read_text(encoding="utf-8"))
            if not isinstance(profile, dict):
                raise ValueError("Profile must be a JSON object.")
            errors = validate(profile)
            if errors:
                raise ValueError("\n".join(errors))
            if args.command == "check":
                print("Input, source-date and historical reconciliation checks passed.")
            else:
                if args.output.exists():
                    raise FileExistsError(f"{args.output} exists. Choose a new output filename.")
                populate(profile, args.output)
                print(f"Created {args.output}. Open in Excel to calculate and save.")
    except (OSError, KeyError, TypeError, ValueError) as err:
        parser.exit(1, f"{err}\n")


if __name__ == "__main__":
    main()
