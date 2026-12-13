#!/usr/bin/env python3
"""
bill-intake: one folder in, Tally vouchers out.

Supplier bills arrive as a file per supplier: a CSV, or the sheet the supplier
emails. Someone used to open each one and type the lines into Tally. This reads
the folder, checks what it has not seen before, writes a Tally XML import file,
and puts anything it cannot read into a review list instead of guessing.

Standard library only. Python 3.8+.

    python3 intake.py --inbox bills/ --out out/

Nothing is written to Tally directly: the tool produces the XML file, and the
person importing it decides to import it.
"""
import argparse
import csv
import datetime as dt
import json
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation

TAX_RATE = Decimal("0.18")
LEDGER_TAX = "Input GST 18%"

REQUIRED = ("supplier", "bill_no", "bill_date", "item", "qty", "rate")


def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return [row for row in csv.DictReader(fh)]


def read_xlsx(path):
    """Minimal xlsx reader: first sheet, first row as headers. No dependencies."""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.iter(
                    "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")))
        sheet_name = sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet"))[0]
        root = ET.fromstring(z.read(sheet_name))
        grid = []
        for row in root.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
            cells = {}
            for c in row:
                ref = c.get("r") or ""
                col = re.match(r"([A-Z]+)", ref)
                if not col:
                    continue
                idx = 0
                for ch in col.group(1):
                    idx = idx * 26 + (ord(ch) - 64)
                value = c.find("m:v", ns)
                text = value.text if value is not None else ""
                if c.get("t") == "s" and text != "":
                    text = shared[int(text)]
                cells[idx - 1] = text
            if cells:
                width = max(cells) + 1
                grid.append([cells.get(i, "") for i in range(width)])
    if not grid:
        return []
    headers = [str(h).strip().lower().replace(" ", "_") for h in grid[0]]
    return [dict(zip(headers, row)) for row in grid[1:]]


def read_any(path):
    if path.lower().endswith((".xlsx", ".xlsm")):
        return read_xlsx(path)
    return read_csv(path)


def money(value):
    try:
        return Decimal(str(value).strip().replace(",", ""))
    except (InvalidOperation, AttributeError):
        return None


def parse_date(value):
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d %b %Y"):
        try:
            return dt.datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            continue
    return None


def normalise(rows, filename):
    """Turn raw rows into bill lines, and split out the ones that cannot be used."""
    good, bad = [], []
    for index, row in enumerate(rows, start=2):
        row = {str(k).strip().lower().replace(" ", "_"): v for k, v in row.items() if k}
        missing = [k for k in REQUIRED if not str(row.get(k, "")).strip()]
        if missing:
            bad.append({"file": filename, "row": index, "reason": "missing " + ", ".join(missing),
                        "raw": json.dumps(row, ensure_ascii=False)})
            continue
        qty = money(row["qty"])
        rate = money(row["rate"])
        date = parse_date(row["bill_date"])
        if qty is None or rate is None:
            bad.append({"file": filename, "row": index, "reason": "qty or rate is not a number",
                        "raw": json.dumps(row, ensure_ascii=False)})
            continue
        if date is None:
            bad.append({"file": filename, "row": index, "reason": "bill_date not understood",
                        "raw": json.dumps(row, ensure_ascii=False)})
            continue
        good.append({
            "supplier": str(row["supplier"]).strip(),
            "bill_no": str(row["bill_no"]).strip(),
            "bill_date": date.isoformat(),
            "item": str(row["item"]).strip(),
            "qty": qty,
            "rate": rate,
            "tax_rate": money(row.get("tax_rate") or TAX_RATE) or TAX_RATE,
        })
    return good, bad


def group_bills(lines):
    bills = {}
    for line in lines:
        key = (line["supplier"], line["bill_no"])
        bill = bills.setdefault(key, {
            "supplier": line["supplier"], "bill_no": line["bill_no"],
            "bill_date": line["bill_date"], "lines": [],
        })
        amount = (line["qty"] * line["rate"]).quantize(Decimal("0.01"))
        tax = (amount * line["tax_rate"]).quantize(Decimal("0.01"))
        bill["lines"].append({"item": line["item"], "qty": line["qty"], "rate": line["rate"],
                              "amount": amount, "tax": tax})
    return list(bills.values())


def tally_xml(bills):
    """A Tally.ERP 9 purchase voucher import file."""
    root = ET.Element("ENVELOPE")
    header = ET.SubElement(root, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"
    body = ET.SubElement(root, "BODY")
    request = ET.SubElement(body, "IMPORTDATA")
    request_header = ET.SubElement(request, "REQUESTDESC")
    ET.SubElement(request_header, "REPORTNAME").text = "Vouchers"
    request_data = ET.SubElement(request, "REQUESTDATA")

    for bill in bills:
        subtotal = sum((l["amount"] for l in bill["lines"]), Decimal("0"))
        tax = sum((l["tax"] for l in bill["lines"]), Decimal("0"))
        total = subtotal + tax

        voucher = ET.SubElement(request_data, "TALLYMESSAGE")
        v = ET.SubElement(voucher, "VOUCHER", {"VCHTYPE": "Purchase", "ACTION": "Create"})
        ET.SubElement(v, "DATE").text = bill["bill_date"].replace("-", "")
        ET.SubElement(v, "NARRATION").text = "Bill " + bill["bill_no"] + " from " + bill["supplier"]
        ET.SubElement(v, "VOUCHERTYPENAME").text = "Purchase"
        ET.SubElement(v, "VOUCHERNUMBER").text = bill["bill_no"]
        ET.SubElement(v, "PARTYLEDGERNAME").text = bill["supplier"]

        party = ET.SubElement(v, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(party, "LEDGERNAME").text = bill["supplier"]
        ET.SubElement(party, "ISDEEMEDPOSITIVE").text = "Yes"
        ET.SubElement(party, "AMOUNT").text = "-" + str(total)

        purchase = ET.SubElement(v, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(purchase, "LEDGERNAME").text = "Purchase"
        ET.SubElement(purchase, "ISDEEMEDPOSITIVE").text = "No"
        ET.SubElement(purchase, "AMOUNT").text = str(subtotal)

        if tax > 0:
            tax_entry = ET.SubElement(v, "ALLLEDGERENTRIES.LIST")
            ET.SubElement(tax_entry, "LEDGERNAME").text = LEDGER_TAX
            ET.SubElement(tax_entry, "ISDEEMEDPOSITIVE").text = "No"
            ET.SubElement(tax_entry, "AMOUNT").text = str(tax)
    return ET.tostring(root, encoding="unicode")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Read a folder of supplier bills and write a Tally import file.")
    parser.add_argument("--inbox", default="bills", help="folder the supplier bills land in")
    parser.add_argument("--out", default="out", help="folder for the Tally XML and the review list")
    args = parser.parse_args(argv)

    os.makedirs(args.out, exist_ok=True)
    processed_dir = os.path.join(args.inbox, "processed")
    os.makedirs(processed_dir, exist_ok=True)
    ledger_path = os.path.join(args.out, "processed.json")
    ledger = json.load(open(ledger_path)) if os.path.exists(ledger_path) else {"bills": []}
    seen = set(ledger["bills"])

    files = [f for f in sorted(os.listdir(args.inbox))
             if f.lower().endswith((".csv", ".xlsx", ".xlsm"))
             and os.path.isfile(os.path.join(args.inbox, f))]
    if not files:
        print("Nothing in the intake folder.")
        return 0

    all_lines, bad_rows, skipped = [], [], []
    for name in files:
        path = os.path.join(args.inbox, name)
        try:
            rows = read_any(path)
        except Exception as exc:
            bad_rows.append({"file": name, "row": "", "reason": "could not open: %s" % exc, "raw": ""})
            continue
        good, bad = normalise(rows, name)
        bad_rows.extend(bad)
        for line in good:
            key = "%s|%s|%s|%s" % (line["supplier"], line["bill_no"], line["item"], line["qty"])
            if key in seen:
                skipped.append(key)
                continue
            seen.add(key)
            all_lines.append(line)

    bills = group_bills(all_lines)
    if bills:
        xml = tally_xml(bills)
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        xml_path = os.path.join(args.out, "tally-purchase-%s.xml" % stamp)
        with open(xml_path, "w", encoding="utf-8") as fh:
            fh.write(xml)
        print("Wrote %s (%d bill(s), %d line(s))." % (xml_path, len(bills), len(all_lines)))

    if bad_rows:
        review_path = os.path.join(args.out, "needs-review.csv")
        new_file = not os.path.exists(review_path)
        with open(review_path, "a", newline="", encoding="utf-8") as fh:
            writer = csv.DictWriter(fh, fieldnames=["file", "row", "reason", "raw"])
            if new_file:
                writer.writeheader()
            writer.writerows(bad_rows)
        print("%d row(s) need a person: %s" % (len(bad_rows), review_path))

    ledger["bills"] = sorted(seen)
    with open(ledger_path, "w", encoding="utf-8") as fh:
        json.dump(ledger, fh, indent=1)

    for name in files:
        shutil.move(os.path.join(args.inbox, name), os.path.join(processed_dir, name))

    if skipped:
        print("%d line(s) already imported before, skipped." % len(skipped))
    return 0


if __name__ == "__main__":
    sys.exit(main())
