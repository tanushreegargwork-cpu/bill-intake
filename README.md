# Bill intake

A folder of supplier bills goes in, a Tally import file comes out.

Supplier bills arrive one file per supplier, in whatever shape the supplier sends. Someone used to open each file and type the lines into Tally: bill number, date, item, quantity, rate, tax. Slow, and the errors were the quiet kind, a transposed digit that only shows up at reconciliation.

This watches one intake folder, reads what lands in it, and writes a Tally.ERP 9 purchase voucher import file. Rows it cannot read go to a review list instead of being guessed at.

## What it replaced

- Before: typing every supplier bill into Tally by hand, one line at a time.
- After: drop the file in the folder, run it, import the XML in Tally. Nothing is retyped, and nothing is silently dropped: every line either reaches the import file or appears in `needs-review.csv` with the reason.
- Running it twice does not double-post: each line is keyed on supplier, bill number, item and quantity, and anything already imported is skipped.

## The rules it works to

1. **Nothing is guessed.** A row missing a field, a quantity that is not a number, or a date in a shape it does not recognise goes to the review list with the raw row attached. A blank line in the import file is worse than a line in a review list.
2. **Tax is per line, not per bill.** The rate comes from the row, defaulting to 18%. A bill that mixes rates keeps them.
3. **One bill, one voucher.** Lines are grouped back into a voucher per supplier and bill number, with the party debit and the tax credit written separately.
4. **The person imports it.** The tool writes a file; it never posts to Tally itself.

## Run it

```
python3 intake.py --inbox bills/ --out out/
```

- `bills/` is the intake folder. Files it reads are moved to `bills/processed/`.
- `out/tally-purchase-<timestamp>.xml` is the import file: in Tally, Gateway of Tally, Import Data, Vouchers.
- `out/needs-review.csv` collects the rows that need a person, appended across runs.
- `out/processed.json` is the ledger that stops a bill being posted twice.

Standard library only, Python 3.8 or newer. Reads `.csv` and `.xlsx` (the xlsx reader is hand-rolled on `zipfile` and `xml.etree`, so there is nothing to install).

Try it with `sample/supplier-bill.csv`, which includes a bill with two tax rates and a blank line to show the review path.

## Honest notes

- The ledger key is supplier, bill number, item and quantity. A supplier who reissues a bill with a corrected quantity will come through as a new line rather than an update, so a reissued bill is worth a look before import.
- The Tally file uses ledger names as they appear in the bill (`Purchase`, `Input GST 18%`). If the company's Tally has different ledger names, those constants at the top of the file are the only change needed.
- This is a clean rebuild of a tool that ran on a real distribution business's bills, with invented sample data. The production version ran inside the same intake-folder idea with n8n doing the scheduling.

## Credit

Built with AI assistants at the owner's direction. The workflow, the fields that matter and the refusal to guess came from the person who used to do the typing.
