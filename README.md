# PO to picture picking sheet

A purchase order goes in. A printable picking sheet comes out, with the product photo on every row, so the warehouse stops retyping order lines into barcode entry.

![The Print sheet, rendered from the sample order in this repo](picking-sheet.png)

```
python3 po_picture_sheet.py samples/PO-SAMPLE-1001.xlsx --master samples/item-master-sample.csv --out out/sample.xlsx
```

That command runs offline on the sample in this repo: made-up order, made-up articles, placeholder pictures.

## Why this exists

A purchase order arrives as a spreadsheet. Every row is a vendor article number, a size and a quantity, and nothing on it looks like the product. On the floor someone has to work out what each code is, then find it, then type the code and quantity into the barcode system again. At 500 to 1,000 SKUs a day that is two people reading codes off a sheet and hoping they read the right one.

The photo is the fix. If the row shows the item, the picker recognises it instead of decoding it, and the order is checked against a picture rather than a number.

## What it does

- **A Picture column in the original sheet**, right after `Vendor Article Number`. Every other column, value and width stays as it was; the picture is the only thing added.

![The purchase order sheet, with the Picture column added](purchase-order.png)
- **One row per article.** The article number carries the colour but not the size, so the same article can arrive as three rows. Those are collapsed into one row, with the sizes, SKU codes and quantities kept in their own cells.
- **A second sheet called `Print`**, holding only what a picker reads (SKU Code, Vendor Article Number, Vendor Article Name, Size, Colour, MRP, Quantity) plus a large picture. It is set up to print A4 landscape, one page wide, header repeated, and page breaks between articles so no picture is cut in half.
- **It never guesses.** An article that is not in the item master is named at the end of the run and left blank in the sheet. Nothing is substituted, and a near match is never used in place of an exact one.

## Install

Python 3, plus two packages:

```
pip install openpyxl pillow
```

## Run it on your own order

1. Export your item master as CSV. It needs a `Sku Code` column and an `Image` column; `Image` holds a picture URL, or a file path for pictures kept on disk. Drop it in `master/` (any name ending in `.csv` works) or point at it with `--master`.
2. Run it on the purchase order:

```
python3 po_picture_sheet.py "PO-1001.xlsx"
```

On Windows you can drag the `.xlsx` onto `Make picture sheet.bat` instead.

The result is written next to the order as `With-pictures-<name>-<date>.xlsx`. The original file is never modified.

## Slow on purpose, and safe to stop

- About 3 seconds between picture downloads by default (`--delay`), because picture servers block bursts.
- If the server says "too many requests", it waits, backs off, and carries on. It gives up on one picture after eight tries.
- Stop it whenever you like. Pictures already fetched are kept in `image_cache/`, and a rerun continues from there instead of downloading them again. Dead links are remembered in `image_cache/dead-links`.
- Delete `image_cache/` to start fresh.

## The sample

`samples/` holds a made-up order (`PO-SAMPLE-1001.xlsx`), a matching item master (`item-master-sample.csv`) and five placeholder pictures. The order has nine rows and six articles: two articles arrive at more than one size, and one article is deliberately missing from the item master so you can see how the run reports it.

Output of that run:

```
Done: 9 rows, 6 articles, 5 pictures in the sheet (5 new, 0 already saved),
1 articles with no link in the item master, 0 could not be downloaded.
```

## Settings

At the top of `po_picture_sheet.py`:

```python
PICTURE_WIDTH_PX = 300          # picture size in the sheet
PICTURE_HEIGHT_PX = 400
PRINT_PICTURE_WIDTH_PX = 180    # picture size on the Print sheet
PRINT_PICTURE_HEIGHT_PX = 240
DELAY_BETWEEN_DOWNLOADS = 3.0   # seconds between downloads
PRINT_PAPER = "A4"              # or "A3" for a bigger picture on paper
```

A purchase order is a wide sheet, so fitting it to one page width scales it down. On A4 the photo lands around 0.8 inch tall; A3 gives about 1.3 inches. The `Print` sheet is the one to hand to the floor.

## When it stops with a message

| Message | What it means |
| --- | --- |
| `I cannot find a "Vendor Article Number" column` | Wrong file, or the header moved. It prints the first rows it can see so you can check. |
| `I cannot find the item-master export` | Put the CSV in `master/`, or pass `--master "path/to/export.csv"`. |
| `The item-master export has no "Sku Code" and "Image" column` | That CSV is the wrong export. |
| `This computer is missing a piece the tool needs` | `pip install openpyxl pillow`. |

## Licence

MIT. See `LICENSE`.

## Built with AI

Built with AI assistants at the owner's direction. The owner set the problem, the rules and the output format, and checked every result against real orders. Code and tests were written with AI help, so mistakes are possible. Everything in `samples/` is invented; no customer, supplier or product data is in this repo.
