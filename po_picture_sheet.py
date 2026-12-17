#!/usr/bin/env python3
"""
PO picture sheet.

Takes a marketplace purchase order (xlsx) and the item-master export (csv), and
gives back the same purchase order with a Picture column added right after
Vendor Article Number, so the picker reads the article number and sees the item.

One row per article: if the purchase order lists the same article at several
sizes, those rows are collapsed into one, with the sizes, the SKU codes and the
quantities kept in their own cells.

    python po_picture_sheet.py "PO-1001.xlsx"

Everything you would normally want to change is in the SETTINGS block below.
"""

from __future__ import annotations

import argparse
import csv
import gzip
import hashlib
import io
import os
import random
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime

# ---------------------------------------------------------------------------
# SETTINGS - change these, nothing else in the file needs touching
# ---------------------------------------------------------------------------

# Column in the purchase order that names the item, and the column in the
# item-master export it matches. Matching is exact, never fuzzy.
ARTICLE_COLUMN = "Vendor Article Number"
MASTER_SKU_COLUMN = "Sku Code"

# Column in the item-master export that holds the picture link.
MASTER_IMAGE_COLUMN = "Image"

# Columns that get a tidy joined value when one article arrives at several
# sizes: the sizes and the SKU codes are listed, and the quantity is paired
# with its size.
SKU_COLUMN = "SKU Code"
SIZE_COLUMN = "Size"
QUANTITY_COLUMN = "Quantity"

# Header and width of the new column, and where it goes (right after the
# article number).
PICTURE_HEADER = "Picture"
PICTURE_COLUMN_WIDTH = 43

# Displayed picture size, in pixels. 300x400 is the size she has seen and liked.
PICTURE_WIDTH_PX = 300
PICTURE_HEIGHT_PX = 400

# Paper for printing. Use "A3" for a bigger picture, since a purchase order is
# a wide sheet and everything on it is scaled down to fit the width.
PRINT_PAPER = "A4"

# The second sheet, called "Print", is the one to hand to the warehouse: only
# the columns a picker reads, with a picture big enough to look at. The full
# purchase order stays on the first sheet, untouched.
PRINT_SHEET_NAME = "Print"
PRINT_COLUMNS = [
    ("SKU Code", 19),
    ("Vendor Article Number", 23),
    ("Vendor Article Name", 34),
    ("Size", 14),
    ("Colour", 9),
    ("Mrp", 7),
    ("Quantity", 12),
]
PRINT_PICTURE_WIDTH_PX = 180
PRINT_PICTURE_HEIGHT_PX = 240

# An empty column between the last value and the picture, so the numbers are not
# flush against the image.
PRINT_SPACER_WIDTH = 2

# Seconds to wait between downloads. The picture server allows roughly 25
# pictures a minute and then blocks, so this is deliberately slow. If it still
# blocks, the tool doubles this by itself and carries on.
DELAY_BETWEEN_DOWNLOADS = 3.0

# How many times to try one picture, and how long to wait after the server
# says "too many requests" before trying again (it doubles each time).
MAX_TRIES = 8
FIRST_WAIT_SECONDS = 10
LONGEST_WAIT_SECONDS = 300
DOWNLOAD_TIMEOUT_SECONDS = 60

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/121.0 Safari/537.36"
    ),
    "Accept": "image/avif,image/webp,image/jpeg,image/png,*/*;q=0.8",
}

# A reply from these codes means "this link will never work"; do not retry it
# on the next run either.
PERMANENT_HTTP = {400, 401, 402, 403, 404, 405, 406, 410, 451}


class PermanentError(Exception):
    """The link is wrong. Retrying will not help."""


class TransientError(Exception):
    """The server was busy or the connection dropped. Worth trying again."""


def say(message=""):
    print(message, flush=True)


def key_for(url):
    return hashlib.sha1(url.strip().encode("utf-8")).hexdigest()


class Cache:
    """Pictures already downloaded, plus the links known to be dead."""

    def __init__(self, root):
        self.ok_dir = os.path.join(root, "pictures")
        self.fail_dir = os.path.join(root, "dead-links")
        os.makedirs(self.ok_dir, exist_ok=True)
        os.makedirs(self.fail_dir, exist_ok=True)

    def picture_path(self, url):
        return os.path.join(self.ok_dir, key_for(url) + ".jpg")

    def has_picture(self, url):
        path = self.picture_path(url)
        return os.path.isfile(path) and os.path.getsize(path) > 0

    def dead_reason(self, url):
        path = os.path.join(self.fail_dir, key_for(url) + ".txt")
        if os.path.isfile(path):
            with open(path, encoding="utf-8", errors="replace") as handle:
                return handle.read().strip() or "failed on an earlier run"
        return None

    def mark_dead(self, url, reason):
        path = os.path.join(self.fail_dir, key_for(url) + ".txt")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(reason[:400])

    def save_picture(self, url, image):
        path = self.picture_path(url)
        temp = path + ".part"
        image.save(temp, "JPEG", quality=90, optimize=True)
        os.replace(temp, path)
        return path


class Downloader:
    """Fetches one picture at a time, slowly, and backs off when told to."""

    def __init__(self, delay, quiet=False):
        self.delay = delay
        self.quiet = quiet
        self.next_allowed = 0.0

    def _wait_turn(self):
        now = time.monotonic()
        if now < self.next_allowed:
            time.sleep(self.next_allowed - now)

    def _after_request(self, wait=0.0):
        self.next_allowed = time.monotonic() + max(self.delay, wait)

    def get(self, url):
        last_problem = "no attempt made"
        for attempt in range(1, MAX_TRIES + 1):
            self._wait_turn()
            try:
                request = urllib.request.Request(url, headers=HEADERS)
                with urllib.request.urlopen(request, timeout=DOWNLOAD_TIMEOUT_SECONDS) as reply:
                    data = reply.read()
                self._after_request()
                if not data:
                    raise TransientError("empty reply")
                return data
            except urllib.error.HTTPError as error:
                code = error.code
                if code in PERMANENT_HTTP:
                    self._after_request()
                    raise PermanentError("HTTP %d" % code)
                last_problem = "HTTP %d" % code
                wait = min(FIRST_WAIT_SECONDS * (2 ** (attempt - 1)), LONGEST_WAIT_SECONDS)
                wait += random.uniform(0, wait * 0.25)
                if code == 429:
                    retry_after = error.headers.get("Retry-After") if error.headers else None
                    if retry_after and retry_after.strip().isdigit():
                        wait = max(wait, min(float(retry_after.strip()), LONGEST_WAIT_SECONDS))
                    # The server has told us the pace is too quick; go slower
                    # from here on rather than walking back into the same wall.
                    self.delay = min(self.delay * 2, 30.0)
                    if not self.quiet:
                        say("      the picture server asked me to slow down; waiting %d seconds,"
                            " then %s seconds between pictures" % (round(wait), round(self.delay, 1)))
                elif not self.quiet:
                    say("      server replied %d; waiting %d seconds" % (code, round(wait)))
                if attempt >= MAX_TRIES:
                    raise TransientError("%s after %d tries" % (last_problem, attempt))
                self._after_request(wait)
            except (urllib.error.URLError, TimeoutError, OSError) as error:
                last_problem = str(getattr(error, "reason", error)) or error.__class__.__name__
                wait = min(FIRST_WAIT_SECONDS * (2 ** (attempt - 1)), LONGEST_WAIT_SECONDS)
                wait += random.uniform(0, wait * 0.25)
                if not self.quiet:
                    say("      connection problem (%s); waiting %d seconds"
                        % (last_problem, round(wait)))
                if attempt >= MAX_TRIES:
                    raise TransientError("%s after %d tries" % (last_problem, attempt))
                self._after_request(wait)
        raise TransientError(last_problem)


def normalise(name):
    return "".join(character for character in (name or "").lower() if character.isalnum())


def tidy_url(value):
    url = (value or "").strip()
    if not url:
        return ""
    if url.lower().startswith("www."):
        url = "http://" + url
    if "dropbox.com" in url and "dl=0" in url:
        url = url.replace("dl=0", "raw=1")
    return url


def is_web_link(link):
    return link.lower().startswith(("http://", "https://", "//"))


def local_picture_path(link, master_dir):
    """A picture given as a path instead of a URL, relative to the master file."""
    if os.path.isabs(link):
        return link if os.path.isfile(link) else None
    for base in (master_dir, SCRIPT_DIR):
        if not base:
            continue
        candidate = os.path.normpath(os.path.join(base, link))
        if os.path.isfile(candidate):
            return candidate
    return None


def read_picture(link, downloader, master_dir):
    """Bytes for one picture: fetched from a URL, or read from a local file."""
    if is_web_link(link):
        return downloader.get(link)
    path = local_picture_path(link, master_dir)
    if not path:
        raise PermanentError("no picture file at %s" % link)
    try:
        with open(path, "rb") as handle:
            data = handle.read()
    except OSError as error:
        raise PermanentError(str(error))
    if not data:
        raise PermanentError("empty file")
    return data


def prepare_image(data):
    from PIL import Image, UnidentifiedImageError

    try:
        image = Image.open(io.BytesIO(data))
        image.load()
    except UnidentifiedImageError:
        raise PermanentError("the link returned something that is not a picture")

    if image.mode in ("RGBA", "LA") or (image.mode == "P" and "transparency" in image.info):
        image = image.convert("RGBA")
        background = Image.new("RGB", image.size, (255, 255, 255))
        background.paste(image, mask=image.split()[-1])
        image = background
    elif image.mode != "RGB":
        image = image.convert("RGB")

    image.thumbnail((PICTURE_WIDTH_PX, PICTURE_HEIGHT_PX), Image.LANCZOS)
    return image


def open_text(path):
    if path.lower().endswith(".gz"):
        raw = gzip.open(path, "rb")
    else:
        raw = open(path, "rb")
    return io.TextIOWrapper(raw, encoding="utf-8-sig", errors="replace", newline="")


def find_master_file(hint):
    """Where the item-master export lives."""
    if hint:
        path = os.path.abspath(hint)
        if os.path.isdir(path):
            candidates = [os.path.join(path, name) for name in os.listdir(path)
                          if name.lower().endswith((".csv", ".csv.gz"))]
            if not candidates:
                return None
            return max(candidates, key=os.path.getmtime)
        return path
    master_dir = os.path.join(SCRIPT_DIR, "master")
    if os.path.isdir(master_dir):
        candidates = [os.path.join(master_dir, name) for name in os.listdir(master_dir)
                      if name.lower().endswith((".csv", ".csv.gz"))]
        if candidates:
            return max(candidates, key=os.path.getmtime)
    return None


def load_master(path):
    """Sku Code -> picture link, from the item-master export."""
    with open_text(path) as handle:
        reader = csv.DictReader(handle)
        fieldnames = reader.fieldnames or []
        keys = {normalise(name): name for name in fieldnames if name}
        sku_header = keys.get(normalise(MASTER_SKU_COLUMN))
        image_header = keys.get(normalise(MASTER_IMAGE_COLUMN))
        if not sku_header or not image_header:
            say("")
            say('STOPPED. The item-master export (%s) has no "%s" and "%s" column.'
                % (os.path.basename(path), MASTER_SKU_COLUMN, MASTER_IMAGE_COLUMN))
            say("The columns in that file are:")
            say("    " + ", ".join(name for name in fieldnames if name))
            say("")
            say("That file has to be the item-master export, the one with Item Name,")
            say("Sku Code, Size, Color, MRP and Image.")
            return None

        table = {}
        for row in reader:
            sku = normalise(row.get(sku_header))
            if not sku or sku in table:
                continue
            link = tidy_url(row.get(image_header))
            if link:
                table[sku] = link
    return table


def find_header_row(sheet, wanted, limit=20):
    key = normalise(wanted)
    for row in range(1, min(sheet.max_row, limit) + 1):
        for column in range(1, sheet.max_column + 1):
            if normalise(sheet.cell(row=row, column=column).value) == key:
                return row, column
    return None, None


def joined_value(values, column_name, sizes):
    """One cell for a column whose values differ between sizes of an article."""
    distinct = []
    for value in values:
        text = "" if value is None else str(value).strip()
        if text and text not in distinct:
            distinct.append(text)
    if len(distinct) <= 1:
        return values[0]

    if column_name == QUANTITY_COLUMN and any(sizes):
        pairs = []
        for size, value in zip(sizes, values):
            label = "" if size is None else str(size).strip()
            amount = "" if value is None else str(value).strip()
            pairs.append("%s: %s" % (label, amount) if label else amount)
        return " | ".join(pairs)

    if column_name in (SIZE_COLUMN, SKU_COLUMN):
        return ", ".join(distinct)
    return " | ".join(distinct)


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    parser = argparse.ArgumentParser(
        description="Add a Picture column to a purchase order, filled from the "
                    "item-master export."
    )
    parser.add_argument("po_path", help="the purchase order xlsx")
    parser.add_argument("--master", help="the item-master CSV (or .csv.gz)")
    parser.add_argument("--out", help="where to write the new xlsx")
    parser.add_argument("--cache-dir", help="folder for downloaded pictures")
    parser.add_argument("--delay", type=float, default=DELAY_BETWEEN_DOWNLOADS,
                        help="seconds between downloads (default %(default)s)")
    parser.add_argument("--quiet", action="store_true", help="only print the summary")
    args = parser.parse_args(argv)

    try:
        from PIL import Image  # noqa: F401
        import openpyxl  # noqa: F401
    except ImportError as missing:
        say("This computer is missing a piece the tool needs: %s" % missing.name)
        say("")
        say("Fix it once by running this line in Command Prompt:")
        say("    py -m pip install openpyxl pillow")
        return 3

    po_path = os.path.abspath(args.po_path)
    if not os.path.isfile(po_path):
        say("I cannot find this file: %s" % po_path)
        return 2

    master_path = find_master_file(args.master)
    if not master_path or not os.path.isfile(master_path):
        say("")
        say("STOPPED. I cannot find the item-master export, which is where the")
        say("picture links come from.")
        say("")
        say("Put that CSV in the folder called master, next to this tool, and run again.")
        say('Or name it on the command line with --master "C:\\path\\to\\export.csv".')
        return 2

    if not args.quiet:
        say("Purchase order: %s" % os.path.basename(po_path))
        say("Item master:    %s" % os.path.basename(master_path))

    master_dir = os.path.dirname(os.path.abspath(master_path))

    master = load_master(master_path)
    if master is None:
        return 2

    from openpyxl import load_workbook
    from openpyxl.drawing.image import Image as SheetImage
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import column_index_from_string, get_column_letter
    from openpyxl.worksheet.pagebreak import Break
    from openpyxl.worksheet.properties import PageSetupProperties

    workbook = load_workbook(po_path)
    sheet = workbook[workbook.sheetnames[0]]
    for name in workbook.sheetnames:
        if find_header_row(workbook[name], ARTICLE_COLUMN)[0]:
            sheet = workbook[name]
            break

    header_row, article_column = find_header_row(sheet, ARTICLE_COLUMN)
    if not header_row:
        say("")
        say('STOPPED. I cannot find a "%s" column in %s.' % (ARTICLE_COLUMN, os.path.basename(po_path)))
        say("That is the column the pictures are matched on, so I will not guess.")
        say("What I can see in the first rows:")
        for row in range(1, min(sheet.max_row, 5) + 1):
            values = [str(sheet.cell(row=row, column=column).value) for column in
                      range(1, min(sheet.max_column, 12) + 1)]
            say("    row %d: %s" % (row, " | ".join(values)))
        return 2

    # Rows of the purchase order, top to bottom, with their article numbers.
    entries = []
    for row in range(header_row + 1, sheet.max_row + 1):
        article = sheet.cell(row=row, column=article_column).value
        article = str(article).strip() if article is not None else ""
        if not article:
            continue
        entries.append((row, article))

    if not entries:
        say("STOPPED. The purchase order has no rows under the header.")
        return 2

    # One group per article: neighbouring rows with the same article number.
    groups = []
    for row, article in entries:
        if groups and groups[-1][0] == article and groups[-1][-1] == row - 1:
            groups[-1].append(row)
        else:
            groups.append([article, row])

    if not args.quiet:
        say("%d item rows, %d different articles." % (len(entries), len(groups)))

    # Make room for the picture column, right after the article number, and
    # carry the existing column widths across so nothing else moves.
    picture_column = article_column + 1
    old_widths = []
    for letter, dimension in sheet.column_dimensions.items():
        if dimension.width:
            old_widths.append((column_index_from_string(letter), dimension.width))
    sheet.insert_cols(picture_column)
    for index, width in old_widths:
        if index >= picture_column:
            index += 1
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.column_dimensions[get_column_letter(picture_column)].width = PICTURE_COLUMN_WIDTH
    header_cell = sheet.cell(row=header_row, column=picture_column)
    header_cell.value = PICTURE_HEADER
    source_header = sheet.cell(row=header_row, column=article_column)
    if source_header.has_style:
        header_cell.font = source_header.font.copy()
        header_cell.fill = source_header.fill.copy()
        header_cell.border = source_header.border.copy()
        header_cell.alignment = source_header.alignment.copy()

    headers = {}
    for column in range(1, sheet.max_column + 1):
        headers[column] = normalise(sheet.cell(row=header_row, column=column).value)
    name_by_column = {column: str(sheet.cell(row=header_row, column=column).value or "").strip()
                      for column in range(1, sheet.max_column + 1)}

    size_column = next((column for column in headers if headers[column] == normalise(SIZE_COLUMN)), None)

    # Collapse the size variants of one article into a single row.
    rows_to_delete = []
    joined_cells = 0
    for group in groups:
        article, rows = group[0], group[1:]
        if len(rows) < 2:
            continue
        sizes = [sheet.cell(row=row, column=size_column).value if size_column else None
                 for row in rows]
        for column in range(1, sheet.max_column + 1):
            if column == picture_column:
                continue
            values = [sheet.cell(row=row, column=column).value for row in rows]
            text = ["" if value is None else str(value).strip() for value in values]
            if len(set(text)) <= 1:
                continue
            sheet.cell(row=rows[0], column=column).value = joined_value(
                values, name_by_column.get(column, ""), sizes)
            sheet.cell(row=rows[0], column=column).alignment = Alignment(
                vertical="top", wrap_text=True)
            joined_cells += 1
        rows_to_delete.extend(rows[1:])

    for row in sorted(rows_to_delete, reverse=True):
        sheet.delete_rows(row, 1)

    if rows_to_delete and not args.quiet:
        say("Collapsed %d size rows into their article row." % len(rows_to_delete))

    cache_dir = os.path.abspath(args.cache_dir or os.path.join(SCRIPT_DIR, "image_cache"))
    cache = Cache(cache_dir)
    downloader = Downloader(args.delay, quiet=args.quiet)

    placed = cached = downloaded = 0
    missing_from_master = []
    failures = []
    wanted_row_height = PICTURE_HEIGHT_PX * 0.75 + 12

    try:
        for number, group in enumerate(groups, start=1):
            article = group[0]
            row = header_row + number
            link = master.get(normalise(article))
            picture_path = None
            if not link:
                missing_from_master.append(article)
                if not args.quiet:
                    say("[%d/%d] %s  no picture link in the item master"
                        % (number, len(groups), article))
            elif cache.has_picture(link):
                picture_path = cache.picture_path(link)
                cached += 1
                if not args.quiet:
                    say("[%d/%d] %s  already saved" % (number, len(groups), article))
            else:
                dead = cache.dead_reason(link)
                if dead:
                    failures.append((article, dead))
                    if not args.quiet:
                        say("[%d/%d] %s  no picture (%s)" % (number, len(groups), article, dead))
                else:
                    try:
                        data = read_picture(link, downloader, master_dir)
                        image = prepare_image(data)
                        picture_path = cache.save_picture(link, image)
                        downloaded += 1
                        if not args.quiet:
                            say("[%d/%d] %s  saved" % (number, len(groups), article))
                    except PermanentError as error:
                        cache.mark_dead(link, str(error))
                        failures.append((article, str(error)))
                        if not args.quiet:
                            say("[%d/%d] %s  no picture (%s)" % (number, len(groups), article, error))
                    except TransientError as error:
                        failures.append((article, str(error)))
                        if not args.quiet:
                            say("[%d/%d] %s  could not download (%s); it will be retried on "
                                "the next run" % (number, len(groups), article, error))

            sheet.row_dimensions[row].height = wanted_row_height
            # The rows are four times taller than a normal purchase order row,
            # so sit the text next to the picture rather than at the bottom.
            for column in range(1, sheet.max_column + 1):
                cell = sheet.cell(row=row, column=column)
                try:
                    cell.alignment = cell.alignment.copy(vertical="center")
                except Exception:
                    pass
            if picture_path:
                picture = SheetImage(picture_path)
                sheet.add_image(picture, "%s%d" % (get_column_letter(picture_column), row))
                placed += 1

    except KeyboardInterrupt:
        say("")
        say("Stopped. Everything downloaded so far is saved. Run the same command again")
        say("and it will carry on from here without downloading those pictures twice.")
        return 130

    # A second sheet, "Print", with only what the picker reads and a picture
    # big enough to look at. The purchase order sheet above is left as it is.
    # Header names are matched case-insensitively, so "MRP" in the order still
    # fills the "Mrp" column on the print sheet.
    header_columns = {normalise(name_by_column[column]): column for column in name_by_column}

    # The order number, so a printed page can be traced back to its PO.
    po_number = ""
    for name, column in header_columns.items():
        if normalise(name) == normalise("PO Number"):
            for number in range(len(groups)):
                value = sheet.cell(row=header_row + 1 + number, column=column).value
                if value not in (None, ""):
                    po_number = str(value).strip()
                    break
            break
    if not po_number:
        po_number = os.path.splitext(os.path.basename(po_path))[0]

    print_sheet = workbook.create_sheet(PRINT_SHEET_NAME)
    print_sheet.cell(row=1, column=1, value="PO %s" % po_number).font = Font(bold=True, size=12)
    print_sheet.merge_cells(start_row=1, start_column=1, end_row=1,
                            end_column=len(PRINT_COLUMNS) + 2)
    print_sheet.row_dimensions[1].height = 18

    header_row_print = 2
    print_headers = [name for name, _ in PRINT_COLUMNS] + ["", PICTURE_HEADER]
    for index, name in enumerate(print_headers, start=1):
        cell = print_sheet.cell(row=header_row_print, column=index, value=name or None)
        cell.font = Font(bold=True, size=11)
        cell.fill = PatternFill("solid", fgColor="DDDDDD")
        cell.alignment = Alignment(vertical="center")
    for index, (name, width) in enumerate(PRINT_COLUMNS, start=1):
        print_sheet.column_dimensions[get_column_letter(index)].width = width
    print_sheet.column_dimensions[get_column_letter(len(PRINT_COLUMNS) + 1)].width = PRINT_SPACER_WIDTH
    print_picture_column = len(PRINT_COLUMNS) + 2
    print_sheet.column_dimensions[get_column_letter(print_picture_column)].width = \
        PRINT_PICTURE_WIDTH_PX / 7 + 1
    print_sheet.row_dimensions[header_row_print].height = 22

    print_row_height = PRINT_PICTURE_HEIGHT_PX * 0.75 + 8
    for number, group in enumerate(groups, start=1):
        source_row = header_row + number
        target_row = header_row_print + number
        for index, (name, _) in enumerate(PRINT_COLUMNS, start=1):
            column = header_columns.get(normalise(name))
            value = sheet.cell(row=source_row, column=column).value if column else None
            cell = print_sheet.cell(row=target_row, column=index, value=value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if isinstance(value, (int, float)):
                cell.number_format = "#,##0"
        print_sheet.row_dimensions[target_row].height = print_row_height
        link = master.get(normalise(group[0]))
        if link and cache.has_picture(link):
            picture = SheetImage(cache.picture_path(link))
            picture.width = PRINT_PICTURE_WIDTH_PX
            picture.height = PRINT_PICTURE_HEIGHT_PX
            print_sheet.add_image(picture, "%s%d" % (get_column_letter(print_picture_column),
                                                     target_row))

    print_sheet.page_setup.orientation = "landscape"
    print_sheet.page_setup.paperSize = getattr(print_sheet, "PAPERSIZE_" + PRINT_PAPER,
                                               print_sheet.PAPERSIZE_A4)
    print_sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    print_sheet.page_setup.fitToWidth = 1
    print_sheet.page_setup.fitToHeight = 0
    print_sheet.print_title_rows = "1:%d" % header_row_print
    print_sheet.page_margins.left = 0.25
    print_sheet.page_margins.right = 0.25
    print_sheet.page_margins.top = 0.3
    print_sheet.page_margins.bottom = 0.3
    print_sheet.page_margins.header = 0.15
    print_sheet.page_margins.footer = 0.15
    print_sheet.print_options.horizontalCentered = True
    print_sheet.oddFooter.center.text = "Page &P of &N"
    print_sheet.oddFooter.center.size = 9
    print_rows_per_page = 3
    for stop in range(print_rows_per_page, len(groups), print_rows_per_page):
        print_sheet.row_breaks.append(Break(id=header_row_print + stop))

    # Print setup: landscape, one page wide, the header repeated on every page.
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = getattr(sheet, "PAPERSIZE_" + PRINT_PAPER, sheet.PAPERSIZE_A4)
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "%d:%d" % (header_row, header_row)
    sheet.page_margins.left = 0.25
    sheet.page_margins.right = 0.25
    sheet.page_margins.top = 0.4
    sheet.page_margins.bottom = 0.4
    sheet.page_margins.header = 0.2
    sheet.page_margins.footer = 0.2
    sheet.print_options.horizontalCentered = True
    sheet.oddFooter.center.text = "Page &P of &N"
    sheet.oddFooter.center.size = 9

    # Where the page breaks fall. The sheet is scaled down to fit the page
    # width, so work out that scale and leave a little slack, then break
    # between articles so no picture is ever cut in half.
    page_width_pt = 841.9 if PRINT_PAPER == "A4" else 1190.6
    page_height_pt = 595.3 if PRINT_PAPER == "A4" else 841.9
    printable_width_pt = page_width_pt - 2 * 0.25 * 72
    printable_height_pt = page_height_pt - 2 * 0.4 * 72
    total_width_px = 0
    for column in range(1, sheet.max_column + 1):
        width = sheet.column_dimensions[get_column_letter(column)].width or 8.43
        total_width_px += width * 7 + 5
    scale = min(1.0, printable_width_pt / (total_width_px * 0.75))
    per_page = max(1, int((printable_height_pt / scale - 24) // wanted_row_height))
    for stop in range(per_page, len(groups), per_page):
        sheet.row_breaks.append(Break(id=header_row + stop))

    out_path = args.out
    if not out_path:
        stem, extension = os.path.splitext(os.path.basename(po_path))
        out_path = os.path.join(os.path.dirname(po_path),
                                "With-pictures-%s-%s.xlsx" % (stem, datetime.now().strftime("%d%b-%H%M")))
    out_path = os.path.abspath(out_path)
    workbook.save(out_path)

    say("")
    say("Done: %d rows, %d articles, %d pictures in the sheet (%d new, %d already saved), "
        "%d articles with no link in the item master, %d could not be downloaded."
        % (len(entries), len(groups), placed, downloaded, cached,
           len(missing_from_master), len(failures)))
    if joined_cells:
        say("%d cells carry more than one size's value." % joined_cells)
    say("Print scale: about %d%% of normal size on %s." % (round(scale * 100), PRINT_PAPER))
    say("File: %s" % out_path)
    if missing_from_master:
        say("")
        say("Not in the item master (left blank):")
        for article in missing_from_master[:25]:
            say("    %s" % article)
        if len(missing_from_master) > 25:
            say("    ... and %d more" % (len(missing_from_master) - 25))
    if failures:
        say("")
        say("Picture could not be fetched:")
        for article, reason in failures[:25]:
            say("    %s  (%s)" % (article, reason))
        say("Dead links are remembered, so the next run skips them instead of")
        say("knocking on them again.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
