"""Core logic for parsing LinkedIn post-analytics Excel exports and
compiling many of them into a single combined spreadsheet.

This module is intentionally GUI-free so it can be unit-tested and reused.

A single LinkedIn "Post Analytics" export contains two sheets:

  * PERFORMANCE        - key/value pairs (post URL, date, metrics, highlights)
  * TOP DEMOGRAPHICS   - ranked rows of Category / Value / %

`parse_file` turns one such workbook into an ordered list of `Field`s.
`compile_files` takes several parsed posts plus the set of field keys the
user ticked, and writes one combined workbook with a row per post.

NOTE: This is a copy of ``linkedin_compiler/core.py`` so it can be fetched
and run inside the browser (Pyodide) for the GitHub Pages version. The
desktop app keeps using the original. The Pages deploy workflow re-copies
the original over this file on every deploy so the two never drift. Both
`parse_file` and `compile_files` already accept file-like objects (BytesIO),
which is what the web glue feeds them, so no logic changes are needed here.
"""

from __future__ import annotations

import os
from collections import OrderedDict
from dataclasses import dataclass

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


# Field "kinds" drive how a value is written/formatted in the output workbook.
KIND_TEXT = "text"
KIND_NUMBER = "number"
KIND_PERCENT = "percent"

# Column header for the user-entered post body (the writing of the post itself,
# not the metadata). It is filled in via the GUI rather than read from the file.
CONTENT_KEY = "Post Content"

# The names LinkedIn uses for the two sheets. We match case-insensitively and
# fall back to sheet position so the tool keeps working if the labels change.
PERFORMANCE_SHEET = "performance"
DEMOGRAPHICS_SHEET = "top demographics"

# Keys that appear under a "... Highlights" section in the PERFORMANCE sheet.
# They get prefixed with the section name (e.g. "Reactions - Top job title")
# so the reaction and comment highlights don't collide.
_HIGHLIGHT_SECTIONS = {
    "reactions highlights": "Reactions",
    "comments highlights": "Comments",
}


@dataclass
class Field:
    """One selectable piece of data extracted from a post."""

    key: str            # stable column header, e.g. "Impressions"
    value: object       # the parsed value (str / int / float / None)
    kind: str = KIND_TEXT


def _coerce_number(value):
    """Turn a numeric-looking string into an int/float, else return it as-is.

    LinkedIn stores metrics like Impressions as the string "221"; we want real
    numbers in the output so the user can sum/average them in Excel.
    """
    if value is None:
        return None, KIND_TEXT
    if isinstance(value, (int, float)):
        return value, KIND_NUMBER
    text = str(value).strip()
    if text == "":
        return None, KIND_TEXT
    # Allow thousands separators just in case ("1,234").
    cleaned = text.replace(",", "")
    try:
        num = int(cleaned)
        return num, KIND_NUMBER
    except ValueError:
        try:
            num = float(cleaned)
            return num, KIND_NUMBER
        except ValueError:
            return text, KIND_TEXT


def _find_sheet(wb, wanted_name, position):
    """Locate a sheet by (case-insensitive) name, falling back to position."""
    for ws in wb.worksheets:
        if ws.title.strip().lower() == wanted_name:
            return ws
    if 0 <= position < len(wb.worksheets):
        return wb.worksheets[position]
    return None


def _parse_performance(ws):
    """Yield Fields from the PERFORMANCE sheet (key/value pairs)."""
    fields = []
    current_highlight = None  # prefix to apply, or None outside a highlight block

    for row in ws.iter_rows(values_only=True):
        key = row[0] if len(row) > 0 else None
        value = row[1] if len(row) > 1 else None

        if key is None or str(key).strip() == "":
            continue
        key = str(key).strip()

        has_value = not (value is None or (isinstance(value, str) and value.strip() == ""))

        if not has_value:
            # A label with no value is a section header. Detect highlight blocks
            # by keyword (the date range in the header varies between exports).
            low = key.lower()
            current_highlight = None
            for needle, prefix in _HIGHLIGHT_SECTIONS.items():
                if low.startswith(needle):
                    current_highlight = prefix
                    break
            continue

        if current_highlight:
            key = f"{current_highlight} - {key}"
            fields.append(Field(key=key, value=str(value).strip(), kind=KIND_TEXT))
            continue

        # Regular metric / metadata row.
        num, kind = _coerce_number(value)
        if kind == KIND_NUMBER:
            fields.append(Field(key=key, value=num, kind=KIND_NUMBER))
        else:
            fields.append(Field(key=key, value=str(value).strip(), kind=KIND_TEXT))

    return fields


def _parse_demographics(ws):
    """Yield Fields from the TOP DEMOGRAPHICS sheet.

    Each category's ranked rows become position-based fields so the same rank
    lines up across different posts, e.g.::

        "Seniority #1"     -> "Senior"
        "Seniority #1 (%)" -> 0.307
        "Seniority #2"     -> "CXO"
        ...
    """
    fields = []
    rank_by_category = {}

    rows = list(ws.iter_rows(values_only=True))
    for idx, row in enumerate(rows):
        category = row[0] if len(row) > 0 else None
        value = row[1] if len(row) > 1 else None
        pct = row[2] if len(row) > 2 else None

        if category is None or str(category).strip() == "":
            continue
        category = str(category).strip()

        # Skip the header row ("Category" / "Value" / "%").
        if idx == 0 and category.lower() == "category":
            continue

        rank = rank_by_category.get(category, 0) + 1
        rank_by_category[category] = rank

        fields.append(
            Field(key=f"{category} #{rank}", value=value, kind=KIND_TEXT)
        )
        pct_value, _ = (_coerce_number(pct))
        fields.append(
            Field(key=f"{category} #{rank} (%)", value=pct_value, kind=KIND_PERCENT)
        )

    return fields


def parse_file(path):
    """Parse one LinkedIn post-analytics workbook into a list of Fields.

    `path` may be a filesystem path or a file-like object (e.g. BytesIO); the
    browser version passes uploaded bytes wrapped in BytesIO.

    The returned list preserves the natural reading order of the export, which
    is also the order fields are offered to the user in the GUI.
    """
    # NB: not read_only — some LinkedIn exports declare wrong sheet dimensions,
    # which makes read_only mode stop after the first row.
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        fields = []

        perf = _find_sheet(wb, PERFORMANCE_SHEET, 0)
        if perf is not None:
            fields.extend(_parse_performance(perf))

        demo = _find_sheet(wb, DEMOGRAPHICS_SHEET, 1)
        if demo is not None:
            fields.extend(_parse_demographics(demo))
    finally:
        wb.close()

    if not fields:
        raise ValueError(
            "No recognizable data found. Is this a LinkedIn post-analytics export?"
        )
    return fields


@dataclass
class Post:
    """A single parsed post: its source path and its fields, keyed for lookup."""

    path: str
    fields: list  # list[Field] in reading order

    @property
    def name(self):
        return os.path.basename(self.path)

    def as_map(self):
        """Return {key: Field} for quick lookup during compilation."""
        return {f.key: f for f in self.fields}


def load_posts(paths):
    """Parse many files. Returns (posts, errors).

    `errors` is a list of (path, message) for files that failed to parse, so
    the caller can report them without aborting the whole batch.
    """
    posts = []
    errors = []
    for path in paths:
        try:
            posts.append(Post(path=path, fields=parse_file(path)))
        except Exception as exc:  # noqa: BLE001 - surfaced to the user
            errors.append((path, str(exc)))
    return posts, errors


def set_post_content(post, text):
    """Attach the user-entered post body to a post.

    The field is inserted immediately after "Post URL" (or at the front if the
    post has no URL) so it lands between the URL and the date in the export.
    Calling it again just updates the existing value.
    """
    text = text or ""
    for field in post.fields:
        if field.key == CONTENT_KEY:
            field.value = text
            return
    insert_at = 0
    for i, field in enumerate(post.fields):
        if field.key == "Post URL":
            insert_at = i + 1
            break
    post.fields.insert(insert_at, Field(key=CONTENT_KEY, value=text, kind=KIND_TEXT))


def available_fields(posts):
    """Ordered union of every field key across all posts.

    Order is "first seen wins", so columns follow the natural export layout and
    stay stable regardless of which post happens to have an extra field.
    """
    seen = OrderedDict()
    for post in posts:
        for field in post.fields:
            if field.key not in seen:
                seen[field.key] = field.kind
    return seen  # OrderedDict[key] -> kind


def compile_files(posts, selected_keys, output_path, include_source=True):
    """Write a combined workbook: one row per post, one column per selected key.

    `selected_keys` is an iterable of field keys (must match `available_fields`).
    `output_path` may be a filesystem path or a file-like object (e.g. BytesIO);
    the browser version passes a BytesIO and reads the bytes back out.
    The column order follows `available_fields`, filtered to the selection.
    """
    field_kinds = available_fields(posts)
    # Keep the canonical order, restricted to what the user selected.
    selected = [k for k in field_kinds if k in set(selected_keys)]
    if not selected:
        raise ValueError("No criteria selected. Tick at least one field to export.")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Combined Posts"

    headers = (["Source File"] if include_source else []) + selected
    ws.append(headers)

    # Bold header row.
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    ws.freeze_panes = "A2"

    for post in posts:
        post_map = post.as_map()
        row = [post.name] if include_source else []
        for key in selected:
            field = post_map.get(key)
            row.append(field.value if field is not None else None)
        ws.append(row)

    # Apply percentage number-format to %-columns and auto-ish column widths.
    first_data_col = 1 + (1 if include_source else 0)
    for offset, key in enumerate(selected):
        col_idx = first_data_col + offset
        letter = get_column_letter(col_idx)
        if field_kinds.get(key) == KIND_PERCENT:
            for r in range(2, ws.max_row + 1):
                ws.cell(row=r, column=col_idx).number_format = "0.0%"
        if key == CONTENT_KEY:
            # Keep the whole post body in a single, non-wrapping cell so the row
            # height never grows to fit it. These files are read by another AI,
            # which wants the full text in one cell, not spilled across the row.
            for r in range(2, ws.max_row + 1):
                ws.cell(row=r, column=col_idx).alignment = Alignment(
                    wrap_text=False, vertical="top")
            ws.column_dimensions[letter].width = 50
            continue
        # Width based on header length, capped for sanity.
        ws.column_dimensions[letter].width = min(max(len(key) + 2, 12), 45)

    if include_source:
        ws.column_dimensions["A"].width = 32

    wb.save(output_path)
    return output_path
