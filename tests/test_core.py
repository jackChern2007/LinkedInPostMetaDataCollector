"""Tests for the parsing and compilation logic.

Run from the project root with:  python -m pytest   (or: python tests/test_core.py)
"""

import os
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from linkedin_compiler import core  # noqa: E402

SAMPLE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "sample_data", "PostAnalytics_example.xlsx",
)


def test_parse_sample_extracts_expected_fields():
    fields = core.parse_file(SAMPLE)
    fmap = {f.key: f for f in fields}

    # Metadata stays as text.
    assert fmap["Post URL"].value.startswith("https://www.linkedin.com/")
    assert fmap["Post Date"].value == "Mar 19, 2026"

    # Metrics become real numbers.
    assert fmap["Impressions"].value == 221
    assert fmap["Impressions"].kind == core.KIND_NUMBER
    assert fmap["Reactions"].value == 5

    # Highlight sections are namespaced so reactions/comments don't collide.
    assert fmap["Reactions - Top job title"].value == "Business Solutions Specialist"
    assert fmap["Comments - Top job title"].value == "President"

    # Demographics are rank-numbered with a paired percentage field.
    assert fmap["Seniority #1"].value == "Senior"
    assert fmap["Seniority #1 (%)"].kind == core.KIND_PERCENT
    assert abs(fmap["Seniority #1 (%)"].value - 0.307) < 1e-6
    assert fmap["Seniority #5"].value == "Entry"


def test_available_fields_is_ordered_union():
    posts, errors = core.load_posts([SAMPLE, SAMPLE])
    assert errors == []
    keys = list(core.available_fields(posts))
    # First seen wins -> URL comes before metrics before demographics.
    assert keys[0] == "Post URL"
    assert keys.index("Impressions") < keys.index("Seniority #1")
    # No duplicates despite two identical files.
    assert len(keys) == len(set(keys))


def test_load_posts_reports_bad_files_without_aborting():
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        wb = openpyxl.Workbook()
        wb.active["A1"] = "not a linkedin export"
        wb.save(tmp.name)
        bad = tmp.name
    try:
        posts, errors = core.load_posts([SAMPLE, bad])
        assert len(posts) == 1            # the good one still loaded
        assert len(errors) == 1           # the bad one was reported
        assert errors[0][0] == bad
    finally:
        os.unlink(bad)


def test_compile_writes_selected_columns_in_canonical_order():
    posts, _ = core.load_posts([SAMPLE, SAMPLE])
    # Deliberately pass selection out of order to prove canonical ordering wins.
    selected = ["Reactions", "Post URL", "Seniority #1 (%)", "Impressions"]
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "combined.xlsx")
        core.compile_files(posts, selected, out, include_source=True)
        wb = openpyxl.load_workbook(out)
        ws = wb.active

        headers = [c.value for c in ws[1]]
        assert headers == ["Source File", "Post URL", "Impressions",
                           "Reactions", "Seniority #1 (%)"]
        assert ws.max_row == 3  # header + 2 posts

        # Percentage column carries a percent number format.
        pct_col = headers.index("Seniority #1 (%)") + 1
        assert ws.cell(row=2, column=pct_col).number_format == "0.0%"


def test_post_content_is_placed_after_url_and_does_not_wrap():
    posts, _ = core.load_posts([SAMPLE])
    body = "Line one of the post.\nLine two with a hashtag #growth"
    core.set_post_content(posts[0], body)

    # Appears as a field immediately after Post URL, before Post Date.
    keys = list(core.available_fields(posts))
    assert keys.index("Post URL") + 1 == keys.index(core.CONTENT_KEY)
    assert keys.index(core.CONTENT_KEY) < keys.index("Post Date")

    # Calling again updates rather than duplicates.
    core.set_post_content(posts[0], body)
    assert sum(1 for f in posts[0].fields if f.key == core.CONTENT_KEY) == 1

    selected = ["Post URL", core.CONTENT_KEY, "Post Date"]
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "combined.xlsx")
        core.compile_files(posts, selected, out, include_source=False)
        wb = openpyxl.load_workbook(out)
        ws = wb.active

        headers = [c.value for c in ws[1]]
        assert headers == ["Post URL", core.CONTENT_KEY, "Post Date"]

        content_col = headers.index(core.CONTENT_KEY) + 1
        cell = ws.cell(row=2, column=content_col)
        assert cell.value == body                       # full body in one cell
        assert not cell.alignment.wrap_text             # cell must not wrap
        assert ws.row_dimensions[2].height is None      # row height stays default


def test_compile_requires_a_selection():
    posts, _ = core.load_posts([SAMPLE])
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "combined.xlsx")
        try:
            core.compile_files(posts, [], out)
            assert False, "expected ValueError for empty selection"
        except ValueError:
            pass


if __name__ == "__main__":
    # Minimal runner so the suite works even without pytest installed.
    funcs = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    for fn in funcs:
        fn()
        print(f"PASS  {fn.__name__}")
    print(f"\nAll {len(funcs)} tests passed.")
