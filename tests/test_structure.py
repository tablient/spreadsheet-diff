"""Structure comparison (audit F11): wide grouped columns, rows without an explicit index, unreadable metadata that must
not hide an independent change, and the same bytes in, the same text out. Synthetic workbooks only."""
import io
import zipfile

import openpyxl
import pytest
from openpyxl.utils import get_column_letter as L

from tablient_diffs.diff import diff_workbooks
from tablient_diffs.render import render


def book(hide_cols=None, hide_rows=(), filter_ref="A1:B4"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for row in [("Item", "Amount"), ("A", 10), ("B", 20), ("C", 30)]:
        ws.append(row)
    for lo, hi in (hide_cols or []):
        ws.column_dimensions.group(L(lo), L(hi), hidden=True)
    for r in hide_rows:
        ws.row_dimensions[r].hidden = True
    ws.auto_filter.ref = filter_ref
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def rewrite(data, fn, part="xl/worksheets/sheet1.xml"):
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for item in src.infolist():
            raw = src.read(item.filename)
            if item.filename == part:
                raw = fn(raw.decode()).encode()
            dst.writestr(item, raw)
    return out.getvalue()


def diff(a, b):
    first = diff_workbooks("m.xlsx", a, b)
    second = diff_workbooks("m.xlsx", a, b)
    assert first == second and render([first]) == render([second])          # same bytes in, same text out
    return first


@pytest.mark.parametrize("end", [1000, 1001, 1002, 1003, 1004, 5000, 16383])
def test_a_wide_hidden_group_is_compared_past_the_old_truncation_boundary(end):
    a, b = book([(3, end)]), book([(3, end + 1)])
    for x, y in ((a, b), (b, a)):                                              # forward and reverse
        fd = diff(x, y)
        assert fd.changed and any("hidden columns changed" in p for p in fd.parts), end


def test_the_last_legal_column_is_compared():
    fd = diff(book([(3, 16383)]), book([(3, 16384)]))
    assert fd.changed and any("hidden columns changed (C-XFC -> C-XFD)" in p for p in fd.parts)


def test_equivalent_splits_of_the_same_hidden_columns_are_not_a_change():
    whole = book([(3, 1500)])
    split = rewrite(whole, lambda t: t.replace("<cols>", "<cols>").replace('min="3" max="1500"', 'min="3" max="700"')
                    .replace("</cols>", '<col min="701" max="1500" width="13" customWidth="1" hidden="1"/></cols>'))
    assert 'min="701"' in zipfile.ZipFile(io.BytesIO(split)).read("xl/worksheets/sheet1.xml").decode()
    fd = diff(whole, split)
    assert not fd.parts and not fd.sheets


def drop_row_index(data, row=3):
    return rewrite(data, lambda t: t.replace(f'<row r="{row}"', "<row", 1))


def test_rows_without_an_index_are_compared_and_do_not_hide_a_filter_change():
    a = book()
    b = drop_row_index(book(hide_rows=[3], filter_ref="A1:B5"))
    fd = diff(a, b)
    assert any("hidden rows changed (none -> 3)" in p for p in fd.parts)
    assert any("filter range changed (A1:B4 -> A1:B5)" in p for p in fd.parts)
    assert not any("could not be compared" in p for p in fd.parts)
    back = diff(b, a)
    assert any("hidden rows changed (3 -> none)" in p for p in back.parts)


def test_unreadable_column_metadata_does_not_hide_independent_changes():
    broken = rewrite(book([(3, 5)], hide_rows=[3], filter_ref="A1:B5"), lambda t: t.replace('max="5"', 'max="99999"'))
    fd = diff(book([(3, 5)]), broken)
    assert any("hidden columns could not be compared" in p for p in fd.parts)
    assert any("hidden rows changed (none -> 3)" in p for p in fd.parts)
    assert any("filter range changed (A1:B4 -> A1:B5)" in p for p in fd.parts)


def test_an_unreadable_file_gives_the_same_text_every_time_and_names_no_temp_path():
    broken = rewrite(book(), lambda t: t.replace('<row r="3"', '<row r="three"', 1))
    fd = diff(book(), broken)                                 # diff() asserts two runs are equal
    assert fd.status == "error" and "/tmp" not in fd.error and ".xlsx" not in fd.error


def test_unreadable_column_metadata_is_reported_not_clean():
    broken = rewrite(book([(3, 5)]), lambda t: t.replace('max="5"', 'max="99999"'))
    fd = diff(book([(3, 5)]), broken)
    assert fd.changed and any("hidden columns could not be compared" in p for p in fd.parts)


def test_a_quiet_comparison_says_what_it_compared_and_what_it_did_not():
    text = render([diff(book(), book())])
    assert "worksheet filter ranges" in text and "Not compared: filter criteria" in text
    assert "named-range scope" not in text


def test_independent_filter_visibility_controls():
    """A row hidden by a filter is a row-visibility change; a changed filter range is its own line."""
    a = book(filter_ref="A1:B4")
    b = book(hide_rows=[2, 3], filter_ref="A1:B4")
    fd = diff(a, b)
    assert any("hidden rows changed (none -> 2-3)" in p for p in fd.parts) and not any("filter range" in p for p in fd.parts)
