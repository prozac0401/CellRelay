"""Local-only registration input checks. No live AWS requests."""

from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from openpyxl import Workbook

from app.excel import com_excel
from app.excel.excel_reader import ExcelReader, ExcelReaderError, UserRecord


def _sheet():
    book = Workbook()
    sheet = book.active
    sheet.title = "Users"
    sheet["B4"], sheet["C4"], sheet["F4"] = "ID", "Name", "Team"
    return sheet


def _put(sheet, row, user):
    sheet[f"B{row}"] = user.user_id
    sheet[f"C{row}"] = user.name
    sheet[f"F{row}"] = user.team


def _reader(tmp_path, sheet, backend="ooxml"):
    path = tmp_path / "users.xlsx"
    sheet.parent.save(path)
    sheet.parent.close()
    reader = ExcelReader(backend)
    reader.load(path)
    reader.select_sheet("Users")
    return reader


def _record(address, user):
    return UserRecord(address, user.email, user.name, user.team)


def test_snapshot_is_contiguous_and_preserves_duplicates(tmp_path, sample_user):
    sheet = _sheet()
    for row in (5, 6, 8):
        _put(sheet, row, sample_user)
    reader = _reader(tmp_path, sheet)
    original = reader.path.read_bytes()
    records = reader.read_user_records("b5")
    assert records == [_record("B5", sample_user), _record("B6", sample_user)]
    assert reader.estimate_total_items() == 2
    assert reader.current_cell_address == "B5"
    assert reader.current_text == sample_user.user_id
    assert reader.advance() == "B6" and reader.current_text == sample_user.user_id
    assert reader.advance() == "B7" and reader.current_text is None
    reader.set_start_cell("B6")
    assert reader.read_user_records() == records[1:]
    assert reader.path.read_bytes() == original
    reader.close()


def test_header_lookup_handles_resume_over_multiple_batches(tmp_path, sample_user):
    sheet = _sheet()
    for row in range(5, 520):
        _put(sheet, row, sample_user)
    reader = _reader(tmp_path, sheet)
    assert len(reader.read_user_records("B5")) == 515
    assert reader.read_user_records("B519") == [_record("B519", sample_user)]
    reader.close()


def test_team_preserves_spaces_and_can_precede_id(tmp_path, sample_user):
    sheet = _sheet()
    _put(sheet, 5, sample_user)
    sheet["F4"], sheet["A4"] = None, "Team"
    sheet["A5"] = " " + sample_user.team + " "
    reader = _reader(tmp_path, sheet)
    assert reader.read_user_records("B5")[0].team == sheet["A5"].value
    reader.close()


@pytest.mark.parametrize(
    "address, value, message",
    [
        ("C4", None, "Name"),
        ("C4", "name", "Name"),
        ("F4", None, "Team"),
        ("F4", "Team ", "Team"),
        ("D4", "Team", "Team"),
        ("B4", "Team", "Team"),
    ],
)
def test_missing_or_ambiguous_header(tmp_path, address, value, message):
    sheet = _sheet()
    sheet[address] = value
    reader = _reader(tmp_path, sheet)
    with pytest.raises(ExcelReaderError, match=message):
        reader.read_user_records("B5")
    reader.close()


@pytest.mark.parametrize(
    "address, value",
    [
        ("B6", " "),
        ("B6", "@"),
        ("B6", "#REF!"),
        ("C6", None),
        ("C6", " "),
        ("C6", "#N/A"),
        ("C6", "!" * 101),
        ("F6", None),
        ("F6", " "),
        ("F6", "#VALUE!"),
    ],
)
def test_invalid_later_cells_reject_whole_batch(tmp_path, sample_user, address, value):
    sheet = _sheet()
    for row in (5, 6):
        _put(sheet, row, sample_user)
    sheet[address] = value
    reader = _reader(tmp_path, sheet)
    with pytest.raises(ExcelReaderError, match=address):
        reader.read_user_records("B5")
    assert reader.current_cell_address == "B5"
    reader.close()


def test_id_must_be_a_bare_identifier(tmp_path, sample_user):
    sheet = _sheet()
    _put(sheet, 5, sample_user)
    sheet["B5"] = sample_user.email
    reader = _reader(tmp_path, sheet)
    with pytest.raises(ExcelReaderError, match="B5"):
        reader.read_user_records("B5")
    reader.close()


def test_changed_source_blocks_user_snapshot(tmp_path):
    reader = _reader(tmp_path, _sheet())
    reader.path.write_bytes(b"changed")
    with pytest.raises(ExcelReaderError, match="변경"):
        reader.read_user_records("B5")
    reader.close()


def test_com_resumes_and_handles_single_cell_ranges(tmp_path, monkeypatch, sample_user):
    path = tmp_path / "users.xlsb"
    path.write_bytes(b"opaque workbook")
    monkeypatch.setattr(com_excel, "sheet_names", lambda _: ["Users"])
    pythoncom = Mock(COINIT_APARTMENTTHREADED=2)
    client = Mock()
    monkeypatch.setattr(com_excel, "_load_runtime", lambda: (pythoncom, client))
    app = client.DispatchEx.return_value
    book = app.Workbooks.Open.return_value
    sheet = book.Worksheets.Item.return_value
    sheet.Rows.Count = 1048576
    sheet.UsedRange.Row, sheet.UsedRange.Rows.Count = 4, 3
    sheet.UsedRange.Column, sheet.UsedRange.Columns.Count = 2, 5
    ranges = {
        "C1:C5": ((None,), (None,), (None,), ("Name",), (sample_user.name,)),
        "A4:F4": ((None, "ID", "Name", None, None, "Team"),),
        "B6:C6": ((sample_user.user_id, sample_user.name),),
        "F6:F6": sample_user.team,
    }
    sheet.Range.side_effect = lambda address: SimpleNamespace(Value2=ranges[address])
    reader = ExcelReader("com")
    reader.load(path)
    reader.select_sheet("Users")
    assert reader.read_user_records("B6") == [_record("B6", sample_user)]
    assert reader.current_text == sample_user.user_id
    assert reader.estimate_total_items() == 1
    assert reader.advance() == "B7" and reader.current_text is None
    app.Workbooks.Open.assert_called_once()
    assert app.Workbooks.Open.call_args.kwargs["ReadOnly"] is True
    book.Close.assert_called_once_with(SaveChanges=False)
    app.Quit.assert_called_once()
    pythoncom.CoUninitialize.assert_called_once()
    reader.close()


def test_native_excel_registration_snapshot(tmp_path, sample_user):
    sheet = _sheet()
    _put(sheet, 5, sample_user)
    _put(sheet, 6, sample_user)
    reader = _reader(tmp_path, sheet, backend="auto")
    try:
        if reader.backend != "com":
            pytest.skip("Desktop Excel COM unavailable")
        original = reader.path.read_bytes()
        assert reader.read_user_records("B5") == [
            _record("B5", sample_user),
            _record("B6", sample_user),
        ]
        assert reader.estimate_total_items() == 2
        assert reader.advance() == "B6" and reader.current_text == sample_user.user_id
        assert reader.advance() == "B7" and reader.current_text is None
        assert reader.path.read_bytes() == original
    finally:
        reader.close()
