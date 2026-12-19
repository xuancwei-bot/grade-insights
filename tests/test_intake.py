from datetime import timezone
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook
from xlsxwriter import Workbook as XLSXWriter

from analysis import ITEM, MAP, TOTAL
from intake import MAX_UNPACKED, MAX_UPLOAD, IntakeError, import_workbook

DEMO = Path(__file__).resolve().parents[1] / "examples"
CLEAN = (DEMO / "demo_clean.xlsx").read_bytes()


def workbook(sheets):
    book = Workbook()
    book.remove(book.active)
    for title, rows in sheets.items():
        sheet = book.create_sheet(title)
        for row in rows:
            sheet.append(row)
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()


def replace_part(blob, filename, transform):
    buf = BytesIO()
    with ZipFile(BytesIO(blob)) as original, ZipFile(buf, "w", ZIP_DEFLATED) as altered:
        for name in original.namelist():
            part = original.read(name)
            altered.writestr(name,transform(part) if name == filename else part)
    return buf.getvalue()


def test_valid_intake_keeps_source_and_hand_calculation(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    x = import_workbook(CLEAN, "C:\\Sem1\\实际成绩.XLSX")
    assert x.source.filename == "实际成绩.XLSX"
    assert x.source.size_bytes == len(CLEAN)
    assert x.source.sheets == ("成绩", "小题成绩", "知识点映射")
    assert x.source.row_count == 20
    assert x.source.imported_at.tzinfo == timezone.utc
    assert not list(tmp_path.iterdir())
    assert capsys.readouterr().out == ""
    g = x.result.groups.query('班级 == "计科 1 班" and 科目 == "Python"').iloc[0]
    assert (g["及格率"],g["原始均分（同满分）"]) == (.5,61.25)
    weak = x.result.practice.query('班级 == "计科 1 班" and 知识点 == "列表切片"').iloc[0]
    assert (weak["得分"],weak["可得分"],weak["证据覆盖率"]) == (58,160,1)


def test_filename_and_format_use_both_signals():
    with pytest.raises(IntakeError,match="只支持"):
        import_workbook(CLEAN,"改后缀.xlsm")
    with pytest.raises(IntakeError,match="不是有效"):
        import_workbook(b"score,100\n","伪装.xlsx")
    buffer = BytesIO()
    with ZipFile(buffer,"w") as archive:
        archive.writestr("scores.csv","score,100\n")
    with pytest.raises(IntakeError,match="结构"):
        import_workbook(buffer.getvalue(),"伪装.xlsx")


def test_upload_and_unpacked_limits():
    with pytest.raises(IntakeError,match="8 MiB"):
        import_workbook(b"x"*(MAX_UPLOAD + 1),"过大.xlsx")
    buf = BytesIO(CLEAN)
    with ZipFile(buf,"a",ZIP_DEFLATED) as archive, archive.open("unused.bin","w") as entry:
        for _ in range(MAX_UNPACKED // (1024 * 1024) + 1):
            entry.write(b"X"*(1024 * 1024))
    assert len(buf.getvalue()) < MAX_UPLOAD
    with pytest.raises(IntakeError,match="48 MiB"):
        import_workbook(buf.getvalue(),"过大.xlsx")


def test_formula_with_cached_score_is_rejected_even_if_dimension_lies():
    out = BytesIO()
    with XLSXWriter(out,{"in_memory":True}) as book:
        sheet = book.add_worksheet("成绩")
        sheet.write_row(0,0,TOTAL)
        sheet.write_row(1,0,["月考", "001", "一班", "Python", 0, 100, "实考"])
        sheet.write_formula(1,4,"=100-1",None,99)
    false_dimension = replace_part(out.getvalue(),"xl/worksheets/sheet1.xml",
                                   lambda xml: xml.replace(b'<dimension ref="A1:G2"',b'<dimension ref="A1"'))
    with pytest.raises(IntakeError,match="E2.*粘贴为“值”") as e:
        import_workbook(false_dimension,"分数.xlsx")
    assert "=100-1" not in str(e.value)


def test_optional_mapping_formula_rejected_and_sheet_not_required():
    sheet_data=[TOTAL,["月考","001","一班","Python",85,100,"实考"]]
    x=import_workbook(workbook({"成绩":sheet_data}),"只传成绩.xlsx")
    assert not len(x.result.item_details)
    with pytest.raises(IntakeError,match="知识点映射.*F2"):
        import_workbook(workbook({"成绩":sheet_data,"小题成绩":[ITEM],
             "知识点映射":[MAP,["月考","Python","1","函数",10,"=1+1"]]}),"公式建议.xlsx")


def test_header_missing_duplicate_and_data_rows_are_distinct():
    with pytest.raises(IntakeError,match="找不到「成绩」"):
        import_workbook(workbook({"Sheet1":[TOTAL]}),"错误.xlsx")
    with pytest.raises(IntakeError,match="第 1 行缺少列.*状态"):
        import_workbook(workbook({"成绩":[TOTAL[:-1]]}),"缺列.xlsx")
    with pytest.raises(IntakeError,match="「成绩」表头重复"):
        import_workbook(workbook({"成绩":[TOTAL+[" 成绩 "]]}),"两列.xlsx")
    x=import_workbook(workbook({"成绩":[TOTAL,[],["月考","001","一班","Python",120,100,"实考"],
                           ["月考","002","一班","Python",0,100,"实考"]]}),"行号.xlsx")
    assert x.source.row_count == 2
    assert x.result.issues.iloc[0]["Excel 行"] == 3
    assert x.result.valid.iloc[0]["Excel 行"] == 4
    assert x.result.valid.iloc[0]["学号"] == "002"
    assert x.result.valid.iloc[0]["成绩"] == 0


def test_forbid_xml_doctype_before_opening_workbook():
    dirty = replace_part(CLEAN,"xl/workbook.xml",lambda xml: xml.replace(
        b"?>",b"?><!DOCTYPE workbook [<!ENTITY x 'hidden'>]>",1))
    with pytest.raises(IntakeError,match="XML 声明"):
        import_workbook(dirty,"不合规.xlsx")
