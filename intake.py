"""The in-memory input boundary for real .xlsx workbooks."""
from dataclasses import dataclass
from datetime import datetime, timezone
from io import BytesIO
from pathlib import PurePosixPath
import unicodedata
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile, is_zipfile
from zlib import error as ZlibError

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from analysis import ITEM, MAP, TOTAL, Result, analyze

MAX_UPLOAD = 8 * 1024 * 1024
MAX_UNPACKED = 48 * 1024 * 1024
MAX_ROWS = 100_000
MAX_HEADER_COLUMNS = 256
_MAX_PARTS = 4096
_SCHEMA = {"成绩": TOTAL, "小题成绩": ITEM, "知识点映射": MAP}
_SHEET_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
_TYPES_NAMESPACE = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_REQUIRED_PARTS = {"[Content_Types].xml", "_rels/.rels", "xl/workbook.xml"}


class IntakeError(ValueError):
    """Safe, actionable error suitable for showing directly in the local UI."""


@dataclass(frozen=True)
class WorkbookSource:
    filename: str
    size_bytes: int
    sheets: tuple[str, ...]
    imported_at: datetime
    row_count: int


@dataclass(frozen=True)
class ImportedWorkbook:
    result: Result
    source: WorkbookSource


def _display_filename(filename):
    if not isinstance(filename, str):
        raise IntakeError("请选择有文件名的 .xlsx 工作簿。")
    basename = PurePosixPath(filename.replace("\\", "/")).name
    basename = "".join(c for c in basename if not unicodedata.category(c).startswith("C")).strip()
    if not basename.lower().endswith(".xlsx") or len(basename) <= 5:
        raise IntakeError("只支持 .xlsx 工作簿；请用 Excel 的“另存为”导出 .xlsx，不要只改后缀。")
    return (basename[:-5][:155] + basename[-5:]) if len(basename) > 160 else basename


def _verify_xlsx(blob):
    if not is_zipfile(BytesIO(blob)):
        raise IntakeError("文件不是有效的 .xlsx 工作簿，可能损坏、加密或格式不对。请重新另存为 .xlsx。")
    with ZipFile(BytesIO(blob)) as archive:
        details = archive.infolist()
        if sum(part.file_size for part in details) > MAX_UNPACKED:
            raise IntakeError("工作簿解压后超过 48 MiB，请移除无关工作表、嵌入内容或拆分文件。")
        if len(details) > _MAX_PARTS:
            raise IntakeError("工作簿包含过多内部组件，请复制必要工作表到新 .xlsx 后重试。")
        filenames = set()
        for part in details:
            name = part.filename
            pure = PurePosixPath(name)
            if (name in filenames or pure.is_absolute() or ".." in pure.parts or "\\" in name
                or "\0" in part.orig_filename or part.flag_bits & 1
                or part.compress_type not in (ZIP_STORED, ZIP_DEFLATED)):
                raise IntakeError("工作簿内部结构不支持或包含加密内容，请另存为普通 .xlsx 后重试。")
            filenames.add(name)
            if name.lower().endswith("/vbaproject.bin"):
                raise IntakeError("不接受带宏的工作簿，请在 Excel 中另存为不含宏的 .xlsx。")

        if not _REQUIRED_PARTS.issubset(filenames):
            raise IntakeError("压缩包缺少 .xlsx 工作簿结构；请直接上传 Excel 导出的 .xlsx，而不是 ZIP。")

        # OOXML does not need DTDs or user-defined entities. Check before opening
        # any workbook XML. Strip NULs only for marker matching (UTF-16/32).
        for name in filenames:
            if name.lower().endswith((".xml", ".rels")):
                with archive.open(name) as xml:
                    tail = b""
                    while chunk := xml.read(256 * 1024):
                        data = tail + chunk.replace(b"\x00", b"").upper()
                        if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                            raise IntakeError("工作簿含不支持的 XML 声明，请用 Excel 复制为纯值的新 .xlsx。")
                        tail = data[-15:]

        types = ElementTree.fromstring(archive.read("[Content_Types].xml"))
        if not any(node.get("PartName") == "/xl/workbook.xml"
                   and node.get("ContentType") == _SHEET_MIME
                   for node in types.iter(_TYPES_NAMESPACE + "Override")):
            raise IntakeError("不是普通 .xlsx 工作簿（例如模板或启用宏的文件）；请另存为 .xlsx。")


def _cell_has_formula(cell):
    return cell.data_type == "f"


def _nonempty(cell):
    return cell.value is not None and (not isinstance(cell.value, str) or bool(cell.value.strip()))


def _inspect_sheet(sheet, expected):
    # A forged/stale dimension must not hide rows from the formula check.
    sheet.reset_dimensions()
    header = next(sheet.iter_rows(min_row=1, max_row=1, max_col=MAX_HEADER_COLUMNS), ())
    names = {}
    for col, cell in enumerate(header, 1):
        if _cell_has_formula(cell):
            raise IntakeError(f"「{sheet.title}」的 {get_column_letter(col)}1 是公式；表头应为普通文本。")
        name = str(cell.value).strip().lstrip("\ufeff") if cell.value is not None else ""
        if name in expected:
            if name in names:
                raise IntakeError(f"「{sheet.title}」第 1 行的「{name}」表头重复，请保留一列。")
            names[name] = col

    missing = [field for field in expected if field not in names]
    if missing:
        raise IntakeError(f"「{sheet.title}」第 1 行缺少列：{'、'.join(missing)}。请对照空白模板。")

    found = []
    number_found = 0
    rows = []
    positions = tuple(names[field] for field in expected)
    for row_number, row in enumerate(sheet.iter_rows(min_row=2,max_col=max(positions)), 2):
        if row_number > MAX_ROWS + 1:
            raise IntakeError(f"「{sheet.title}」超出 100,000 行上限，请拆分，或删除远处的残留空行。")
        values = [row[col-1] for col in positions]
        number_found += any(_nonempty(cell) for cell in values)
        rows.append([cell.value for cell in values])
        for col, cell in zip(positions, values):
            if _cell_has_formula(cell):
                found.append(f"{get_column_letter(col)}{row_number}")
                if len(found) == 5:
                    break
        if len(found) == 5:
            break
    if found:
        raise IntakeError(f"「{sheet.title}」发现公式单元格（如 {'、'.join(found)}）。"
                          "请在 Excel 中复制相关数据，选择性粘贴为“值”后重新上传；不会采用公式缓存值。")
    return pd.DataFrame(rows, columns=expected, dtype=object), number_found


def import_workbook(payload: bytes, filename: str, *, pass_rate=.60, practice_cutoff=.65):
    """Validate the actual byte payload and preserve Excel row references."""
    filename = _display_filename(filename)
    if not isinstance(payload, bytes) or not payload:
        raise IntakeError("没有可读取的文件内容，请重新选择 .xlsx 工作簿。")
    if len(payload) > MAX_UPLOAD:
        raise IntakeError("单份工作簿不能超过 8 MiB，请删减无关内容或拆分文件。")
    if not 0 < pass_rate <= 1 or not 0 < practice_cutoff <= 1:
        raise IntakeError("及格与补练阈值必须大于 0%、不超过 100%。")
    try:
        _verify_xlsx(payload)
        workbook = load_workbook(BytesIO(payload), read_only=True, data_only=False, keep_links=False)
        try:
            sheets = tuple(workbook.sheetnames)
            if "成绩" not in sheets:
                raise IntakeError("找不到「成绩」工作表。请把成绩所在工作表重命名为「成绩」，按模板填写。")
            count = 0
            tables = {}
            for sheet_name, fields in _SCHEMA.items():
                if sheet_name not in sheets:
                    continue
                worksheet = workbook[sheet_name]
                if not hasattr(worksheet, "iter_rows"):
                    raise IntakeError(f"「{sheet_name}」必须是普通数据工作表，不能是图表工作表。")
                tables[sheet_name], observed = _inspect_sheet(worksheet, fields)
                if sheet_name == "成绩":
                    count = observed
        finally:
            workbook.close()
        result = analyze(tables["成绩"], tables.get("小题成绩"), tables.get("知识点映射"),
                         pass_rate, practice_cutoff)
    except IntakeError:
        raise
    except (BadZipFile, ElementTree.ParseError, ValueError, OSError, RuntimeError, TypeError, KeyError,
            IndexError, OverflowError, AttributeError, NotImplementedError, SyntaxError, ZlibError):
        raise IntakeError("工作簿内容无法读取，请按模板检查表头、工作表格式和文件完整性，再另存为 .xlsx。") from None

    return ImportedWorkbook(result, WorkbookSource(filename, len(payload), sheets, datetime.now(timezone.utc), count))
