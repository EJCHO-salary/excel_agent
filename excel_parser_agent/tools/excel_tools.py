"""
엑셀 파일 파싱을 위한 도구 함수.

documents/ 디렉토리의 모든 엑셀 파일을 파싱하여 구조화된 마크다운으로 변환한다.
openpyxl(신규 xlsx)과 xlrd(구형 xls/OLE2) 모두 지원.
"""

import datetime
from pathlib import Path

import olefile
import xlrd
from openpyxl import load_workbook

DOCUMENTS_DIR = Path(__file__).parent.parent.parent / "documents"


def _cell_to_str(value) -> str:
    """셀 값을 안전하게 문자열로 변환한다."""
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        return str(value)
    s = str(value)
    # 마크다운 테이블 깨짐 방지
    s = s.replace("|", "\\|").replace("\n", " ").replace("\r", "")
    return s


def _build_md_table(headers: list[str], rows: list[list[str]]) -> str:
    """헤더와 행 데이터로 마크다운 테이블을 생성한다."""
    if not headers:
        return "(빈 시트)\n"

    lines = []
    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
    for row in rows:
        padded = row + [""] * (len(headers) - len(row))
        lines.append("| " + " | ".join(padded[:len(headers)]) + " |")

    return "\n".join(lines) + "\n"


def _xlrd_cell_value(cell, workbook) -> str:
    """xlrd 셀 값을 문자열로 변환한다. 날짜 타입도 처리."""
    if cell.ctype == xlrd.XL_CELL_EMPTY:
        return ""
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            dt_tuple = xlrd.xldate_as_tuple(cell.value, workbook.datemode)
            if dt_tuple[0]:  # 날짜가 있으면
                return f"{dt_tuple[0]:04d}-{dt_tuple[1]:02d}-{dt_tuple[2]:02d}"
            else:  # 시간만
                return f"{dt_tuple[3]:02d}:{dt_tuple[4]:02d}:{dt_tuple[5]:02d}"
        except Exception:
            return str(cell.value)
    if cell.ctype == xlrd.XL_CELL_NUMBER:
        if cell.value == int(cell.value):
            return str(int(cell.value))
        return str(cell.value)
    s = str(cell.value)
    s = s.replace("|", "\\|").replace("\n", " ").replace("\r", "")
    return s


def _parse_with_openpyxl(file_path: Path) -> list[str]:
    """openpyxl로 xlsx 파일을 파싱하여 마크다운 조각 리스트를 반환한다."""
    md_parts = []
    wb = load_workbook(file_path, read_only=True, data_only=True)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_raw = list(ws.iter_rows(values_only=True))

        md_parts.append(f"## {sheet_name}\n")

        if not rows_raw:
            md_parts.append("(빈 시트)\n")
            continue

        headers = [_cell_to_str(h) or f"column_{i}" for i, h in enumerate(rows_raw[0])]
        data_rows = [[_cell_to_str(v) for v in row] for row in rows_raw[1:]]

        md_parts.append(_build_md_table(headers, data_rows))
        md_parts.append(f"\n> 총 {len(data_rows)}행, {len(headers)}열\n")

    wb.close()
    return md_parts


def _parse_with_xlrd(file_path: Path) -> list[str]:
    """xlrd로 구형 xls(OLE2) 파일을 파싱하여 마크다운 조각 리스트를 반환한다."""
    md_parts = []
    wb = xlrd.open_workbook(str(file_path))

    for sheet_name in wb.sheet_names():
        ws = wb.sheet_by_name(sheet_name)

        md_parts.append(f"## {sheet_name}\n")

        if ws.nrows == 0:
            md_parts.append("(빈 시트)\n")
            continue

        # 헤더 (첫 행)
        header_cells = ws.row(0)
        headers = [_xlrd_cell_value(c, wb) or f"column_{i}" for i, c in enumerate(header_cells)]

        # 데이터 행
        data_rows = []
        for row_idx in range(1, ws.nrows):
            row_cells = ws.row(row_idx)
            data_rows.append([_xlrd_cell_value(c, wb) for c in row_cells])

        md_parts.append(_build_md_table(headers, data_rows))
        md_parts.append(f"\n> 총 {len(data_rows)}행, {len(headers)}열\n")

    return md_parts


def load_all_documents() -> dict:
    """documents/ 내 모든 엑셀 파일의 모든 시트를 파싱하여 구조화된 마크다운으로 반환한다."""
    try:
        if not DOCUMENTS_DIR.exists():
            return {"markdown": "", "message": "documents/ 디렉토리가 존재하지 않습니다."}

        excel_files = sorted(
            f for f in DOCUMENTS_DIR.iterdir()
            if f.suffix.lower() in (".xlsx", ".xls") and not f.name.startswith("~")
        )

        if not excel_files:
            return {"markdown": "", "message": "documents/ 디렉토리에 엑셀 파일이 없습니다."}

        md_parts = []

        for file_path in excel_files:
            md_parts.append(f"# {file_path.name}\n")

            # DRM 암호화 감지
            if olefile.isOleFile(str(file_path)):
                ole = olefile.OleFileIO(str(file_path))
                streams = ["/".join(s) for s in ole.listdir()]
                ole.close()
                if any("DRMEncrypted" in s or "EncryptedPackage" in s for s in streams):
                    md_parts.append(
                        "(이 파일은 Microsoft DRM(IRM)으로 암호화되어 있어 파싱할 수 없습니다. "
                        "Excel에서 파일을 열고 IRM 보호를 해제한 후 일반 .xlsx로 다시 저장해 주세요.)\n"
                    )
                    continue

            # openpyxl로 시도 → 실패 시 xlrd로 재시도
            try:
                md_parts.extend(_parse_with_openpyxl(file_path))
            except Exception:
                try:
                    md_parts.extend(_parse_with_xlrd(file_path))
                except Exception as e:
                    md_parts.append(f"(파싱 실패: {e})\n")

        markdown = "\n".join(md_parts)

        return {"markdown": markdown}
    except Exception as e:
        return {"error": str(e)}
