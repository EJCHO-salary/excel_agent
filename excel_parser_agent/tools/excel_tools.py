"""
엑셀 파일 파싱을 위한 도구 함수 모음.

documents/ 디렉토리에 배치된 .xlsx 파일을 읽고, 검색하고, 요약하는 기능을 제공한다.
"""

from pathlib import Path

from openpyxl import load_workbook

DOCUMENTS_DIR = Path(__file__).parent.parent.parent / "documents"


def _validate_filename(file_name: str) -> Path:
    """파일명에 경로 조작이 없는지 검증하고 전체 경로를 반환한다."""
    if ".." in file_name or "/" in file_name or "\\" in file_name:
        raise ValueError(f"허용되지 않는 파일명입니다: {file_name}")
    path = DOCUMENTS_DIR / file_name
    if not path.exists():
        # 사용 가능한 파일 목록도 함께 제공
        available = [
            f.name
            for f in DOCUMENTS_DIR.iterdir()
            if f.suffix.lower() in (".xlsx", ".xls") and not f.name.startswith("~")
        ] if DOCUMENTS_DIR.exists() else []
        raise FileNotFoundError(
            f"파일을 찾을 수 없습니다: {file_name}. 사용 가능한 파일: {available}"
        )
    return path


def list_excel_files() -> dict:
    """documents/ 디렉토리 내 엑셀 파일(.xlsx, .xls) 목록을 반환한다."""
    if not DOCUMENTS_DIR.exists():
        return {"files": [], "message": "documents/ 디렉토리가 존재하지 않습니다."}

    files = [
        f.name
        for f in DOCUMENTS_DIR.iterdir()
        if f.suffix.lower() in (".xlsx", ".xls") and not f.name.startswith("~")
    ]
    return {"files": sorted(files), "count": len(files)}


def get_sheet_names(file_name: str) -> dict:
    """지정된 엑셀 파일의 시트 이름 목록을 반환한다."""
    try:
        path = _validate_filename(file_name)
        wb = load_workbook(path, read_only=True, data_only=True)
        names = wb.sheetnames
        wb.close()
        return {"file": file_name, "sheets": names, "count": len(names)}
    except Exception as e:
        return {"error": str(e)}


def read_excel(
    file_name: str,
    sheet_name: str = "",
    start_row: int = 1,
    end_row: int = 50,
) -> dict:
    """엑셀 시트의 데이터를 읽어 헤더+행 dict 리스트로 반환한다.

    Args:
        file_name: 엑셀 파일명 (documents/ 기준)
        sheet_name: 시트 이름. 비어있으면 첫 번째 시트 사용.
        start_row: 읽기 시작 행 번호 (1-based, 헤더 행 다음부터). 기본값 1.
        end_row: 읽기 종료 행 번호. 기본값 50. 최대 100행까지 한 번에 읽을 수 있다.
    """
    try:
        path = _validate_filename(file_name)
        wb = load_workbook(path, read_only=True, data_only=True)

        if sheet_name:
            if sheet_name not in wb.sheetnames:
                available = wb.sheetnames
                wb.close()
                return {"error": f"시트 '{sheet_name}'을(를) 찾을 수 없습니다. 사용 가능한 시트: {available}"}
            ws = wb[sheet_name]
        else:
            ws = wb.active
            sheet_name = ws.title

        # 최대 100행 제한
        if end_row - start_row + 1 > 100:
            end_row = start_row + 99

        rows = list(ws.iter_rows(values_only=True))
        wb.close()

        if not rows:
            return {"file": file_name, "sheet": sheet_name, "headers": [], "data": [], "total_rows": 0}

        # 첫 행을 헤더로 사용
        headers = [str(h) if h is not None else f"column_{i}" for i, h in enumerate(rows[0])]

        # start_row/end_row는 데이터 행 기준 (헤더 제외)
        data_rows = rows[1:]
        total_data_rows = len(data_rows)

        # 범위 조정 (1-based → 0-based)
        s = max(start_row - 1, 0)
        e = min(end_row, total_data_rows)
        sliced = data_rows[s:e]

        data = []
        for row in sliced:
            record = {}
            for i, val in enumerate(row):
                key = headers[i] if i < len(headers) else f"column_{i}"
                record[key] = val
            data.append(record)

        return {
            "file": file_name,
            "sheet": sheet_name,
            "headers": headers,
            "data": data,
            "total_data_rows": total_data_rows,
            "returned_rows": f"{s + 1}-{e}",
        }
    except Exception as e:
        return {"error": str(e)}


def search_excel(file_name: str, keyword: str) -> dict:
    """엑셀 파일 전체에서 키워드를 검색하여 일치하는 셀 위치와 값을 반환한다.

    Args:
        file_name: 엑셀 파일명 (documents/ 기준)
        keyword: 검색할 키워드 (대소문자 구분 없음)
    """
    try:
        path = _validate_filename(file_name)
        wb = load_workbook(path, read_only=True, data_only=True)
        keyword_lower = keyword.lower()

        results = []
        for ws_name in wb.sheetnames:
            ws = wb[ws_name]
            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                for col_idx, cell in enumerate(row, start=1):
                    if cell is not None and keyword_lower in str(cell).lower():
                        results.append({
                            "sheet": ws_name,
                            "row": row_idx,
                            "column": col_idx,
                            "value": str(cell),
                        })
                # 결과가 너무 많으면 중단
                if len(results) >= 200:
                    break
            if len(results) >= 200:
                break

        wb.close()
        return {
            "file": file_name,
            "keyword": keyword,
            "matches": results,
            "count": len(results),
            "truncated": len(results) >= 200,
        }
    except Exception as e:
        return {"error": str(e)}


def summarize_excel(file_name: str, sheet_name: str = "") -> dict:
    """시트의 요약 정보를 반환한다 (행/열 수, 헤더, 숫자 컬럼 통계).

    Args:
        file_name: 엑셀 파일명 (documents/ 기준)
        sheet_name: 시트 이름. 비어있으면 첫 번째 시트 사용.
    """
    try:
        path = _validate_filename(file_name)
        wb = load_workbook(path, read_only=True, data_only=True)

        if sheet_name:
            if sheet_name not in wb.sheetnames:
                available = wb.sheetnames
                wb.close()
                return {"error": f"시트 '{sheet_name}'을(를) 찾을 수 없습니다. 사용 가능한 시트: {available}"}
            ws = wb[sheet_name]
        else:
            ws = wb.active
            sheet_name = ws.title

        rows = list(ws.iter_rows(values_only=True))
        wb.close()

        if not rows:
            return {"file": file_name, "sheet": sheet_name, "total_rows": 0, "total_columns": 0}

        headers = [str(h) if h is not None else f"column_{i}" for i, h in enumerate(rows[0])]
        data_rows = rows[1:]
        num_cols = len(headers)

        # 숫자 컬럼 통계
        numeric_stats = {}
        for col_idx in range(num_cols):
            values = []
            for row in data_rows:
                if col_idx < len(row) and row[col_idx] is not None:
                    try:
                        values.append(float(row[col_idx]))
                    except (ValueError, TypeError):
                        pass
            if values:
                numeric_stats[headers[col_idx]] = {
                    "count": len(values),
                    "min": min(values),
                    "max": max(values),
                    "sum": round(sum(values), 2),
                    "avg": round(sum(values) / len(values), 2),
                }

        # 샘플 데이터 (처음 3행)
        sample = []
        for row in data_rows[:3]:
            record = {}
            for i, val in enumerate(row):
                key = headers[i] if i < len(headers) else f"column_{i}"
                record[key] = val
            sample.append(record)

        return {
            "file": file_name,
            "sheet": sheet_name,
            "headers": headers,
            "total_data_rows": len(data_rows),
            "total_columns": num_cols,
            "numeric_column_stats": numeric_stats,
            "sample_data": sample,
        }
    except Exception as e:
        return {"error": str(e)}
