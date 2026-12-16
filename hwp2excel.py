"""
HWP 표 → Excel 변환기
한글 파일(.hwp/.hwpx)의 표를 엑셀 시트로 변환 (시트마다 표 1개)
"""

import sys
import os
import re
import queue
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


NOISE_LINE = re.compile(r"^\s*(자료출처|출처|주\s*[:：)]|※|＊|\*|\(단위|단위\s*[:：])")
NUMBERED_TITLE = re.compile(r"^\s*\d+([-‑–—.]\d+)*\s*[.．]")


def pick_table_title(preceding):
    """표 앞 문단들에서 표 제목을 고른다. 마땅한 게 없으면 None.

    통계 문서 관례상 표 바로 위는 "자료출처：…" 같은 주석이고 그 위가
    "1-1-3. 병역준비역 등 자원 현황" 형태로 번호가 붙은 제목이다.
    그래서 주석 줄을 걷어낸 뒤 번호 붙은 줄을 우선 고르고,
    없으면 표에서 가장 가까운 줄을 쓴다.
    """
    lines = [t for t in preceding if t and not NOISE_LINE.match(t)]
    for line in reversed(lines):
        if NUMBERED_TITLE.match(line):
            return line
    return lines[-1] if lines else None


def resource_path(name):
    """번들(onefile) 안이든 소스 폴더든 같은 이름으로 파일을 찾는다."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def make_merge(row, col, row_span, col_span, row_count, col_count):
    """셀 주소 + 병합 개수 → 엑셀 병합 범위 (r0, c0, r1, c1) 0-based 포함.

    병합이 아니거나 표 범위를 벗어나면 None.
    """
    r1 = min(row + max(row_span, 1) - 1, row_count - 1)
    c1 = min(col + max(col_span, 1) - 1, col_count - 1)
    if r1 <= row and c1 <= col:
        return None
    return (row, col, r1, c1)


def format_note(number, cell_text, note_text):
    """표 아래에 적을 각주 한 줄 — '3) 전사순직: 부ㆍ모 또는 …'."""
    label = " ".join(cell_text.split())
    text = " ".join(note_text.split())
    return f"{number}) {label}: {text}" if label else f"{number}) {text}"


def drop_header_tables(tables):
    """머리말·꼬리말 속 장식용 표를 빼고 표 번호를 다시 매긴다."""
    kept = [tbl for tbl in tables if not tbl["in_header"]]
    for i, tbl in enumerate(kept, start=1):
        tbl["index"] = i
    return kept


# <hp:t> 안에 끼어드는 요소 중 글자 역할을 하는 것. 형광펜 표시 등은 글자가 없다.
HWPX_INLINE_TEXT = {"lineBreak": "\n", "tab": " ", "fwSpace": " ", "nbSpace": " "}


def read_hwpx_text(node, notes=None):
    """문단(또는 그 일부)의 글자를 순서대로 잇는다.

    각주·미주 본문은 빼서 notes에 (번호, 글자)로 담고, 머리말·꼬리말은 건너뛴다.
    """
    parts = []
    for child in node:
        tag = child.tag.rpartition("}")[2]
        if tag == "t":
            parts.append(child.text or "")
            for inline in child:
                parts.append(
                    HWPX_INLINE_TEXT.get(inline.tag.rpartition("}")[2], ""))
                parts.append(inline.tail or "")
        elif tag in ("footNote", "endNote"):
            if notes is not None:
                notes.append((
                    child.get("number", "주"),
                    " ".join(read_hwpx_text(p)
                             for p in child.findall("{*}subList/{*}p")),
                ))
        elif tag not in ("header", "footer"):
            parts.append(read_hwpx_text(child, notes))
    return "".join(parts)


def extract_tables_via_hwpx(hwpx_path, keep_header_tables=False):
    """
    HWPX(ZIP+XML)에서 표를 직접 파싱. 한글 설치 불필요.
    셀 병합은 좌상단 셀에 값이 들어가고 나머지는 빈 칸이며,
    병합 범위는 merges에, 셀에 달린 각주는 notes에 따로 담는다.
    머리말·꼬리말 속 표는 keep_header_tables일 때만 남긴다.
    """
    import re
    import zipfile
    import xml.etree.ElementTree as ET

    NS = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"

    tables = []
    table_index = 0

    with zipfile.ZipFile(hwpx_path) as zf:
        section_names = sorted(
            (n for n in zf.namelist()
             if re.fullmatch(r"Contents/section\d+\.xml", n)),
            key=lambda n: int(re.search(r"\d+", n).group()),
        )
        if not section_names:
            raise ValueError("올바른 HWPX 파일이 아닙니다.")

        for name in section_names:
            root = ET.fromstring(zf.read(name))
            # 본문 문단을 순서대로 훑으면서 표 앞 문단을 제목 후보로 모은다.
            # 표를 품은 문단의 텍스트는 셀 내용이라 후보에서 뺀다.
            recent = []
            for para in root.findall(f"{NS}p"):
                para_tables = para.findall(f".//{NS}tbl")
                header_tables = {
                    tbl for tag in ("header", "footer")
                    for box in para.iter(f"{NS}{tag}")
                    for tbl in box.iter(f"{NS}tbl")
                }
                title = pick_table_title(recent[-4:])
                if len(header_tables) == len(para_tables):
                    # 본문 표가 없는 문단 — 다음 표의 제목 후보
                    text = read_hwpx_text(para).strip()
                    if text:
                        recent.append(text)
                for tbl in para_tables:
                    row_count = int(tbl.get("rowCnt", "0"))
                    col_count = int(tbl.get("colCnt", "0"))
                    if row_count <= 0 or col_count <= 0:
                        continue

                    grid = [["" for _ in range(col_count)]
                            for _ in range(row_count)]
                    merges = []
                    notes = []
                    for tr_idx, tr in enumerate(tbl.findall(f"{NS}tr")):
                        for tc_idx, tc in enumerate(tr.findall(f"{NS}tc")):
                            addr = tc.find(f"{NS}cellAddr")
                            if addr is not None:
                                r = int(addr.get("rowAddr", tr_idx))
                                c = int(addr.get("colAddr", tc_idx))
                            else:
                                r, c = tr_idx, tc_idx
                            cell_notes = []
                            paras = [
                                read_hwpx_text(p, cell_notes)
                                for p in tc.findall(f"{NS}subList/{NS}p")
                            ]
                            text = "\n".join(paras).strip()
                            if not (0 <= r < row_count and 0 <= c < col_count):
                                continue
                            grid[r][c] = text
                            notes.extend(format_note(number, text, note)
                                         for number, note in cell_notes)
                            span = tc.find(f"{NS}cellSpan")
                            if span is not None:
                                merge = make_merge(
                                    r, c,
                                    int(span.get("rowSpan", "1")),
                                    int(span.get("colSpan", "1")),
                                    row_count, col_count,
                                )
                                if merge:
                                    merges.append(merge)

                    table_index += 1
                    tables.append({
                        "index": table_index,
                        "rows": grid,
                        "row_count": row_count,
                        "col_count": col_count,
                        "merges": merges,
                        "title": title,
                        "notes": notes,
                        "in_header": tbl in header_tables,
                    })

    return tables if keep_header_tables else drop_header_tables(tables)


def extract_tables_via_com(hwp_path):
    """한글 프로그램 COM 자동화로 표 추출 (가장 정확)

    한글로 임시 HWPX를 저장한 뒤 XML을 파싱한다. 셀 순회 방식과 달리
    병합 정보(rowSpan/colSpan)가 그대로 남는다. 표가 시작하는 쪽 번호도
    같은 세션에서 함께 읽어 각 표의 page에 넣는다. 저장이 실패하면
    셀 순회 방식으로 되돌아간다.
    """
    import shutil
    import tempfile
    import win32com.client
    import pythoncom

    tmp_dir = tempfile.mkdtemp()
    tmp_path = os.path.join(tmp_dir, "converted.hwpx")
    try:
        pythoncom.CoInitialize()
        hwp = None
        saved = False
        pages = []
        try:
            hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
            if not hwp.Open(hwp_path, "", "forceopen:true"):
                raise RuntimeError(
                    "한글에서 파일을 열지 못했습니다.\n"
                    "파일 형식을 확인하거나 직접 파싱 방식을 사용해보세요.")

            # KeyIndicator: (성공, 총구역, 현재구역, 쪽, 단, 줄, 칸, ...)
            ctrl = hwp.HeadCtrl
            while ctrl is not None:
                if ctrl.CtrlID == "tbl":
                    hwp.SetPosBySet(ctrl.GetAnchorPos(0))
                    pages.append(int(hwp.KeyIndicator()[3]))
                ctrl = ctrl.Next

            try:
                saved = bool(hwp.SaveAs(tmp_path, "HWPX", ""))
            except Exception:
                saved = False
        finally:
            if hwp:
                try:
                    hwp.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

        if saved and os.path.exists(tmp_path):
            # 한글은 머리말 표도 함께 세므로, 쪽 번호를 짝지은 뒤에 뺀다
            tables = extract_tables_via_hwpx(tmp_path, keep_header_tables=True)
            # 두 방식 모두 문서 순서라 개수가 같을 때만 짝지어 믿는다
            if len(pages) == len(tables):
                for tbl, page in zip(tables, pages):
                    tbl["page"] = page
            return drop_header_tables(tables)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return extract_tables_via_com_walk(hwp_path)


def extract_tables_via_com_walk(hwp_path):
    """한글 COM으로 셀을 하나씩 순회해 표 추출 (병합 정보 없음).

    HWPX 저장이 안 되는 환경을 위한 대비책.
    """
    import re
    import win32com.client
    import pythoncom

    def get_selected_text(hwp):
        # 선택 영역 텍스트를 스캔 방식으로 읽기 (클립보드 미사용)
        hwp.InitScan(0, 0xFF)  # 0xFF = 선택 영역만 스캔
        parts = []
        while True:
            state, text = hwp.GetText()
            if state in (0, 1):
                break
            parts.append(text)
        hwp.ReleaseScan()
        return "".join(parts).strip()

    def get_cell_addr(hwp):
        # KeyIndicator 마지막 요소가 "(A1)..." 형태의 셀 주소
        indicator = hwp.KeyIndicator()[-1]
        m = re.match(r"\(([A-Z]+)(\d+)\)", str(indicator))
        if not m:
            return None
        col = 0
        for ch in m.group(1):
            col = col * 26 + (ord(ch) - ord("A") + 1)
        return int(m.group(2)), col  # (row, col) 1-based

    pythoncom.CoInitialize()
    hwp = None
    tables = []
    try:
        hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
        hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        # 포맷 ""(자동 감지): hwp/hwpx 모두 확장자에 맞춰 연다
        if not hwp.Open(hwp_path, "", "forceopen:true"):
            raise RuntimeError(
                "한글에서 파일을 열지 못했습니다.\n"
                "파일 형식을 확인하거나 직접 파싱 방식을 사용해보세요.")

        hwp.SetPos(0, 0, 0)
        ctrl = hwp.HeadCtrl

        table_index = 0
        while ctrl is not None:
            if ctrl.CtrlID == "tbl":
                table_index += 1

                # 표 첫 셀로 진입한 뒤 셀을 차례로 순회하며 텍스트 수집
                hwp.SetPosBySet(ctrl.GetAnchorPos(0))
                hwp.FindCtrl()
                hwp.HAction.Run("ShapeObjTableSelCell")

                cells = {}  # (row, col) -> text, 1-based
                while True:
                    addr = get_cell_addr(hwp)
                    hwp.HAction.Run("TableCellBlock")
                    text = get_selected_text(hwp)
                    if addr:
                        cells[addr] = text
                    pos = hwp.GetPos()
                    hwp.HAction.Run("TableRightCell")
                    if hwp.GetPos() == pos:
                        break  # 마지막 셀
                hwp.HAction.Run("Cancel")

                if not cells:
                    ctrl = ctrl.Next
                    continue

                row_count = max(r for r, _ in cells)
                col_count = max(c for _, c in cells)
                rows_data = [
                    [cells.get((r, c), "") for c in range(1, col_count + 1)]
                    for r in range(1, row_count + 1)
                ]

                tables.append({
                    "index": table_index,
                    "rows": rows_data,
                    "row_count": row_count,
                    "col_count": col_count,
                    "merges": [],
                })
            ctrl = ctrl.Next
    finally:
        if hwp:
            try:
                hwp.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return tables


def extract_tables_via_olefile(hwp_path):
    """
    HWP 바이너리(OLE)에서 표 레코드를 직접 파싱.
    제한: 셀 병합/복잡한 서식은 단순화될 수 있음.
    """
    import olefile
    import zlib
    import struct

    # HWP 5.0 스펙: HWPTAG_BEGIN(16) + 오프셋
    TAG_PARA_TEXT = 67    # HWPTAG_PARA_TEXT
    TAG_CTRL_HEADER = 71  # HWPTAG_CTRL_HEADER (앞 4바이트가 뒤집힌 컨트롤 ID)
    TAG_LIST_HEADER = 72  # HWPTAG_LIST_HEADER (셀마다 1개)
    TAG_TABLE = 77        # HWPTAG_TABLE
    NOTE_IDS = (b"fn  ", b"en  ")
    HEADER_IDS = (b"head", b"foot")

    def iter_records(data):
        i = 0
        while i + 4 <= len(data):
            header = struct.unpack_from("<I", data, i)[0]
            tag_id = header & 0x3FF
            level = (header >> 10) & 0x3FF
            size = (header >> 20) & 0xFFF
            i += 4
            if size == 0xFFF:
                if i + 4 > len(data):
                    return
                size = struct.unpack_from("<I", data, i)[0]
                i += 4
            payload = data[i:i + size]
            i += size
            yield tag_id, level, payload

    def read_section(raw):
        try:
            return zlib.decompress(raw, -15)
        except Exception:
            return raw

    if not olefile.isOleFile(hwp_path):
        raise ValueError("올바른 HWP 파일이 아닙니다.")

    ole = olefile.OleFileIO(hwp_path)
    tables = []
    table_index = 0

    def decode_para_text(payload):
        # PARA_TEXT는 UTF-16LE. 코드 < 32는 컨트롤 문자로,
        # 줄바꿈(10, 13)을 뺀 1~23은 부가정보까지 8워드를 차지한다.
        WIDE = set(range(1, 24)) - {10, 13}
        # 탭, 묶음 빈칸, 고정폭 빈칸
        TEXT = {9: " ", 30: " ", 31: " "}
        chars = []
        i = 0
        n = len(payload) // 2
        while i < n:
            code = struct.unpack_from("<H", payload, i * 2)[0]
            if code < 32:
                if code in (10, 13):
                    chars.append("\n")
                else:
                    chars.append(TEXT.get(code, ""))
                i += 8 if code in WIDE else 1
                continue
            chars.append(chr(code))
            i += 1
        return "".join(chars).strip()

    def emit_table(cell_map, merges, row_count, col_count, title, notes):
        # cell_map: (row, col) -> text. 병합 셀은 좌상단만 채워진다.
        nonlocal table_index
        if row_count <= 0 or col_count <= 0 or not cell_map:
            return
        table_index += 1
        tables.append({
            "index": table_index,
            "rows": [
                [cell_map.get((r, c), "") for c in range(col_count)]
                for r in range(row_count)
            ],
            "row_count": row_count,
            "col_count": col_count,
            "merges": list(merges),
            "title": title,
            "notes": notes,
        })

    section_num = 0
    while True:
        stream_name = f"BodyText/Section{section_num}"
        if not ole.exists(stream_name):
            break
        data = read_section(ole.openstream(stream_name).read())

        # 상태 머신: TABLE 레코드가 표를 열고, 같은 레벨의 LIST_HEADER가
        # 셀 시작(페이로드 오프셋 8/10에 열/행 주소), 그보다 깊은
        # PARA_TEXT가 셀 내용. 레벨이 표보다 얕아지면 표 범위를 벗어난 것.
        in_table = False
        table_level = 0
        cur_addr = None   # 현재 열린 셀의 (row, col)
        cell_texts = []
        cell_map = {}
        merges = []
        row_count = 0
        col_count = 0
        recent = []       # 표 밖 본문 문단 — 제목 후보
        title = None      # 지금 열려 있는 표의 제목
        notes = []        # 지금 열려 있는 표의 각주
        cell_notes = []   # 현재 열린 셀의 각주 [번호, 글자]
        aside = None      # 지금 지나는 각주·머리말 컨트롤의 (ID, 레벨)

        def close_cell():
            nonlocal cur_addr
            if cur_addr is not None:
                text = "\n".join(cell_texts).strip()
                cell_map[cur_addr] = text
                notes.extend(format_note(number, text, note)
                             for number, note in cell_notes)
                cur_addr = None
            cell_texts.clear()
            cell_notes.clear()

        for tag_id, level, payload in iter_records(data):
            if in_table and level < table_level:
                # 표 범위 밖으로 나옴 — 표 확정
                close_cell()
                emit_table(cell_map, merges, row_count, col_count, title,
                           notes)
                in_table = False

            # 각주·미주·머리말·꼬리말 안의 레코드는 본문과 섞지 않는다
            if aside and level > aside[1]:
                if aside[0] in NOTE_IDS and tag_id == TAG_PARA_TEXT \
                        and cur_addr is not None:
                    cell_notes[-1][1] += " " + decode_para_text(payload)
                continue
            aside = None
            if tag_id == TAG_CTRL_HEADER:
                ctrl_id = payload[3::-1]
                if ctrl_id in NOTE_IDS or ctrl_id in HEADER_IDS:
                    aside = (ctrl_id, level)
                    if ctrl_id in NOTE_IDS:
                        number = struct.unpack_from("<H", payload, 4)[0]
                        cell_notes.append([number, ""])
                    continue

            if tag_id == TAG_TABLE and (not in_table or level <= table_level):
                # 새 표 시작 — 표 레코드: 속성 UINT32 + 행 UINT16 + 열 UINT16
                if len(payload) >= 8:
                    close_cell()
                    if in_table:
                        emit_table(cell_map, merges, row_count, col_count,
                                   title, notes)
                    row_count = struct.unpack_from("<H", payload, 4)[0]
                    col_count = struct.unpack_from("<H", payload, 6)[0]
                    in_table = True
                    table_level = level
                    cell_map = {}
                    merges = []
                    notes = []
                    title = pick_table_title(recent[-4:])
                continue

            if not in_table:
                if tag_id == TAG_PARA_TEXT:
                    try:
                        text = decode_para_text(payload)
                    except Exception:
                        text = ""
                    if text:
                        recent.append(text)
                continue

            if tag_id == TAG_LIST_HEADER and level == table_level:
                close_cell()
                if len(payload) >= 12:
                    col = struct.unpack_from("<H", payload, 8)[0]
                    row = struct.unpack_from("<H", payload, 10)[0]
                    if row < row_count and col < col_count:
                        cur_addr = (row, col)
                        # 오프셋 12/14: 열/행 병합 개수
                        if len(payload) >= 16:
                            col_span, row_span = struct.unpack_from(
                                "<HH", payload, 12)
                            merge = make_merge(row, col, row_span, col_span,
                                               row_count, col_count)
                            if merge:
                                merges.append(merge)
            elif tag_id == TAG_PARA_TEXT and cur_addr is not None \
                    and level > table_level:
                try:
                    cell_texts.append(decode_para_text(payload))
                except Exception:
                    pass

        # 스트림 끝에서 열린 표 마무리
        if in_table:
            close_cell()
            emit_table(cell_map, merges, row_count, col_count, title, notes)

        section_num += 1

    ole.close()
    return tables


def convert_cell_value(text):
    """숫자로 보이는 텍스트는 숫자로 변환 (SUM 등 수식이 동작하도록).

    "4,991" → 4991, "18.6" → 18.6, "18.6%" → 0.186(+퍼센트 서식).
    단위가 붙은 값("6,666명")이나 복합 텍스트는 그대로 둔다.
    0으로 시작하는 번호("007")와 엑셀이 정확히 담지 못하는 16자리 이상
    숫자도 바뀌면 안 되므로 글자로 둔다.
    반환: (값, 숫자서식 또는 None)
    """
    import re

    t = text.strip()
    m = re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?", t)
    if m:
        num = t.replace(",", "")
        if re.match(r"[+-]?0\d", num) or sum(ch.isdigit() for ch in num) > 15:
            return text, None
        return (float(num) if "." in num else int(num)), None
    m = re.fullmatch(r"([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)%", t)
    if m:
        num = m.group(1).replace(",", "")
        return float(num) / 100, "0.0%"
    return text, None


def filter_tables_by_page(tables, first_page, last_page):
    """지정한 쪽 범위에서 시작하는 표만 남긴다.

    두 쪽에 걸친 표는 시작하는 쪽으로 친다. 표 번호(index)는 원본 그대로
    두므로 25~27쪽만 뽑아도 시트 이름은 표009, 표010, …이 된다.
    """
    if any("page" not in tbl for tbl in tables):
        raise ValueError(
            "쪽 번호를 확인하지 못했습니다.\n"
            "'변환할 페이지'를 전체로 두고 다시 시도해주세요.")
    return [tbl for tbl in tables if first_page <= tbl["page"] <= last_page]


SHEET_NAME_LIMIT = 31                       # 엑셀 시트 이름 최대 길이
INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]+")


def make_sheet_name(tbl, used):
    """'25_병역준비역 등 자원 현황' 형태의 시트 이름.

    앞머리는 쪽 번호, 모르면(직접 파싱 등) 표 번호. 제목을 못 찾으면
    예전처럼 '표001'만 쓴다. 엑셀 제약(31자, 금지문자 []:*?/\\, 중복 불가)에
    맞춰 다듬고, used에 이미 있는 이름이면 뒤에 번호를 붙인다.
    """
    number = f"표{tbl['index']:03d}"
    title = INVALID_SHEET_CHARS.sub(" ", tbl.get("title") or "")
    title = re.sub(r"\s+", " ", title).strip(" '")

    if not title:
        base = number
    else:
        page = tbl.get("page")
        base = f"{page if page else number}_{title}"
    if len(base) > SHEET_NAME_LIMIT:
        base = base[:SHEET_NAME_LIMIT - 1].rstrip() + "…"

    name = base
    n = 2
    while name.lower() in used:
        suffix = f"_{n}"
        name = base[:SHEET_NAME_LIMIT - len(suffix)].rstrip() + suffix
        n += 1
    used.add(name.lower())
    return name


def tables_to_excel(tables, output_path, progress_cb=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill(
        start_color="DCE6F1", end_color="DCE6F1", fill_type="solid"
    )

    used_names = set()
    for i, tbl in enumerate(tables):
        ws = wb.create_sheet(title=make_sheet_name(tbl, used_names))
        merges = tbl.get("merges", [])

        # 첫 행 셀이 아래로 병합된 만큼이 제목 행 묶음.
        # 표 전체를 덮으면 제목 줄이 아니라 레이아웃용 병합이므로 첫 행만.
        header_rows = 1
        for r0, _, r1, _ in merges:
            if r0 == 0:
                header_rows = max(header_rows, r1 + 1)
        if header_rows >= tbl["row_count"]:
            header_rows = 1

        for r_idx, row in enumerate(tbl["rows"], start=1):
            for c_idx, cell_val in enumerate(row, start=1):
                value, num_format = convert_cell_value(cell_val)
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                if cell.data_type == "f":
                    # openpyxl은 "="로 시작하는 문자열을 수식으로 저장한다.
                    # 한글 표의 글자는 수식이 아니므로 문자열로 고정한다.
                    cell.data_type = "s"
                if num_format:
                    cell.number_format = num_format
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="center")

        # 병합 적용 — 겹치는 범위는 엑셀이 깨지므로 건너뛴다
        occupied = set()
        for r0, c0, r1, c1 in merges:
            area = [(r, c)
                    for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)]
            if any(a in occupied for a in area):
                continue
            occupied.update(area)
            ws.merge_cells(start_row=r0 + 1, start_column=c0 + 1,
                           end_row=r1 + 1, end_column=c1 + 1)

        # 제목 행 서식은 병합 뒤에 입힌다 — 병합에 가려진 셀도 함께
        for r in range(1, header_rows + 1):
            for c in range(1, tbl["col_count"] + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = Font(bold=True)
                cell.fill = header_fill
                cell.alignment = Alignment(
                    wrap_text=True, vertical="center", horizontal="center"
                )

        # 가로 병합된 셀의 긴 글자는 열 너비 계산에서 뺀다
        spanning = {(r0 + 1, c0 + 1) for r0, c0, _, c1 in merges if c1 > c0}
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for c in col:
                if (c.row, c.column) in spanning:
                    continue
                try:
                    max_len = max(max_len, len(str(c.value or "")))
                except Exception:
                    pass
            ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

        # 각주는 한 줄 띄우고 표 아래에 — 열 너비를 정한 뒤라 영향이 없다
        for i, note in enumerate(tbl.get("notes", [])):
            cell = ws.cell(row=tbl["row_count"] + 2 + i, column=1, value=note)
            cell.data_type = "s"  # "="로 시작해도 수식이 되지 않게

        if progress_cb:
            progress_cb(i + 1, len(tables))

    wb.save(output_path)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("HWP 표 → Excel 변환기")
        self.geometry("520x440")
        self.resizable(False, False)
        self.configure(bg="#f5f5f5")
        try:
            self.iconbitmap(resource_path("icon.ico"))
        except tk.TclError:
            pass  # 아이콘 파일이 없어도 프로그램은 떠야 한다

        self._build_ui()

    def _build_ui(self):
        pad = dict(padx=20, pady=8)

        tk.Label(
            self, text="HWP 표 → Excel 변환기",
            font=("맑은 고딕", 16, "bold"), bg="#f5f5f5", fg="#1a3a5c",
        ).pack(pady=(24, 4))

        tk.Label(
            self, text="한글 파일의 표를 엑셀 시트별로 변환합니다",
            font=("맑은 고딕", 10), bg="#f5f5f5", fg="#666",
        ).pack(pady=(0, 16))

        frm1 = tk.Frame(self, bg="#f5f5f5")
        frm1.pack(fill="x", **pad)
        tk.Label(frm1, text="HWP 파일:", font=("맑은 고딕", 10),
                 bg="#f5f5f5", width=13, anchor="w").pack(side="left")
        self.hwp_var = tk.StringVar()
        tk.Entry(frm1, textvariable=self.hwp_var, width=33,
                 font=("맑은 고딕", 10)).pack(side="left", padx=(4, 6))
        tk.Button(frm1, text="찾아보기", command=self._browse_hwp,
                  font=("맑은 고딕", 9)).pack(side="left")

        frm2 = tk.Frame(self, bg="#f5f5f5")
        frm2.pack(fill="x", **pad)
        tk.Label(frm2, text="저장 위치:", font=("맑은 고딕", 10),
                 bg="#f5f5f5", width=13, anchor="w").pack(side="left")
        self.out_var = tk.StringVar()
        tk.Entry(frm2, textvariable=self.out_var, width=33,
                 font=("맑은 고딕", 10)).pack(side="left", padx=(4, 6))
        tk.Button(frm2, text="찾아보기", command=self._browse_out,
                  font=("맑은 고딕", 9)).pack(side="left")

        frm3 = tk.Frame(self, bg="#f5f5f5")
        frm3.pack(fill="x", **pad)
        tk.Label(frm3, text="파싱 방식:", font=("맑은 고딕", 10),
                 bg="#f5f5f5", width=13, anchor="w").pack(side="left")
        self.method_var = tk.StringVar(value="com")
        tk.Radiobutton(frm3, text="한글 프로그램 연동 (권장)",
                       variable=self.method_var, value="com",
                       bg="#f5f5f5", font=("맑은 고딕", 10),
                       command=self._sync_page_inputs).pack(side="left")
        tk.Radiobutton(frm3, text="직접 파싱 (한글 미설치)",
                       variable=self.method_var, value="ole",
                       bg="#f5f5f5", font=("맑은 고딕", 10),
                       command=self._sync_page_inputs).pack(side="left", padx=(12, 0))

        frm4 = tk.Frame(self, bg="#f5f5f5")
        frm4.pack(fill="x", **pad)
        tk.Label(frm4, text="변환할 페이지:", font=("맑은 고딕", 10),
                 bg="#f5f5f5", width=13, anchor="w").pack(side="left")
        self.page_mode_var = tk.StringVar(value="all")
        self.rb_all = tk.Radiobutton(
            frm4, text="전체", variable=self.page_mode_var, value="all",
            bg="#f5f5f5", font=("맑은 고딕", 10),
            command=self._sync_page_inputs)
        self.rb_all.pack(side="left")
        self.rb_range = tk.Radiobutton(
            frm4, text="", variable=self.page_mode_var, value="range",
            bg="#f5f5f5", command=self._sync_page_inputs)
        self.rb_range.pack(side="left", padx=(10, 0))
        self.first_var = tk.StringVar()
        self.last_var = tk.StringVar()
        self.first_entry = tk.Entry(frm4, textvariable=self.first_var, width=5,
                                    font=("맑은 고딕", 10), justify="center")
        self.first_entry.pack(side="left")
        tk.Label(frm4, text="~", font=("맑은 고딕", 10),
                 bg="#f5f5f5").pack(side="left", padx=4)
        self.last_entry = tk.Entry(frm4, textvariable=self.last_var, width=5,
                                   font=("맑은 고딕", 10), justify="center")
        self.last_entry.pack(side="left")
        self.page_hint = tk.Label(frm4, text="", font=("맑은 고딕", 8),
                                  bg="#f5f5f5", fg="#a3552d")
        self.page_hint.pack(side="left", padx=(6, 0))
        self._sync_page_inputs()

        self.progress = ttk.Progressbar(self, length=460, mode="determinate")
        self.progress.pack(**pad)

        self.status_var = tk.StringVar(value="파일을 선택해주세요.")
        tk.Label(self, textvariable=self.status_var,
                 font=("맑은 고딕", 9), bg="#f5f5f5", fg="#555").pack()

        self.btn = tk.Button(
            self, text="변환 시작", command=self._start,
            font=("맑은 고딕", 12, "bold"),
            bg="#1a3a5c", fg="white",
            width=16, height=2, relief="flat", cursor="hand2",
        )
        self.btn.pack(pady=20)

    def _sync_page_inputs(self):
        """쪽 지정은 한글 연동에서만 가능 — 방식에 따라 켜고 끈다."""
        supported = self.method_var.get() == "com"
        state = "normal" if supported else "disabled"
        self.rb_all.config(state=state)
        self.rb_range.config(state=state)
        entry_state = ("normal"
                       if supported and self.page_mode_var.get() == "range"
                       else "disabled")
        self.first_entry.config(state=entry_state)
        self.last_entry.config(state=entry_state)
        self.page_hint.config(text="" if supported else "한글 연동 전용")

    def _page_range(self):
        """(시작, 끝) 또는 전체면 None. 입력이 잘못되면 ValueError."""
        if self.method_var.get() != "com" or self.page_mode_var.get() != "range":
            return None
        try:
            first = int(self.first_var.get().strip())
            last = int(self.last_var.get().strip())
        except ValueError:
            raise ValueError("페이지는 숫자로 입력해주세요.")
        if first < 1 or last < 1:
            raise ValueError("페이지는 1쪽부터 지정할 수 있습니다.")
        if first > last:
            raise ValueError("시작 페이지가 끝 페이지보다 큽니다.")
        return first, last

    def _browse_hwp(self):
        path = filedialog.askopenfilename(
            title="HWP 파일 선택",
            filetypes=[("한글 파일", "*.hwp *.hwpx"), ("모든 파일", "*.*")],
        )
        if path:
            self.hwp_var.set(path)
            base = os.path.splitext(path)[0]
            self.out_var.set(base + "_표변환.xlsx")

    def _browse_out(self):
        path = filedialog.asksaveasfilename(
            title="저장 위치",
            defaultextension=".xlsx",
            filetypes=[("Excel 파일", "*.xlsx")],
        )
        if path:
            self.out_var.set(path)

    def _start(self):
        hwp = self.hwp_var.get().strip()
        out = self.out_var.get().strip()

        if not hwp:
            messagebox.showwarning("알림", "HWP 파일을 선택해주세요.")
            return
        if not os.path.exists(hwp):
            messagebox.showerror("오류", "선택한 파일이 존재하지 않습니다.")
            return
        if not out:
            messagebox.showwarning("알림", "저장 위치를 지정해주세요.")
            return
        try:
            page_range = self._page_range()
        except ValueError as e:
            messagebox.showwarning("알림", str(e))
            return

        self.btn.config(state="disabled")
        self.progress["value"] = 0
        self.status_var.set("변환 중...")

        # Tk는 스레드에 안전하지 않다. 작업 스레드는 화면을 직접 건드리지
        # 않고, 메인 스레드에서 실행할 함수를 큐에 넣기만 한다.
        method = self.method_var.get()
        events = queue.Queue()
        ui = events.put

        def finish():
            self.btn.config(state="normal")
            self.progress["value"] = 0

        def run():
            try:
                ui(lambda: self.status_var.set("표 추출 중..."))

                ext = os.path.splitext(hwp)[1].lower()
                if ext == ".hwpx" and page_range is None:
                    # HWPX는 ZIP+XML 포맷 — 직접 파싱이 가장 정확하고
                    # 한글 설치도 필요 없다. 쪽 번호가 필요할 때만 한글을 거친다.
                    tables = extract_tables_via_hwpx(hwp)
                elif method == "com":
                    tables = extract_tables_via_com(hwp)
                else:
                    tables = extract_tables_via_olefile(hwp)

                if not tables:
                    ui(lambda: messagebox.showwarning(
                        "알림", "표를 찾을 수 없습니다.\n파싱 방식을 바꿔 시도해보세요."))
                    return

                if page_range:
                    first, last = page_range
                    tables = filter_tables_by_page(tables, first, last)
                    if not tables:
                        ui(lambda: messagebox.showwarning(
                            "알림", f"{first}~{last}쪽에는 표가 없습니다."))
                        return

                count = len(tables)

                def start_writing():
                    self.status_var.set(f"표 {count}개 발견. 엑셀 생성 중...")
                    self.progress["maximum"] = count
                ui(start_writing)

                def on_progress(done, total):
                    def show():
                        self.progress["value"] = done
                        self.status_var.set(f"변환 중... {done}/{total}")
                    ui(show)

                tables_to_excel(tables, out, progress_cb=on_progress)

                def done():
                    messagebox.showinfo(
                        "완료",
                        f"변환 완료!\n\n표 {count}개 → {count}개 시트\n\n저장 위치:\n{out}")
                    self.status_var.set(f"완료! 표 {count}개 변환됨")
                ui(done)
            except Exception as e:
                msg = str(e)

                def failed():
                    messagebox.showerror("오류", f"변환 실패:\n{msg}")
                    self.status_var.set("오류 발생")
                ui(failed)
            finally:
                ui(finish)
                ui(None)  # 끝 표시 — 큐 폴링 중단

        threading.Thread(target=run, daemon=True).start()
        self._drain(events)

    def _drain(self, events):
        """작업 스레드가 넣은 함수를 메인 스레드에서 실행한다."""
        while True:
            try:
                fn = events.get_nowait()
            except queue.Empty:
                break
            if fn is None:
                return
            fn()
        self.after(50, self._drain, events)


if __name__ == "__main__":
    app = App()
    app.mainloop()
