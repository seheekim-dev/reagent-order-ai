# -*- coding: utf-8 -*-
"""
시약 주문 도우미 - 핵심 기능 (화면과 분리)

- 품목·업체·설정은 같은 폴더의 '시약주문...' 엑셀에서 읽습니다.
- AI(Ollama)는 문장 속 시약 이름을 영어로 바꾸는 일만 합니다. 품목·수량·업체 정보는 코드가 엑셀과 문장에서 직접 가져옵니다.
- 메일은 보내지 않고 Outlook 초안만 띄웁니다.
"""
import datetime
import json
import os
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

try:
    import ollama
except ImportError:          # Ollama가 없어도 한국어 별칭 검색으로 동작
    ollama = None

MODEL = os.environ.get("AGENT_MODEL", "qwen2.5:3b")
BASE = Path(__file__).resolve().parent
LOG_PATH = BASE / "agent_log.txt"


def find_workbook():
    """같은 폴더에서 [품목목록]·[업체목록]·[설정] 시트가 있는 엑셀을 찾음 (파일 이름은 상관없음, '시약주문'으로 시작하면 먼저 봄)."""
    files = [p for p in BASE.iterdir()
             if p.suffix.lower() in (".xlsm", ".xlsx") and not p.name.startswith("~$")]
    files.sort(key=lambda p: (not p.name.startswith("시약주문"), p.suffix.lower() != ".xlsm", p.name))
    for p in files:
        try:
            wb = openpyxl.load_workbook(p, read_only=True)
            names = set(wb.sheetnames)
            wb.close()
        except Exception:
            continue
        if {"품목목록", "업체목록", "설정"} <= names:
            return p
    return None


def workbook_help():
    found = [p.name for p in BASE.iterdir() if p.suffix.lower() in (".xlsm", ".xlsx")]
    msg = (f"엑셀 파일을 찾지 못했습니다.\n- 찾은 폴더: {BASE}\n"
           "- [품목목록], [업체목록], [설정] 시트가 있는 시연본 엑셀(.xlsm)을 app.py와 같은 폴더에 넣어 주세요.")
    if found:
        msg += "\n- 이 폴더에 있는 엑셀: " + ", ".join(found) + " (위 세 시트가 없는 파일입니다)"
    return msg


WB_PATH = find_workbook()


def log(event, detail):
    stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(f"[{stamp}] {event}: {json.dumps(detail, ensure_ascii=False, default=str)}\n")


SETTINGS, SUPPLIERS, ITEMS = {}, {}, []


def load_data():
    """엑셀에서 설정·업체·품목을 다시 읽음 (엑셀을 고친 뒤 새로고침하면 반영)."""
    global SETTINGS, SUPPLIERS, ITEMS
    if WB_PATH is None:
        raise FileNotFoundError(workbook_help())
    wb = openpyxl.load_workbook(WB_PATH, data_only=True, read_only=True)
    settings = {}
    for row in wb["설정"].iter_rows(min_row=2, max_col=2, values_only=True):
        if row[0]:
            settings[str(row[0]).strip()] = "" if row[1] is None else str(row[1]).strip()
    suppliers = {}
    for row in wb["업체목록"].iter_rows(min_row=2, max_col=4, values_only=True):
        if row[0] and row[1]:          # 코드와 업체명이 있는 줄만 (안내 문구 줄 제외)
            suppliers[row[0]] = {"name": row[1], "contact": row[2], "email": row[3] or ""}
    items = []
    for row in wb["품목목록"].iter_rows(min_row=2, min_col=2, max_col=7, values_only=True):
        if row[0]:
            code, sup, cat, name, size, unit = row
            items.append({"material_code": str(code), "supplier_code": sup, "catalogue_no": cat,
                          "name": name, "size": str(size), "unit": unit or "ea"})
    wb.close()
    SETTINGS, SUPPLIERS, ITEMS = settings, suppliers, items


def item_view(it):
    """화면에 보낼 품목 정보 (공급사 이름 포함)."""
    sup = SUPPLIERS.get(it["supplier_code"], {})
    return {**it, "supplier": sup.get("name", it["supplier_code"]), "has_email": bool(sup.get("email"))}


# 한국어로 말해도 찾을 수 있도록 자주 쓰는 이름을 영어로 연결
KO_ALIAS = {
    "아세토니트릴": "acetonitrile", "메탄올": "methanol", "에탄올": "ethanol", "이소프로필": "isopropyl",
    "아이소프로필": "isopropyl", "아세톤": "acetone", "헥산": "hexane", "에틸아세테이트": "ethyl acetate",
    "디클로로메탄": "dichloromethane", "테트라하이드로퓨란": "tetrahydrofuran", "디엠에스오": "dmso",
    "디메틸설폭사이드": "dmso", "디엠에프": "dmf", "포름산": "formic acid", "개미산": "formic acid",
    "아세트산": "acetic acid", "초산": "acetic acid", "트리플루오로아세트산": "trifluoroacetic",
    "염산": "hydrochloric", "수산화나트륨": "sodium hydroxide", "염화나트륨": "sodium chloride",
    "소금": "sodium chloride", "염화칼륨": "potassium chloride", "인산나트륨": "sodium phosphate",
    "암모늄아세테이트": "ammonium acetate", "암모늄포메이트": "ammonium formate", "트리스": "tris",
    "헤페스": "hepes", "에디티에이": "edta", "글라이신": "glycine", "글리신": "glycine", "포도당": "glucose",
    "글루코스": "glucose", "수크로스": "sucrose", "설탕": "sucrose", "황산마그네슘": "magnesium sulfate",
    "염화칼슘": "calcium chloride", "트윈": "tween", "폴리소르베이트": "polysorbate", "에스디에스": "sds",
    "소혈청알부민": "bsa", "피비에스": "pbs", "증류수": "water", "물": "water", "실리카": "silica",
    "실린지필터": "syringe filter", "주사기필터": "syringe filter", "바이알": "vial", "캡": "cap",
    "피펫팁": "pipette tip", "팁": "pipette tip", "코니컬": "conical tube", "튜브": "tube",
    "장갑": "gloves", "니트릴": "nitrile",
}


def to_english(text: str) -> str:
    """한국어 시약 이름을 영어로 바꿈 (긴 이름부터 바꿔서 '피펫팁'이 '팁'보다 먼저 처리되게)."""
    t = text.lower()
    for ko in sorted(KO_ALIAS, key=len, reverse=True):
        t = t.replace(ko, " " + KO_ALIAS[ko] + " ")
    return t


STOP_WORDS = {"hplc", "grade", "with", "absolute", "pellets", "glacial", "base", "salt"}


def name_tokens(name: str) -> set:
    words = re.findall(r"[a-z]+", name.lower())
    return {w for w in words if len(w) >= 3 and w not in STOP_WORDS}


def size_key(text: str) -> str:
    """'1 L', '1L', '1리터' → '1l' 처럼 용량 표기를 하나로 맞춤."""
    t = text.lower().replace(" ", "").replace("리터", "l").replace("밀리", "m").replace("킬로", "k")
    m = re.search(r"(\d+(?:\.\d+)?)(ml|l|kg|g)(?![a-z])", t)
    return f"{m.group(1)}{m.group(2)}" if m else ""


# ---------------- 품목 찾기 (AI가 아니라 코드가 엑셀 목록에서 찾음) ----------------
def search_items(user_text: str, ai_query: str = "") -> list:
    """엑셀 품목목록에서 이름이 가장 많이 겹치는 품목을 찾고, 용량을 말했으면 용량으로 한 번 더 거름."""
    q = f"{to_english(user_text)} {ai_query.lower()}"
    best, found = 0, []
    for it in ITEMS:
        score = sum(1 for w in name_tokens(it["name"]) if re.search(rf"(?<![a-z]){w}(?![a-z])", q))
        if score > best:
            best, found = score, [it]
        elif score == best and score > 0:
            found.append(it)
    want = size_key(user_text) or size_key(ai_query)
    if want:
        sized = [it for it in found if size_key(it["size"]) == want]
        if sized:
            found = sized
    log("search_items", {"user_text": user_text, "ai_query": ai_query,
                         "found": [it["material_code"] for it in found]})
    return found


# ---------------- 수량 찾기 ----------------
KO_NUM = {"한": 1, "하나": 1, "두": 2, "둘": 2, "세": 3, "셋": 3, "석": 3, "네": 4, "넷": 4, "다섯": 5,
          "여섯": 6, "일곱": 7, "여덟": 8, "아홉": 9, "열": 10}
COUNTERS = r"(개|병|통|박스|팩|봉|ea|box|bottle)"


def find_quantity(text: str):
    t = text.lower()
    m = re.search(rf"(\d+)\s*{COUNTERS}", t)
    if m:
        return int(m.group(1))
    m = re.search(rf"({'|'.join(sorted(KO_NUM, key=len, reverse=True))})\s*{COUNTERS}", t)
    if m:
        return KO_NUM[m.group(1)]
    m = re.search(r"(?<![가-힣])(하나|둘|셋|넷|다섯|여섯|일곱|여덟|아홉)(?![가-힣])", t)
    if m:
        return KO_NUM[m.group(1)]
    return None




# ---------------- 문장 → 품목별로 나누기 ----------------
FILLER = r"(주문\s*(해\s*줘|해\s*주세요|할래|하고\s*싶어|좀|해)?|부탁(해|합니다|드려요)?|해\s*줘|좀|그리고|요|!|\?|~|\.)"


def split_request(text):
    """'아세톤 1L 2병이랑 메탄올 4L 3병 주문해줘' → ['아세톤 1L 2병', '메탄올 4L 3병']"""
    parts = re.split(r"\s*(?:,|/|\+|그리고|이랑|랑|하고|및|\s와\s|\s과\s)\s*", text)
    out = []
    for p in parts:
        p = re.sub(FILLER, " ", p).strip()
        if p:
            out.append(p)
    return out


def ai_names(segments):
    """AI는 각 조각의 시약 이름만 영어로 바꿈. 실패하면 빈 값 (한국어 별칭 검색으로 계속 진행)."""
    if ollama is None or not segments:
        return [""] * len(segments)
    prompt = ("각 줄은 연구실 시약 주문 문장의 조각이다. 각 줄의 시약 이름을 영어로 바꾸고, 용량(1L, 500mL 등)이 있으면 붙인다. "
              "개수(병, 개)는 빼고, 시약이 아니면 빈 문자열. JSON만 출력: {\"names\": [...]} (줄 수와 같은 길이)")
    try:
        resp = ollama.chat(model=MODEL, format="json", options={"temperature": 0}, keep_alive="30m",
                           messages=[{"role": "system", "content": prompt},
                                     {"role": "user", "content": "\n".join(segments)}])
        names = json.loads(resp["message"]["content"]).get("names", [])
        names = [str(n or "") for n in names][:len(segments)]
        return names + [""] * (len(segments) - len(names))
    except Exception as e:
        log("ai_error", str(e))
        return [""] * len(segments)


def ai_status():
    if ollama is None:
        return False
    try:
        ollama.chat(model=MODEL, messages=[{"role": "user", "content": "hi"}],
                    options={"num_predict": 1}, keep_alive="30m")
        return True
    except Exception:
        return False


def parse_request(text):
    """문장을 품목별로 나눠 후보와 수량을 돌려줌. 수량은 AI가 아니라 문장에서 코드가 직접 읽음."""
    segments = split_request(text)
    names = ai_names(segments)
    lines = []
    for seg, en in zip(segments, names):
        found = search_items(seg, en)
        lines.append({"text": seg, "quantity": find_quantity(seg),
                      "candidates": [item_view(it) for it in found]})
    log("parse_request", {"text": text, "lines": [(l["text"], l["quantity"], len(l["candidates"])) for l in lines]})
    return lines


def browse(q=""):
    q = q.strip().lower()
    res = []
    for it in ITEMS:
        hay = f"{it['name']} {it['size']} {it['catalogue_no']} {it['material_code']} " \
              f"{SUPPLIERS.get(it['supplier_code'], {}).get('name', '')}".lower()
        if not q or q in hay or (to_english(q).strip() and to_english(q).strip() in hay):
            res.append(item_view(it))
    return res


# ---------------- 요청서 / 메일 / 내역서 ----------------
HEADERS = ["Material Code", "공급사", "Catalogue No.", "품목명", "규격/Model", "수량", "단위",
           "G/L Account", "cost/fund", "납기희망", "구매요청자", "수령자"]


def build_row(item, qty):
    sup = SUPPLIERS[item["supplier_code"]]
    s = SETTINGS
    return [item["material_code"], sup["name"], item["catalogue_no"], item["name"], item["size"], qty,
            s.get("단위", "ea"), s.get("G/L Account", ""), s.get("cost/fund", ""), s.get("납기희망", ""),
            s.get("구매요청자", ""), s.get("수령자", "")]


def request_folder():
    folder = WB_PATH.parent / "요청서"
    folder.mkdir(exist_ok=True)
    return folder


def save_request_file(rows, supplier_name, today):
    base = f"단가 구매 요청서_{supplier_name}_{today:%y%m%d}_{SETTINGS.get('이름', '')}"
    path, n = request_folder() / f"{base}.xlsx", 1
    while path.exists():
        n += 1
        path = request_folder() / f"{base} ({n}).xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "단가구매요청서"
    thin = Side(style="thin", color="999999")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["A1"] = "주문일자"
    ws["A1"].font = Font(name="Arial", bold=True, size=10)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["B1"] = today
    ws["B1"].number_format = "yyyy-mm-dd"
    ws["B1"].font = Font(name="Arial", bold=True, color="0000FF", size=10)
    ws["B1"].alignment = Alignment(horizontal="left")
    for j, h in enumerate(HEADERS, 1):
        c = ws.cell(2, j, h)
        c.font = Font(name="Arial", bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="FFFF00")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="center")
            c.border = box
    for col, w in zip("ABCDEFGHIJKL", [15, 14, 14, 30, 11, 7, 7, 12, 11, 10, 11, 9]):
        ws.column_dimensions[col].width = w
    wb.save(path)
    return path


def html_body(rows):
    font = "font-family:Malgun Gothic,맑은 고딕;font-size:11pt;"
    th = f"<th style='border:1px solid #999;background:#FFFF00;padding:4px 8px;{font}'>"
    td = f"<td style='border:1px solid #999;padding:4px 8px;text-align:center;{font}'>"
    head = "".join(f"{th}{h}</th>" for h in HEADERS)
    data = "".join("<tr>" + "".join(f"{td}{v}</td>" for v in row) + "</tr>" for row in rows)
    return (f"<div style='{font}'>안녕하십니까,<br>{SETTINGS.get('소속 (메일 서명)', '')}의 "
            f"{SETTINGS.get('이름', '')}입니다.<br><br>하기와 같이 시약에 대한 단가 구매 요청 드립니다.<br><br>"
            f"<table style='border-collapse:collapse;{font}'><tr>{head}</tr>{data}</table><br>"
            f"확인하시어, 납기 가능 일자를 회신 주시면 감사드리겠습니다.<br><br>감사합니다.<br>"
            f"{SETTINGS.get('이름', '')} 드림</div>")


def show_outlook_draft(to_addr, subject, body, attach):
    import win32com.client
    ol = win32com.client.Dispatch("Outlook.Application")
    mail = ol.CreateItem(0)
    mail.To = to_addr
    cc = ";".join(SETTINGS[f"참조자 {i}"] for i in range(1, 9) if SETTINGS.get(f"참조자 {i}"))
    if cc:
        mail.CC = cc
    mail.Subject = subject
    mail.HTMLBody = body
    mail.Attachments.Add(str(attach))
    mail.Display()                       # 보내지 않고 초안만 띄움
    try:
        mail.GetInspector.Activate()
    except Exception:
        pass


def append_to_ledger(rows, today):
    """엑셀 프로그램으로 내역서에 기록 (매크로·버튼 보존)."""
    import win32com.client
    xl = win32com.client.Dispatch("Excel.Application")
    wb, opened_here = None, False
    for w in xl.Workbooks:
        if Path(w.FullName).resolve() == WB_PATH.resolve():
            wb = w
            break
    if wb is None:
        wb, opened_here = xl.Workbooks.Open(str(WB_PATH)), True
    ws = wb.Worksheets("단가구매내역서")
    for row in rows:
        r = max(ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1, 4)
        ws.Cells(r, 1).Value = today.strftime("%Y-%m-%d")
        ws.Cells(r, 1).NumberFormat = "yyyy-mm-dd"
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 1).Font.Color = 0xFF0000
        for j, v in enumerate(row, 2):
            ws.Cells(r, j).Value = v
        rng = ws.Range(ws.Cells(r, 1), ws.Cells(r, 14))
        rng.Borders.LineStyle = 1
        rng.HorizontalAlignment = -4108
    wb.Save()
    if opened_here:
        wb.Close(SaveChanges=False)


def make_orders(cart):
    """cart: [{material_code, qty}] → 공급사별 요청서·초안·내역서. 메일은 보내지 않음."""
    by_code = {it["material_code"]: it for it in ITEMS}
    groups = {}
    for c in cart:
        it = by_code.get(str(c.get("material_code")))
        qty = int(c.get("qty") or 0)
        if it is None or not 1 <= qty <= 100:
            raise ValueError(f"잘못된 품목이나 수량이 있습니다: {c}")
        groups.setdefault(it["supplier_code"], []).append(build_row(it, qty))

    today = datetime.date.today()
    subject = f"{today:%y%m%d}{SETTINGS.get('메일 제목 뒤 문구', '_구매 요청 드립니다')}"
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception:
        pass
    results = []
    for code, rows in groups.items():
        sup = SUPPLIERS[code]
        r = {"supplier": sup["name"], "email": sup.get("email", ""), "count": len(rows)}
        path = save_request_file(rows, sup["name"], today)
        r["file"] = path.name
        try:
            show_outlook_draft(sup.get("email", ""), subject, html_body(rows), path)
            r["outlook"] = "ok"
        except Exception as e:
            r["outlook"] = f"Outlook 초안을 띄우지 못했습니다 ({e.__class__.__name__})"
        try:
            append_to_ledger(rows, today)
            r["ledger"] = "ok"
        except Exception as e:
            r["ledger"] = f"내역서에 기록하지 못했습니다 ({e.__class__.__name__})"
        results.append(r)
    log("make_orders", results)
    return {"subject": subject, "folder": str(request_folder()), "results": results}


def recent_orders(limit=15):
    wb = openpyxl.load_workbook(WB_PATH, data_only=True, read_only=True)
    rows = []
    for row in wb["단가구매내역서"].iter_rows(min_row=4, max_col=14, values_only=True):
        if row[0] or row[4]:
            d = row[0]
            if isinstance(d, (datetime.date, datetime.datetime)):
                d = d.strftime("%Y-%m-%d")
            rows.append({"date": d or "", "supplier": row[2] or "", "name": row[4] or "", "size": row[5] or "",
                         "qty": row[6] or "", "received": row[13] or ""})
    wb.close()
    return list(reversed(rows))[:limit]


# ---------------- 수령 관리: 단가구매내역서 N열(14) ----------------
def receipt_records(limit=250):
    """엑셀 원본에서 현재 수령 상태 조회. 행 번호는 엑셀 실제 행 번호."""
    if WB_PATH is None:
        raise FileNotFoundError(workbook_help())
    wb = openpyxl.load_workbook(WB_PATH, data_only=True, read_only=True)
    try:
        ws = wb["단가구매내역서"]
        records = []
        for n, values in enumerate(ws.iter_rows(min_row=4, max_col=14, values_only=True), start=4):
            if not values[1] or not values[4]:
                continue
            date = values[0]
            if isinstance(date, (datetime.date, datetime.datetime)):
                date = date.strftime("%Y-%m-%d")
            records.append({
                "row": n,
                "date": str(date or ""),
                "code": str(values[1] or ""),
                "supplier": str(values[2] or ""),
                "name": str(values[4] or ""),
                "size": str(values[5] or ""),
                "qty": values[6] if isinstance(values[6], (int, float, str)) else str(values[6] or ""),
                "received": str(values[13] or "").strip().upper() == "O",
            })
        return list(reversed(records))[:limit]
    finally:
        wb.close()


def update_receipt(row_number, material_code, received):
    """동일 품목 코드 검증 후 Excel COM으로 수령여부(N열)만 수정.

    Excel 프로그램을 통하므로 매크로 및 버튼을 보존하고 이미 열린 통합문서에도 대응.
    """
    if not isinstance(row_number, int) or isinstance(row_number, bool) or row_number < 4:
        raise ValueError("올바르지 않은 주문 행입니다.")
    if not isinstance(received, bool):
        raise ValueError("수령 상태가 올바르지 않습니다.")
    if not material_code or not isinstance(material_code, str):
        raise ValueError("품목 코드가 필요합니다.")

    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    xl = None
    wb = None
    opened_here = False
    try:
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            xl = win32com.client.DispatchEx("Excel.Application")
        for w in xl.Workbooks:
            if Path(w.FullName).resolve() == WB_PATH.resolve():
                wb = w
                break
        if wb is None:
            wb = xl.Workbooks.Open(str(WB_PATH))
            opened_here = True
        if wb.ReadOnly:
            raise PermissionError("엑셀 파일이 읽기 전용입니다. 편집 가능한 상태로 열어 주세요.")
        ws = wb.Worksheets("단가구매내역서")
        current_code = str(ws.Cells(row_number, 2).Value or "").strip()
        if current_code != material_code.strip():
            raise ValueError("주문 목록이 변경되었습니다. 새로고침 후 다시 시도해 주세요.")
        existing = str(ws.Cells(row_number, 14).Value or "").strip().upper()
        if existing not in ("", "O"):
            raise ValueError("현재 수령여부에 다른 값이 있습니다. 엑셀을 확인해 주세요.")
        ws.Cells(row_number, 14).Value = "O" if received else None
        wb.Save()
        log("receipt_update", {"row": row_number, "code": material_code, "received": received})
        return {"row": row_number, "code": material_code, "received": received}
    finally:
        if opened_here and wb is not None:
            wb.Close(SaveChanges=False)
        pythoncom.CoUninitialize()
