# -*- coding: utf-8 -*-
"""
시약 주문 도우미 (웹 화면)

실행:  python app.py   → 브라우저가 자동으로 열립니다 (http://127.0.0.1:8765)
이 화면은 내 컴퓨터 안에서만 열리고, 자료는 밖으로 나가지 않습니다.
"""
import os
import socket
import threading
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory, Response

import core

PORT = int(os.environ.get("PORT", "8765"))
app = Flask(__name__, static_folder="static")


@app.get("/")
def index():
    # 파일 응답을 다시 변형하면 Flask / Werkzeug 조합에 따라 500 오류가 날 수 있음.
    # 직접 파일을 읽어 명시적 HTML 응답으로 반환한다.
    path = Path(app.static_folder) / "index.html"
    if not path.is_file():
        return Response(
            "<h2>웹 화면 파일(static/index.html)을 찾을 수 없습니다.</h2>"
            "<p>기존 프로젝트의 static 폴더를 app.py와 같은 위치에 두세요.</p>",
            status=404, content_type="text/html; charset=utf-8")
    html = path.read_text(encoding="utf-8-sig")
    script = '<script src="/receipt-panel.js" defer></script>'
    if script not in html:
        if "</body>" in html:
            html = html.replace("</body>", script + "\n</body>", 1)
        else:
            html += "\n" + script
    return Response(html, content_type="text/html; charset=utf-8",
                    headers={"Cache-Control": "no-store"})


@app.get("/receipt-panel.js")
def receipt_panel_script():
    from pathlib import Path
    return send_from_directory(str(Path(__file__).resolve().parent), "receipt_panel.js", mimetype="application/javascript")


@app.get("/api/receipts")
def receipts():
    try:
        return jsonify(rows=core.receipt_records())
    except Exception as e:
        return jsonify(error=str(e)), 500


@app.post("/api/receipt")
def receipt_update():
    data = request.get_json(silent=True) or {}
    if not isinstance(data.get("row"), int) or isinstance(data.get("row"), bool) or not isinstance(data.get("received"), bool):
        return jsonify(error="수령 정보가 올바르지 않습니다."), 400
    try:
        return jsonify(core.update_receipt(data["row"], data.get("code", ""), data["received"]))
    except ValueError as e:
        return jsonify(error=str(e)), 400
    except Exception as e:
        core.log("receipt_update_error", str(e))
        return jsonify(error=f"엑셀 수정 실패: {e}"), 500


@app.get("/api/status")
def status():
    core.load_data()
    return jsonify(workbook=core.WB_PATH.name, items=len(core.ITEMS), suppliers=len(core.SUPPLIERS),
                   ai=core.ai_status(), model=core.MODEL, user=core.SETTINGS.get("이름", ""),
                   team=core.SETTINGS.get("소속 (메일 서명)", ""))


@app.post("/api/parse")
def parse():
    text = (request.json or {}).get("text", "").strip()
    if not text:
        return jsonify(lines=[])
    core.log("user", text)
    return jsonify(lines=core.parse_request(text))


@app.get("/api/items")
def items():
    return jsonify(items=core.browse(request.args.get("q", "")))


@app.get("/api/recent")
def recent():
    return jsonify(rows=core.recent_orders())


@app.post("/api/order")
def order():
    cart = (request.json or {}).get("cart", [])
    if not cart:
        return jsonify(error="담은 품목이 없습니다."), 400
    try:
        return jsonify(core.make_orders(cart))
    except Exception as e:
        core.log("order_error", str(e))
        return jsonify(error=str(e)), 400


@app.post("/api/open-folder")
def open_folder():
    try:
        os.startfile(str(core.request_folder()))      # Windows 탐색기로 요청서 폴더 열기
        return jsonify(ok=True)
    except Exception as e:
        return jsonify(ok=False, error=str(e))


def choose_port(preferred):
    # 남아 있는 이전 서버와 충돌하지 않도록 빈 포트를 선택한다.
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            try:
                sock.bind(("127.0.0.1", port))
            except OSError:
                continue
            return port
    raise OSError("사용 가능한 포트가 없습니다. 기존 AI 프로그램을 종료해 주세요.")


if __name__ == "__main__":
    core.load_data()
    port = choose_port(PORT)
    url = f"http://127.0.0.1:{port}"
    print(f"시약 주문 도우미를 엽니다: {url}", flush=True)
    if port != PORT:
        print(f"이전 서버가 {PORT}번 포트를 사용 중이라 {port}번으로 실행합니다.", flush=True)
    print("끝내려면 이 창을 닫거나 Ctrl+C를 누르세요.", flush=True)
    threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False)
