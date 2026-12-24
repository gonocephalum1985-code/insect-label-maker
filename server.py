"""Stateless web server for Insect Label Maker (public trial / local-storage edition — zero shared user data)."""

from __future__ import annotations

import base64
import json
import mimetypes
import os
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict

import docx_export
import geo
import label_ledger

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


class LabelTrialHandler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args: Any) -> None:
        print(f"[server] {self.address_string()} - {format % args}", flush=True)

    def _send_json(self, status: int, payload: Dict[str, Any]) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_bytes(self, status: int, data: bytes, content_type: str, filename: str = "") -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        if filename:
            quoted = urllib.parse.quote(filename)
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
        self.end_headers()
        self.wfile.write(data)

    def _read_json(self) -> Dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or 0)
        if length <= 0:
            return {}
        if length > 25 * 1024 * 1024:
            raise ValueError("送信データが大きすぎます（上限25MB）")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/health":
            self._send_json(200, {"ok": True})
            return

        if path == "/api/prefectures":
            prefs = [
                {
                    "ja_full": ja_full,
                    "ja_short": ja_short,
                    "en_excel": en_excel,
                    "en_label": en_label,
                }
                for ja_full, (ja_short, en_excel, en_label) in geo.PREFECTURES.items()
            ]
            self._send_json(200, {"prefectures": prefs})
            return

        # Serve static files
        rel = "index.html" if path in ("/", "") else path.lstrip("/")
        safe = os.path.normpath(rel)
        if safe.startswith("..") or os.path.isabs(safe):
            self._send_json(403, {"error": "Forbidden"})
            return
        full_path = os.path.join(STATIC_DIR, safe)
        if not os.path.isfile(full_path):
            self._send_json(404, {"error": "Not found"})
            return
        mime, _ = mimetypes.guess_type(full_path)
        if full_path.endswith(".js"):
            mime = "application/javascript; charset=utf-8"
        elif full_path.endswith(".css"):
            mime = "text/css; charset=utf-8"
        elif full_path.endswith(".html"):
            mime = "text/html; charset=utf-8"
        elif full_path.endswith(".svg"):
            mime = "image/svg+xml"
        elif full_path.endswith(".json"):
            mime = "application/json; charset=utf-8"
        with open(full_path, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", mime or "application/octet-stream")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/lookup":
                body = self._read_json()
                raw_text = str(body.get("raw_text") or "").strip()
                lat = body.get("lat")
                lon = body.get("lon")
                is_tokyo = bool(body.get("tokyo_datum"))
                custom_readings = body.get("custom_readings")
                if raw_text:
                    c_pair = geo.parse_coordinates(raw_text)
                    if not c_pair:
                        raise ValueError("座標またはGoogleマップURLから緯度・経度を読み取れませんでした")
                    lat, lon = c_pair
                if lat is None or lon is None or str(lat).strip() == "" or str(lon).strip() == "":
                    raise ValueError("緯度・経度を入力してください")
                la_f, lo_f = float(lat), float(lon)
                converted_tokyo = False
                if is_tokyo:
                    la_f, lo_f = geo.tokyo_to_wgs84(la_f, lo_f)
                    converted_tokyo = True
                with geo.scoped_user_readings(custom_readings):
                    info = geo.reverse_geocode_and_elevation(la_f, lo_f)
                if converted_tokyo:
                    info["tokyo_datum_converted"] = True
                    info.setdefault("auto_memo_parts", []).append("旧日本測地系から変換")
                    info.setdefault("warnings", []).insert(
                        0,
                        f"旧日本測地系から世界測地系（WGS84）へ変換しました（変換後: {la_f:.6f}, {lo_f:.6f}）",
                    )
                self._send_json(200, info)
                return

            if path == "/api/romaji":
                body = self._read_json()
                text = str(body.get("text") or "").strip()
                pref_hint = str(body.get("pref_hint") or "").strip()
                custom_readings = body.get("custom_readings")
                with geo.scoped_user_readings(custom_readings):
                    rom = geo.ja_to_hepburn(text, pref_hint=pref_hint)
                self._send_json(200, {"romaji": rom})
                return

            if path == "/api/excel/build":
                body = self._read_json()
                rows = body.get("rows") or []
                filename = str(body.get("filename") or "採集ラベル台帳.xlsx").strip()
                if not filename.lower().endswith(".xlsx"):
                    filename += ".xlsx"
                xlsx_bytes = label_ledger.build_ledger_bytes_from_rows(rows)
                self._send_bytes(200, xlsx_bytes, XLSX_MIME, filename=filename)
                return

            if path == "/api/excel/import":
                body = self._read_json()
                b64 = str(body.get("data_base64") or "").strip()
                if not b64:
                    raise ValueError("Excelファイルが空です")
                raw = base64.b64decode(b64)
                rows = label_ledger.parse_ledger_rows_full(raw)
                self._send_json(200, {"ok": True, "count": len(rows), "rows": rows})
                return

            if path == "/api/docx/sheet":
                body = self._read_json()
                items = body.get("items") or []
                if not items:
                    raise ValueError("印刷するラベルが1枚も選択されていません")
                filename = str(body.get("filename") or "まとめ印刷ラベル.docx").strip()
                if not filename.lower().endswith(".docx"):
                    filename += ".docx"
                docx_items = []
                for it in items:
                    lbl = it.get("label") or {}
                    copies = max(1, min(108, int(it.get("copies") or 1)))
                    docx_items.append({**lbl, "copies": copies})
                raw = docx_export.build_label_docx(docx_items, cols=9, font_size_pt=3.5)
                self._send_bytes(200, raw, DOCX_MIME, filename=filename)
                return

            self._send_json(404, {"error": f"Unknown endpoint: {path}"})
        except ValueError as e:
            self._send_json(400, {"error": str(e)})
        except Exception as e:
            self._send_json(500, {"error": f"エラーが発生しました: {e}"})


def run_server(host: str = "127.0.0.1", port: int = 8766) -> None:
    httpd = ThreadingHTTPServer((host, port), LabelTrialHandler)
    print(f"Insect Label Maker running at http://{host}:{port}/", flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down.", flush=True)
    finally:
        httpd.server_close()


if __name__ == "__main__":
    h = os.environ.get("HOST", "0.0.0.0" if os.environ.get("PORT") else "127.0.0.1")
    p = int(os.environ.get("PORT", "8766"))
    run_server(host=h, port=p)
