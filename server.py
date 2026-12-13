"""Local page for uploading workbooks and mapping their columns.

Run: python server.py
Then open http://127.0.0.1:8765/
"""

from __future__ import annotations

import json
import tempfile
from email import message_from_bytes
from email.policy import HTTP
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from inventory_audit import analyse, load_workbooks, preview_workbook, workpaper_name, write_workbook

ROOT = Path(__file__).resolve().parent
PAGE = ROOT / "web" / "index.html"
HOST = "127.0.0.1"
PORT = 8765


def read_parts(content_type: str, body: bytes) -> tuple[list[tuple[str, bytes]], dict]:
    message = message_from_bytes(
        f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("utf-8") + body,
        policy=HTTP,
    )
    files: list[tuple[str, bytes]] = []
    mapping: dict = {}
    for part in message.iter_parts():
        filename = part.get_filename()
        name = part.get_param("name", header="content-disposition")
        payload = part.get_payload(decode=True) or b""
        if filename:
            files.append((Path(filename).name, payload))
        elif name == "map" and payload:
            mapping = json.loads(payload.decode("utf-8"))
    return files, mapping


def save_uploads(files: list[tuple[str, bytes]], directory: Path) -> list[Path]:
    paths = []
    used: dict[str, int] = {}
    for name, payload in files:
        count = used.get(name, 0)
        used[name] = count + 1
        target_name = name if count == 0 else f"{count}-{name}"
        target = directory / target_name
        target.write_bytes(payload)
        paths.append(target)
    return paths


def population_summary(result: dict) -> dict:
    rows = []
    for row in result["populations"]:
        rows.append(
            {
                "name": row[0],
                "received": row[1],
                "not_run": row[2],
                "tested": row[3],
                "flagged": row[4],
                "rate": row[5],
                "note": row[6],
            }
        )
    return {
        "populations": rows,
        "flag_count": len(result["flags"]),
        "flags": result["flags"][:40],
        "other_sheets": [
            {"file": row["file"], "sheet": row["sheet"], "note": row["note"]}
            for row in result["profiles"]
        ],
    }


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args) -> None:
        print(f"{self.address_string()} {format % args}")

    def send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        if self.path not in ("/", "/index.html"):
            self.send_error(404)
            return
        body = PAGE.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self) -> None:
        if self.path not in ("/api/preview", "/api/run"):
            self.send_error(404)
            return
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length)
        try:
            files, mapping = read_parts(self.headers.get("Content-Type", ""), body)
        except Exception as exc:
            self.send_json(400, {"error": f"Could not read the upload: {exc}"})
            return
        if not files:
            self.send_json(400, {"error": "Choose at least one workbook."})
            return
        with tempfile.TemporaryDirectory() as temporary:
            paths = save_uploads(files, Path(temporary))
            try:
                if self.path == "/api/preview":
                    self.send_json(200, {"files": [preview_workbook(path) for path in paths]})
                    return
                result = analyse(load_workbooks(paths, mapping))
            except Exception as exc:
                self.send_json(400, {"error": str(exc)})
                return
            filename = workpaper_name()
            destination = Path(temporary) / filename
            write_workbook(result, destination)
            self.send_json(
                200,
                {
                    "summary": population_summary(result),
                    "workbook_base64": __import__("base64").b64encode(destination.read_bytes()).decode("ascii"),
                    "filename": filename,
                },
            )


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Open http://{HOST}:{PORT}/")
    server.serve_forever()


if __name__ == "__main__":
    main()
