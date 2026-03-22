from __future__ import annotations

import json
import subprocess
import sys
from datetime import datetime
from http import HTTPStatus
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = get_base_dir()
WEB_DIR = BASE_DIR / "web"
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATES_DIR = BASE_DIR / "templates"
SCRIPT_PATH = BASE_DIR / "generate_ppt_from_sheet.ps1"
HOST = "127.0.0.1"
PORT = 8765


def make_output_path(raw_name: str) -> Path:
    cleaned = raw_name.strip()
    if not cleaned:
        cleaned = f"pamphlet_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
    if not cleaned.lower().endswith(".pptx"):
        cleaned += ".pptx"
    safe_name = "".join(ch for ch in cleaned if ch not in '<>:"/\\|?*').strip()
    if not safe_name:
        safe_name = f"pamphlet_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
    return OUTPUT_DIR / safe_name


def list_templates() -> list[dict[str, str]]:
    if not TEMPLATES_DIR.exists():
        return []

    return [
        {
            "id": path.name,
            "name": path.stem.replace("_", " "),
        }
        for path in sorted(TEMPLATES_DIR.glob("*.pptx"))
    ]


def resolve_template_path(template_id: str) -> Path:
    template_name = Path(template_id).name
    if not template_name or template_name != template_id:
        raise ValueError("テンプレートの指定が不正です。")

    template_root = TEMPLATES_DIR.resolve()
    template_path = (template_root / template_name).resolve()
    try:
        template_path.relative_to(template_root)
    except ValueError as exc:
        raise ValueError("テンプレートの指定が不正です。") from exc

    if not template_path.exists() or template_path.suffix.lower() != ".pptx":
        raise FileNotFoundError("選択されたテンプレートが見つかりません。")

    return template_path


def run_generation(sheet: str, category: str, output_name: str, template_id: str) -> dict:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = make_output_path(output_name)
    template_path = resolve_template_path(template_id)

    command = [
        "powershell",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(SCRIPT_PATH),
        "-Sheet",
        sheet,
        "-OutputPath",
        str(output_path),
        "-Category",
        category,
        "-TemplatePath",
        str(template_path),
    ]

    completed = subprocess.run(
        command,
        cwd=str(BASE_DIR),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )

    if completed.returncode != 0:
        stderr = (completed.stderr or "").strip()
        stdout = (completed.stdout or "").strip()
        raise RuntimeError(stderr or stdout or "Generation failed.")

    return {
        "output_path": str(output_path),
        "stdout": (completed.stdout or "").strip(),
    }


class AppHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(WEB_DIR), **kwargs)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/templates":
            self.respond_json({"templates": list_templates()})
            return
        super().do_GET()

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path != "/api/generate":
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(content_length)
            payload = json.loads(body.decode("utf-8"))

            sheet = str(payload.get("sheet", "")).strip()
            category = str(payload.get("category", "")).strip()
            output_name = str(payload.get("output_name", "")).strip()
            template_id = str(payload.get("template", "")).strip()

            if not sheet:
                self.respond_json({"error": "シート URL またはシート ID を入力してください。"}, HTTPStatus.BAD_REQUEST)
                return

            if not category:
                self.respond_json({"error": "カテゴリを選択してください。"}, HTTPStatus.BAD_REQUEST)
                return

            if not template_id:
                self.respond_json({"error": "テンプレートを選択してください。"}, HTTPStatus.BAD_REQUEST)
                return

            result = run_generation(sheet, category, output_name, template_id)
            self.respond_json(
                {
                    "ok": True,
                    "message": "PowerPoint を生成しました。",
                    "output_path": result["output_path"],
                    "stdout": result["stdout"],
                }
            )
        except json.JSONDecodeError:
            self.respond_json({"error": "リクエスト本文の JSON が不正です。"}, HTTPStatus.BAD_REQUEST)
        except Exception as exc:  # noqa: BLE001
            self.respond_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def respond_json(self, payload: dict, status: HTTPStatus = HTTPStatus.OK) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args) -> None:
        sys.stdout.write("%s - - [%s] %s\n" % (self.address_string(), self.log_date_time_string(), format % args))


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((HOST, PORT), AppHandler)
    print(f"Server running at http://{HOST}:{PORT}")
    print("Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
