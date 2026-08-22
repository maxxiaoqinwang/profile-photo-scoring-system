from __future__ import annotations

import json
import mimetypes
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

from .config import IMAGE_DIR, MANIFEST_PATH, OUTPUT_DIR, PROGRESS_PATH, SOURCE_WORKBOOK, WEB_DIR
from .excel_io import build_manifest, create_template_bytes, export_scores
from .state import create_progress, load_progress, save_progress, set_score


def clamp_index(index: int, total: int) -> int:
    if total <= 0:
        return 0
    return max(0, min(index, total - 1))


def export_filename(scored: int, total: int, timestamp: str | None = None) -> str:
    stamp = timestamp or datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"scored-progress-{scored}-of-{total}-{stamp}.xlsx"


def template_filename() -> str:
    return "profile-photo-scoring-template.xlsx"


def parse_score_payload(payload: dict) -> tuple[str, int, int]:
    record_id = payload.get("record_id")
    score = payload.get("score")
    current_index = payload.get("current_index")
    if not isinstance(record_id, str) or not record_id:
        raise ValueError("record_id is required")
    if not isinstance(score, int) or score < 1 or score > 10:
        raise ValueError("score must be an integer from 1 to 10")
    if not isinstance(current_index, int):
        raise ValueError("current_index is required")
    return record_id, score, current_index


def load_manifest() -> list[dict]:
    if MANIFEST_PATH.exists():
        return json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    manifest = build_manifest(SOURCE_WORKBOOK, IMAGE_DIR)
    MANIFEST_PATH.parent.mkdir(parents=True, exist_ok=True)
    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def first_unscored_index(progress: dict) -> int:
    scores = progress.get("scores", {})
    for index, record_id in enumerate(progress.get("random_order", [])):
        if record_id not in scores:
            return index
    return clamp_index(progress.get("current_index", 0), len(progress.get("random_order", [])))


def ensure_progress(manifest: list[dict]) -> dict:
    record_ids = {record["record_id"] for record in manifest}
    if PROGRESS_PATH.exists():
        progress = load_progress(PROGRESS_PATH)
        if set(progress.get("random_order", [])) == record_ids:
            progress["current_index"] = first_unscored_index(progress)
            save_progress(progress, PROGRESS_PATH)
            return progress

    progress = create_progress(manifest)
    for record in manifest:
        initial_score = record.get("initial_score")
        if isinstance(initial_score, int) and 1 <= initial_score <= 10:
            progress["scores"][record["record_id"]] = initial_score
    progress["current_index"] = first_unscored_index(progress)
    save_progress(progress, PROGRESS_PATH)
    return progress


def session_payload() -> dict:
    manifest = load_manifest()
    progress = ensure_progress(manifest)
    records = []
    for record in manifest:
        image_path = Path(record["image_file"])
        records.append({**record, "image_url": f"/images/{image_path.name}"})
    total = len(records)
    scored = len(progress.get("scores", {}))
    return {
        "records": records,
        "progress": progress,
        "total": total,
        "scored": scored,
        "remaining": max(total - scored, 0),
    }


class ScoringHandler(BaseHTTPRequestHandler):
    server_version = "ProfileScoring/1.0"

    def do_GET(self) -> None:
        path = urlparse(self.path).path
        try:
            if path == "/":
                self._send_file(WEB_DIR / "index.html")
            elif path == "/static/styles.css":
                self._send_file(WEB_DIR / "styles.css")
            elif path == "/static/app.js":
                self._send_file(WEB_DIR / "app.js")
            elif path.startswith("/images/"):
                filename = Path(unquote(path.removeprefix("/images/"))).name
                self._send_file(IMAGE_DIR / filename)
            elif path == "/api/session":
                self._send_json(session_payload())
            elif path == "/api/template":
                self._send_download(
                    create_template_bytes(),
                    template_filename(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            else:
                self._send_json({"error": "not found"}, status=404)
        except Exception as exc:
            self._send_json({"error": str(exc)}, status=500)

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        try:
            if path == "/api/score":
                self._handle_score()
            elif path == "/api/current-index":
                self._handle_current_index()
            elif path == "/api/export":
                self._handle_export()
            else:
                self._send_json({"error": "not found"}, status=404)
        except ValueError as exc:
            self._send_json({"error": str(exc)}, status=400)
        except Exception as exc:
            self._send_json({"error": str(exc)}, status=500)

    def log_message(self, format: str, *args) -> None:
        return

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length == 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def _handle_score(self) -> None:
        record_id, score, current_index = parse_score_payload(self._read_json())
        manifest = load_manifest()
        valid_ids = {record["record_id"] for record in manifest}
        if record_id not in valid_ids:
            raise ValueError("record_id is not in the manifest")
        progress = ensure_progress(manifest)
        set_score(progress, record_id, score, clamp_index(current_index, len(progress["random_order"])), PROGRESS_PATH)
        self._send_json({"progress": progress})

    def _handle_current_index(self) -> None:
        payload = self._read_json()
        index = payload.get("current_index")
        if not isinstance(index, int):
            raise ValueError("current_index is required")
        manifest = load_manifest()
        progress = ensure_progress(manifest)
        progress["current_index"] = clamp_index(index, len(progress["random_order"]))
        save_progress(progress, PROGRESS_PATH)
        self._send_json({"progress": progress})

    def _handle_export(self) -> None:
        manifest = load_manifest()
        progress = ensure_progress(manifest)
        total = len(manifest)
        scored = len(progress.get("scores", {}))
        output_path = OUTPUT_DIR / export_filename(scored, total)
        export_scores(SOURCE_WORKBOOK, output_path, manifest, progress.get("scores", {}))
        self._send_json({"output_path": str(output_path), "scored": scored, "total": total})

    def _send_json(self, payload: dict, status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path: Path) -> None:
        if not path.exists() or not path.is_file():
            self._send_json({"error": "file not found"}, status=404)
            return
        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        body = path.read_bytes()
        self._send_download(body, path.name, content_type, attachment=False)

    def _send_download(self, body: bytes, filename: str, content_type: str, attachment: bool = True) -> None:
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        if attachment:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(body)


def run(host: str = "127.0.0.1", port: int = 8000) -> None:
    server = ThreadingHTTPServer((host, port), ScoringHandler)
    print(f"Profile scoring app running at http://localhost:{port}")
    server.serve_forever()


if __name__ == "__main__":
    run()
