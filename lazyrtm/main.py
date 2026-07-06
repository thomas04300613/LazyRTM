from __future__ import annotations
import os
import sys
import shutil
import tempfile
import yaml
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.requests import Request

from .models import RequirementItem, TraceLink
from .parser.registry import get_parser
from .parser.docx_parser import StandardDocxParser
from .parser.xlsx_parser import SyrtXlsxParser
from .linker.tracer import Tracer
from .exporter.xlsx_exporter import XlsxExporter

app = FastAPI(title="LazyRTM")

templates = Jinja2Templates(directory=Path(__file__).parent / "templates")


def load_config() -> dict:
    config_path = Path(__file__).parent / "config.yaml"
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def detect_doc_type(filename: str, config: dict) -> dict | None:
    for doc_cfg in config.get("documents", []):
        pattern = doc_cfg.get("filename_pattern", "")
        if pattern in filename:
            return doc_cfg
    return None


@app.get("/")
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/api/generate")
async def generate(files: list[UploadFile] = File(...), background_tasks: BackgroundTasks = None):
    config_data = load_config()
    documents = config_data.get("documents", [])
    trace_rules = config_data.get("trace_rules", [])

    tmp_dir = tempfile.mkdtemp(prefix="lazyrtm_")

    saved_files = {}
    for f in files:
        filepath = os.path.join(tmp_dir, f.filename)
        with open(filepath, "wb") as buf:
            content = await f.read()
            buf.write(content)
        saved_files[f.filename] = filepath

    doc_configs = {}
    for fname, fpath in saved_files.items():
        cfg = detect_doc_type(fname, config_data)
        if cfg:
            doc_configs[fname] = cfg

    all_items: list[RequirementItem] = []
    extra_links: list[tuple[str, str, str, str]] = []
    errors: list[str] = []

    try:
        for fname, fpath in saved_files.items():
            cfg = doc_configs.get(fname)
            if cfg is None:
                continue

            ext = os.path.splitext(fname)[1].lower()

            if ext == ".docx":
                if cfg.get("parser") in ("syrt", "swc"):
                    continue
                parser = get_parser(cfg["parser"], cfg)
                result = parser.parse(fpath)
                all_items.extend(result.items)
                if result.errors:
                    errors.extend(result.errors)

            elif ext in (".xlsx", ".xlsm"):
                parser = get_parser(cfg["parser"], cfg)
                xlsx_result = parser.parse(fpath)
                all_items.extend(xlsx_result.items)
                if "trace_links" in xlsx_result.metadata:
                    for tc_id, syr_id in xlsx_result.metadata["trace_links"]:
                        extra_links.append((tc_id, "SYRT", syr_id, "SYR"))

        tracer = Tracer(trace_rules)
        links = tracer.build_links(all_items, extra_links)

        output_path = os.path.join(tmp_dir, "追溯矩陣.xlsx")
        exporter = XlsxExporter(all_items, links)
        exporter.export(output_path)

        gaps = tracer.detect_gaps(links, all_items)

        if background_tasks:
            background_tasks.add_task(shutil.rmtree, tmp_dir, ignore_errors=True)

        return FileResponse(
            output_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename="追溯矩陣.xlsx",
            headers={
                "X-Gap-Count": str(len(gaps)),
                "X-Total-Items": str(len(all_items)),
                "X-Total-Links": str(len(links)),
            },
        )
    except Exception as e:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise HTTPException(status_code=500, detail=str(e))


def main():
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)


if __name__ == "__main__":
    main()
