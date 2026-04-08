#!/usr/bin/env python3
import json
import os
import subprocess
import sys
import threading
import uuid
from datetime import datetime
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse

from config import OUTPUTS_DIR, PORT, UPLOADS_DIR

app = FastAPI(title="Frete em Lote API", version="1.0.0")

frete_jobs: dict[str, dict] = {}

UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)


def _extract_error(stderr: str, stdout: str) -> str:
    for line in (stderr or "").splitlines():
        if "ERRO" in line or "Error" in line or "error" in line.lower():
            return line.strip()
    if stderr:
        return stderr[-500:].strip()
    if stdout:
        return stdout[-500:].strip()
    return "Erro desconhecido no processamento."


def _process_frete_job(job_id: str, input_path: str) -> None:
    output_dir = OUTPUTS_DIR / job_id
    output_dir.mkdir(parents=True, exist_ok=True)

    frete_jobs[job_id].update(
        {
            "status": "processing",
            "step": "Consultando fretes...",
            "processed": 0,
            "total": 0,
            "erros": 0,
            "pct": 0,
            "current_cep": "",
            "current_cidade": "",
            "current_estado": "",
            "current_url": "",
            "lotes": [],
        }
    )

    try:
        frete_script = Path(__file__).parent / "scripts" / "calcular_frete.py"
        proc = subprocess.Popen(
            [sys.executable, "-u", str(frete_script), input_path, str(output_dir)],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            bufsize=1,
        )

        summary = {}

        assert proc.stdout is not None
        for line in proc.stdout:
            line = line.rstrip()
            if line.startswith("PROGRESS:"):
                try:
                    p = json.loads(line[9:])
                    frete_jobs[job_id].update(
                        {
                            "processed": p.get("done", 0),
                            "total": p.get("total", 0),
                            "erros": p.get("erros", 0),
                            "pct": p.get("pct", 0),
                            "current_cep": p.get("cep", ""),
                            "current_cidade": p.get("cidade", ""),
                            "current_estado": p.get("estado", ""),
                            "current_url": p.get("url", ""),
                            "step": (
                                f"Processando {p.get('done', 0)}/{p.get('total', 0)}"
                                f" - {p.get('cidade', '')} ({p.get('cep', '')})"
                            ),
                        }
                    )
                except Exception:
                    pass
            elif line.startswith("BATCH:"):
                try:
                    b = json.loads(line[6:])
                    frete_jobs[job_id]["lotes"].append(
                        {
                            "num": b["num"],
                            "filename": b["filename"],
                            "path": b["path"],
                            "start": b["start"],
                            "end": b["end"],
                        }
                    )
                except Exception:
                    pass
            else:
                try:
                    candidate = json.loads(line)
                    if isinstance(candidate, dict) and "total_linhas" in candidate:
                        summary = candidate
                except Exception:
                    pass

        proc.wait()
        stderr_out = proc.stderr.read() if proc.stderr else ""

        if proc.returncode != 0:
            frete_jobs[job_id].update(
                {
                    "status": "error",
                    "error": _extract_error(stderr_out, ""),
                }
            )
            return

        frete_jobs[job_id].update({"step": "Gerando dashboard...", "pct": 100})
        dashboard_path = output_dir / "dashboard_frete.xlsx"
        dash_script = Path(__file__).parent / "scripts" / "gerar_dashboard.py"
        dash_result = subprocess.run(
            [sys.executable, str(dash_script), str(output_dir), str(dashboard_path)],
            capture_output=True,
            text=True,
            timeout=300,
        )

        dash_info = {}
        if dash_result.returncode == 0:
            for line in reversed(dash_result.stdout.strip().splitlines()):
                try:
                    candidate = json.loads(line)
                    if isinstance(candidate, dict):
                        dash_info = candidate
                        break
                except Exception:
                    pass

        frete_jobs[job_id].update(
            {
                "status": "done",
                "step": "Concluido",
                "pct": 100,
                "summary": summary,
                "dashboard_xlsx": str(dashboard_path)
                if dashboard_path.exists()
                else None,
                "dashboard_info": dash_info,
            }
        )

    except Exception as e:
        frete_jobs[job_id].update({"status": "error", "error": str(e)})
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)


@app.get("/")
async def home():
    page = Path(__file__).parent / "static" / "frete.html"
    return FileResponse(str(page))


@app.get("/health")
async def health():
    return JSONResponse({"status": "ok"})


@app.post("/api/frete/process")
async def frete_process(file: UploadFile = File(...)):
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(
            status_code=400, detail="Apenas arquivos .xlsx sao aceitos."
        )

    job_id = uuid.uuid4().hex[:8]
    upload_path = UPLOADS_DIR / f"frete_{job_id}_{Path(file.filename).name}"
    content = await file.read()
    with open(upload_path, "wb") as f:
        f.write(content)

    frete_jobs[job_id] = {
        "id": job_id,
        "filename": file.filename,
        "status": "queued",
        "step": "Arquivo recebido, iniciando consulta de fretes...",
        "created_at": datetime.now().isoformat(),
        "processed": 0,
        "total": 0,
        "erros": 0,
        "pct": 0,
        "current_cep": "",
        "current_cidade": "",
        "current_estado": "",
        "current_url": "",
        "lotes": [],
        "summary": None,
        "dashboard_xlsx": None,
        "dashboard_info": None,
        "error": None,
    }

    t = threading.Thread(
        target=_process_frete_job, args=(job_id, str(upload_path)), daemon=True
    )
    t.start()
    return JSONResponse({"job_id": job_id})


@app.get("/api/frete/status/{job_id}")
async def frete_status(job_id: str):
    if job_id not in frete_jobs:
        raise HTTPException(status_code=404, detail="Job nao encontrado.")

    job = dict(frete_jobs[job_id])
    job["lotes"] = [
        {k: v for k, v in l.items() if k != "path"} for l in job.get("lotes", [])
    ]
    job["dashboard_ready"] = bool(
        job.get("dashboard_xlsx") and os.path.exists(job.get("dashboard_xlsx", ""))
    )
    job.pop("dashboard_xlsx", None)
    return JSONResponse(job)


@app.get("/api/frete/dashboard/{job_id}")
async def frete_dashboard(job_id: str):
    if job_id not in frete_jobs:
        raise HTTPException(status_code=404, detail="Job nao encontrado.")
    xlsx = frete_jobs[job_id].get("dashboard_xlsx")
    if not xlsx or not os.path.exists(xlsx):
        raise HTTPException(status_code=404, detail="Dashboard ainda nao disponivel.")
    return FileResponse(
        xlsx,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=f"dashboard_frete_{job_id}.xlsx",
    )


@app.get("/api/frete/download/{job_id}/lote/{lote_num}")
async def frete_download_lote(job_id: str, lote_num: int):
    if job_id not in frete_jobs:
        raise HTTPException(status_code=404, detail="Job nao encontrado.")
    lotes = frete_jobs[job_id].get("lotes", [])
    lote = next((l for l in lotes if l["num"] == lote_num), None)
    if not lote:
        raise HTTPException(status_code=404, detail="Lote ainda nao disponivel.")
    path = lote["path"]
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="Arquivo do lote nao encontrado.")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=lote["filename"],
    )


@app.get("/api/frete/template")
async def frete_template():
    template_path = Path(__file__).parent / "entrada_frete.xlsx"
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Template nao encontrado.")
    return FileResponse(
        str(template_path),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="entrada_frete.xlsx",
    )


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("app:app", host="0.0.0.0", port=PORT, reload=False, log_level="info")
