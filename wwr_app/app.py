"""
WWR Cash Flow Generator - Web Application
Prior workpaper + Quicken export + balances → new workpaper.
"""
import os
import json
from pathlib import Path
from datetime import datetime

from fastapi import FastAPI, UploadFile, File, Form, Request
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import pandas as pd
import openpyxl

from wwr_app.engine import (
    MappingEngine,
    QuickenParser,
    TransactionRouter,
    ReportGenerator,
    BalanceParser,
    Validator,
    format_workbook,
)
from wwr_app.engine import guardrails

APP_VERSION = "2.0"

app = FastAPI(title="WWR Cash Flow Generator")

BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR.parent / "uploads"
OUTPUT_DIR = BASE_DIR.parent / "outputs"
CONFIG_DIR = BASE_DIR.parent / "config"
STATIC_DIR = BASE_DIR / "static"
LOG_DIR = BASE_DIR.parent / "logs"
TEMPLATES_DIR = BASE_DIR / "templates"

UPLOAD_DIR.mkdir(exist_ok=True, parents=True)
OUTPUT_DIR.mkdir(exist_ok=True, parents=True)
CONFIG_DIR.mkdir(exist_ok=True, parents=True)
LOG_DIR.mkdir(exist_ok=True, parents=True)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))

STATE_FILE = CONFIG_DIR / "state.json"
WWR_LOGO_URL = os.environ.get("WWR_LOGO_URL", "https://wwreynolds.com/wp-content/uploads/Lizard_GRN-01.png")
BLUESTEEL_LOGO_URL = os.environ.get("BLUESTEEL_LOGO_URL", "/static/Blue-Steel.png")


def load_state():
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text())
    return {"prior": None, "mapping": None, "balances": None, "quicken": None, "completed_months": []}


def save_state(state):
    STATE_FILE.write_text(json.dumps(state, indent=2))


def save_audit_log(log_entry):
    log_file = LOG_DIR / "audit_log.jsonl"
    with open(log_file, "a") as f:
        f.write(json.dumps(log_entry) + "\n")


@app.get("/", response_class=HTMLResponse)
@app.get("/index.html", response_class=HTMLResponse)
async def index(request: Request):
    state = load_state()
    return templates.TemplateResponse("index.html", {
        "request": request,
        "state": state,
        "wwr_logo_url": WWR_LOGO_URL or "",
        "bluesteel_logo_url": BLUESTEEL_LOGO_URL or "",
    })


@app.get("/favicon.ico")
async def favicon():
    return JSONResponse(content={}, status_code=204)


@app.post("/upload/{file_type}")
async def upload_file(file_type: str, file: UploadFile = File(...)):
    if file_type not in ("prior", "mapping", "balances", "quicken"):
        return JSONResponse({"error": "Invalid file type"}, status_code=400)

    dest = UPLOAD_DIR / f"{file_type}_{file.filename}"
    content = await file.read()
    dest.write_bytes(content)

    state = load_state()
    state[file_type] = {
        "filename": file.filename,
        "path": str(dest),
        "uploaded_at": datetime.now().isoformat(),
    }

    if file_type == "balances":
        try:
            bp = BalanceParser(str(dest))
            state["available_balance_months"] = bp.get_available_months()
            bp.close()
        except Exception:
            state["available_balance_months"] = []

    if file_type == "quicken":
        try:
            parser = QuickenParser(str(dest))
            summary = parser.get_summary()
            state["quicken_summary"] = summary
            if summary.get("month") and summary.get("month_name"):
                state["detected_month"] = summary["month"]
                state["detected_month_name"] = summary["month_name"]
                state["detected_year"] = summary.get("year", 2025)
        except Exception as e:
            state["quicken_summary"] = {"error": str(e)}

    if file_type == "mapping":
        try:
            mapping = MappingEngine(str(dest))
            state["mapping_validation"] = mapping.get_validation_summary()
        except Exception as e:
            state["mapping_validation"] = {"valid": False, "error": str(e)}

    save_state(state)
    return JSONResponse({"status": "ok", "state": state})


@app.post("/generate")
async def generate(month: int = Form(None)):
    state = load_state()

    errors = []
    if not state.get("prior"):
        errors.append("Upload the prior month's completed workpaper using the Prior Workpaper upload area.")
    if not state.get("mapping"):
        errors.append("Upload the category mapping file.")
    if not state.get("balances"):
        errors.append("Upload the BALANCES AT MONTH END file.")
    if not state.get("quicken"):
        errors.append("Upload this month's Quicken export (.xlsx).")

    if errors:
        return JSONResponse({"status": "error", "errors": errors}, status_code=400)

    try:
        mapping = MappingEngine(state["mapping"]["path"])
        mapping_validation = mapping.get_validation_summary()

        parser = QuickenParser(state["quicken"]["path"])
        transactions = parser.get_transactions()
        quicken_summary = parser.get_summary()

        target_month = quicken_summary.get("month") or month
        target_year = quicken_summary.get("year") or 2025

        if not target_month:
            return JSONResponse({
                "status": "error",
                "errors": ["Could not detect the month from the Quicken file."],
            }, status_code=400)

        bal_parser = BalanceParser(state["balances"]["path"])
        balances = bal_parser.get_balances(target_month)
        prev_balances = bal_parser.get_balances(target_month - 1) if target_month > 1 else None
        bal_parser.close()

        pre_warnings = guardrails.check_all(
            state["prior"]["path"],
            mapping,
            balances,
            target_month,
            quicken_summary,
        )
        blocking = [w for w in pre_warnings if w["level"] == "error"]
        if blocking:
            return JSONResponse({
                "status": "error",
                "errors": [w["action"] for w in blocking],
                "warnings": [w for w in pre_warnings if w["level"] == "warning"],
            }, status_code=400)

        router = TransactionRouter(mapping)
        router.route_all(transactions)
        results = router.get_results()

        quicken_df = pd.read_excel(state["quicken"]["path"], header=None)
        for i in range(min(10, len(quicken_df))):
            vals = [str(v).strip() for v in quicken_df.iloc[i] if pd.notna(v)]
            if "Date" in vals and "Description" in vals:
                quicken_df = pd.read_excel(state["quicken"]["path"], header=i)
                break

        gen = ReportGenerator(state["prior"]["path"], target_month, target_year)
        gen.populate(results, balances, quicken_df, mapping=mapping, prev_balances=prev_balances)

        month_name = gen.month_names[target_month]
        output_filename = f"{target_year} Cash Flow - {month_name}.xlsx"
        output_path = OUTPUT_DIR / output_filename
        gen.save(str(output_path))

        # Apply formatting
        wb = openpyxl.load_workbook(str(output_path))
        format_workbook(wb)
        wb.save(str(output_path))
        wb.close()

        validator = Validator(
            str(output_path),
            quicken_summary=quicken_summary,
            router_results=results,
        )
        validation = validator.validate_all()

        save_audit_log({
            "timestamp": datetime.now().isoformat(),
            "month": month_name,
            "year": target_year,
            "quicken_file": state["quicken"]["filename"],
            "prior_file": state["prior"]["filename"],
            "stats": results["stats"],
            "unmatched_count": len(results["unmatched"]),
            "validation": validation,
            "output_file": output_filename,
        })

        state["last_output"] = {
            "filename": output_filename,
            "path": str(output_path),
            "generated_at": datetime.now().isoformat(),
        }
        save_state(state)

        return JSONResponse({
            "status": "success",
            "version": APP_VERSION,
            "output_file": output_filename,
            "month": month_name,
            "year": target_year,
            "stats": results["stats"],
            "unmatched": results["unmatched"],
            "skipped": results.get("skipped", []),
            "validation": validation,
            "quicken_summary": quicken_summary,
            "warnings": pre_warnings,
            "mapping_validation": mapping_validation,
        })

    except Exception as e:
        import traceback
        return JSONResponse({
            "status": "error",
            "errors": [f"Generation failed: {str(e)}"],
            "traceback": traceback.format_exc(),
        }, status_code=500)


@app.get("/download/{filename}")
async def download(filename: str):
    path = OUTPUT_DIR / filename
    if path.exists():
        return FileResponse(
            str(path),
            filename=filename,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    return JSONResponse({"error": "File not found"}, status_code=404)


@app.get("/state")
async def get_state():
    state = load_state()
    state["version"] = APP_VERSION
    return JSONResponse(state)


@app.get("/version")
async def get_version():
    return JSONResponse({"version": APP_VERSION})


@app.post("/reset")
async def reset():
    for f in UPLOAD_DIR.iterdir():
        if f.is_file():
            f.unlink()
    for f in OUTPUT_DIR.iterdir():
        if f.is_file():
            f.unlink()
    save_state({"prior": None, "mapping": None, "balances": None, "quicken": None, "completed_months": []})
    return JSONResponse({"status": "ok"})


if __name__ == "__main__":
    import uvicorn
    os.chdir(BASE_DIR.parent)
    uvicorn.run("wwr_app.app:app", host="127.0.0.1", port=5050, reload=True)
