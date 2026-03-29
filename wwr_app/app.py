"""
WWR Cash Flow Generator - Web Application
Prior workpaper + Quicken export + balances → new workpaper.
"""
import os
import json
import shutil
from pathlib import Path
from datetime import datetime

from fastapi import FastAPI, UploadFile, File, Form, Request, Body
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
from wwr_app.engine.property_setup import (
    PropertySetupError,
    add_property_to_workpaper_and_mapping,
    normalize_property_id,
    remove_property_from_mapping_file,
)
from wwr_app.engine.property_hub import build_property_hub_data, check_property_ids_for_generate
from wwr_app.engine.mapping_editor import read_mapping_editor_state, write_mapping_editor_state
from wwr_app.engine.workpaper_layout import workpaper_property_id_sets
from wwr_app.engine.snapshots import (
    record_prior_mapping_snapshot,
    restore_prior_mapping_snapshot,
    resolve_snapshot_prior_download,
    clear_all_snapshots,
)

APP_VERSION = "2.2"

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
        data = json.loads(STATE_FILE.read_text())
        if "snapshots" not in data or not isinstance(data.get("snapshots"), list):
            data["snapshots"] = []
        return data
    return {
        "prior": None,
        "mapping": None,
        "balances": None,
        "quicken": None,
        "completed_months": [],
        "snapshots": [],
    }


def save_state(state):
    STATE_FILE.write_text(json.dumps(state, indent=2))


def save_audit_log(log_entry):
    log_file = LOG_DIR / "audit_log.jsonl"
    with open(log_file, "a") as f:
        f.write(json.dumps(log_entry) + "\n")


def _form_truthy(value) -> bool:
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ("1", "true", "yes", "on")


def _mark_bypassed_warning(w):
    w = dict(w)
    w["level"] = "warning"
    w["bypassed"] = True
    msg = w.get("message") or ""
    if not str(msg).startswith("[Bypassed] "):
        w["message"] = "[Bypassed] " + str(msg)
    return w


def _template_context(request: Request):
    return {
        "request": request,
        "wwr_logo_url": WWR_LOGO_URL or "",
        "bluesteel_logo_url": BLUESTEEL_LOGO_URL or "",
        "app_version": APP_VERSION,
    }


@app.get("/", response_class=HTMLResponse)
@app.get("/index.html", response_class=HTMLResponse)
async def index(request: Request):
    state = load_state()
    return templates.TemplateResponse("index.html", {**_template_context(request), "state": state})


@app.get("/manage", response_class=HTMLResponse)
async def manage_page(request: Request):
    return templates.TemplateResponse("mapping.html", _template_context(request))


@app.get("/add-property", response_class=HTMLResponse)
async def add_property_page(request: Request):
    return templates.TemplateResponse("add_property.html", _template_context(request))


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

    if file_type in ("prior", "mapping") and state.get("prior") and state.get("mapping"):
        state = record_prior_mapping_snapshot(
            state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION
        )

    save_state(state)
    return JSONResponse({"status": "ok", "state": state})


def _run_generate(state: dict, force: bool, month):
    """
    Run full generate from current session paths. Mutates state with last_output on success.
    Returns (response_body_dict, http_status_code).
    """
    try:
        mapping = MappingEngine(state["mapping"]["path"])
        mapping_validation = mapping.get_validation_summary()

        parser = QuickenParser(state["quicken"]["path"])
        transactions = parser.get_transactions()
        quicken_summary = parser.get_summary()

        target_month = quicken_summary.get("month") or month
        target_year = quicken_summary.get("year") or 2025

        if not target_month:
            return {
                "status": "error",
                "errors": ["Could not detect the month from the Quicken file."],
            }, 400

        pid_check = check_property_ids_for_generate(
            state["quicken"]["path"], mapping, state["prior"]["path"]
        )
        if pid_check["blocking_errors"] and not force:
            return {
                "status": "error",
                "errors": pid_check["blocking_errors"],
                "warnings": pid_check.get("warnings", []),
                "pid_pregate": pid_check,
                "can_force_generate": True,
            }, 400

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
        for msg in pid_check.get("warnings") or []:
            pre_warnings.append({"level": "warning", "message": msg, "action": msg})
        if pid_check["blocking_errors"] and force:
            for msg in pid_check["blocking_errors"]:
                pre_warnings.append(_mark_bypassed_warning({
                    "level": "error",
                    "message": msg,
                    "action": msg,
                }))

        blocking = [w for w in pre_warnings if w["level"] == "error"]
        if blocking and not force:
            return {
                "status": "error",
                "errors": [w["action"] for w in blocking],
                "warnings": [w for w in pre_warnings if w["level"] == "warning"],
                "can_force_generate": True,
            }, 400
        if force:
            for w in pre_warnings:
                if w["level"] == "error":
                    w.update(_mark_bypassed_warning(w))

        wp_pid_sets = workpaper_property_id_sets(state["prior"]["path"])
        router = TransactionRouter(mapping, workpaper_property_ids=wp_pid_sets)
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

        wb = openpyxl.load_workbook(str(output_path))
        format_workbook(wb)
        wb.save(str(output_path))
        wb.close()

        validator = Validator(
            str(output_path),
            quicken_summary=quicken_summary,
            router_results=results,
            balances=balances,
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

        return {
            "status": "success",
            "version": APP_VERSION,
            "output_file": output_filename,
            "month": month_name,
            "year": target_year,
            "stats": results["stats"],
            "unmatched": results["unmatched"],
            "routed_warnings": results.get("warnings", []),
            "skipped": results.get("skipped", []),
            "validation": validation,
            "quicken_summary": quicken_summary,
            "warnings": pre_warnings,
            "mapping_validation": mapping_validation,
            "pid_pregate": pid_check,
        }, 200

    except Exception as e:
        import traceback
        return {
            "status": "error",
            "errors": [f"Generation failed: {str(e)}"],
            "traceback": traceback.format_exc(),
        }, 500


@app.post("/generate")
async def generate(month: int = Form(None), force_generate: str = Form(None)):
    force = _form_truthy(force_generate)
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

    body, code = _run_generate(state, force, month)
    return JSONResponse(body, status_code=code)


@app.post("/prepare-add-property-repair")
async def prepare_add_property_repair(property_id: str = Form(...)):
    """
    Remove a property ID from the session category mapping (Inflows/Outflows property tabs only)
    so Add new property can re-insert workpaper rows and mapping rows from scratch.
    """
    state = load_state()
    if not state.get("mapping"):
        return JSONResponse(
            {"status": "error", "errors": ["Upload the category mapping file first (Cash Flow or Manage)."]},
            status_code=400,
        )
    if not state.get("prior"):
        return JSONResponse(
            {"status": "error", "errors": ["Upload the prior workpaper first."]},
            status_code=400,
        )
    try:
        pid = normalize_property_id(property_id)
    except PropertySetupError as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = UPLOAD_DIR / f"mapping_repair_{ts}_pid-{pid}.xlsx"
    try:
        shutil.copy2(state["mapping"]["path"], dest)
        remove_property_from_mapping_file(str(dest), str(dest), pid)
    except PropertySetupError as e:
        try:
            dest.unlink(missing_ok=True)
        except OSError:
            pass
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)
    except Exception as e:
        try:
            dest.unlink(missing_ok=True)
        except OSError:
            pass
        return JSONResponse({"status": "error", "errors": [f"Could not update mapping: {e}"]}, status_code=500)

    now_iso = datetime.now().isoformat()
    state["mapping"] = {
        "filename": dest.name,
        "path": str(dest.resolve()),
        "uploaded_at": now_iso,
    }
    try:
        mapping_engine = MappingEngine(str(dest))
        state["mapping_validation"] = mapping_engine.get_validation_summary()
    except Exception as e:
        state["mapping_validation"] = {"valid": False, "error": str(e)}

    if state.get("prior"):
        state = record_prior_mapping_snapshot(
            state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION
        )
    save_state(state)
    save_audit_log({"timestamp": now_iso, "action": "prepare_add_property_repair", "property_id": pid})
    return JSONResponse({"status": "ok", "property_id": pid})


@app.post("/add-property")
async def add_property(property_id: str = Form(...), property_name: str = Form(...)):
    # e.g. WWR_workpaper_app-2.2_20260326_143000_pid-0102.xlsx
    state = load_state()
    if not state.get("prior") or not state.get("mapping"):
        return JSONResponse(
            {
                "status": "error",
                "errors": [
                    "Upload the current workpaper on the main Cash Flow page and the category mapping on Manage "
                    "(or use a session where both are already set).",
                ],
            },
            status_code=400,
        )
    try:
        pid = normalize_property_id(property_id)
    except PropertySetupError as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    workpaper_name = f"WWR_workpaper_app-{APP_VERSION}_{ts}_pid-{pid}.xlsx"
    mapping_name = f"WWR_mapping_app-{APP_VERSION}_{ts}_pid-{pid}.xlsx"
    workpaper_path = OUTPUT_DIR / workpaper_name
    mapping_path = OUTPUT_DIR / mapping_name

    try:
        result = add_property_to_workpaper_and_mapping(
            state["prior"]["path"],
            state["mapping"]["path"],
            pid,
            property_name.strip(),
            str(workpaper_path),
            str(mapping_path),
        )
    except PropertySetupError as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)

    now_iso = datetime.now().isoformat()
    state["prior"] = {
        "filename": workpaper_name,
        "path": str(workpaper_path.resolve()),
        "uploaded_at": now_iso,
    }
    state["mapping"] = {
        "filename": mapping_name,
        "path": str(mapping_path.resolve()),
        "uploaded_at": now_iso,
    }
    try:
        mapping_engine = MappingEngine(str(mapping_path))
        state["mapping_validation"] = mapping_engine.get_validation_summary()
    except Exception as e:
        state["mapping_validation"] = {"valid": False, "error": str(e)}

    state = record_prior_mapping_snapshot(
        state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION
    )
    # So "Use latest output" on the main page targets this new workpaper, not an older Generate report.
    state["last_output"] = {
        "filename": workpaper_name,
        "path": str(workpaper_path.resolve()),
        "generated_at": now_iso,
    }
    save_state(state)

    save_audit_log({
        "timestamp": now_iso,
        "action": "add_property",
        "property_id": result["property_id"],
        "inflow_row": result["inflow_row"],
        "outflow_row": result["outflow_row"],
        "workpaper_out": workpaper_name,
        "mapping_out": mapping_name,
    })

    return JSONResponse({
        "status": "success",
        "version": APP_VERSION,
        "property_id": result["property_id"],
        "property_name": result["property_name"],
        "inflow_row": result["inflow_row"],
        "outflow_row": result["outflow_row"],
        "workpaper_file": workpaper_name,
        "mapping_file": mapping_name,
        "workpaper_download": f"/download/{workpaper_name}",
        "mapping_download": f"/download/{mapping_name}",
        "session_updated": True,
        "message": "Your session now uses these files as current workpaper and Category mapping. You can run Generate on the main page.",
    })


@app.get("/download/{filename}")
async def download(filename: str):
    if not filename or ".." in filename or "/" in filename or "\\" in filename:
        return JSONResponse({"error": "File not found"}, status_code=404)
    if not filename.endswith(".xlsx"):
        return JSONResponse({"error": "File not found"}, status_code=404)
    path = (OUTPUT_DIR / filename).resolve()
    if path.parent != OUTPUT_DIR.resolve() or not path.is_file():
        return JSONResponse({"error": "File not found"}, status_code=404)
    return FileResponse(
        str(path),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/state")
async def get_state():
    state = load_state()
    state["version"] = APP_VERSION
    return JSONResponse(state)


@app.get("/version")
async def get_version():
    return JSONResponse({"version": APP_VERSION})


@app.get("/api/property-hub")
async def api_property_hub():
    state = load_state()
    if not state.get("prior") or not state.get("mapping"):
        return JSONResponse(
            {"status": "error", "errors": ["Upload current workpaper and category mapping first."]},
            status_code=400,
        )
    quicken_path = state["quicken"]["path"] if state.get("quicken") else None
    try:
        data = build_property_hub_data(
            state["prior"]["path"],
            state["mapping"]["path"],
            quicken_path,
        )
        return JSONResponse({"status": "ok", **data})
    except Exception as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)


@app.get("/api/mapping-editor")
async def api_mapping_editor_get():
    state = load_state()
    if not state.get("mapping"):
        return JSONResponse(
            {"status": "error", "errors": ["Upload category mapping first."]},
            status_code=400,
        )
    try:
        data = read_mapping_editor_state(state["mapping"]["path"])
        return JSONResponse({"status": "ok", "data": data})
    except Exception as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)


@app.post("/api/mapping-editor/save")
async def api_mapping_editor_save(payload: dict = Body(...)):
    state = load_state()
    if not state.get("mapping"):
        return JSONResponse(
            {"status": "error", "errors": ["Upload category mapping first."]},
            status_code=400,
        )
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = UPLOAD_DIR / f"mapping_edited_{ts}.xlsx"
    changelog = []
    try:
        changelog = write_mapping_editor_state(state["mapping"]["path"], payload, str(dest)) or []
    except ValueError as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)
    except Exception as e:
        return JSONResponse({"status": "error", "errors": [str(e)]}, status_code=400)

    state["mapping"] = {
        "filename": dest.name,
        "path": str(dest.resolve()),
        "uploaded_at": datetime.now().isoformat(),
    }
    try:
        m = MappingEngine(str(dest))
        state["mapping_validation"] = m.get_validation_summary()
    except Exception as e:
        state["mapping_validation"] = {"valid": False, "error": str(e)}
    if state.get("prior"):
        state = record_prior_mapping_snapshot(
            state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION,
            changelog=changelog,
        )
    save_state(state)
    return JSONResponse({"status": "ok", "state": state, "changelog": changelog})


@app.post("/api/snapshots/restore")
async def api_snapshots_restore(
    snapshot_id: str = Form(...),
    scope: str = Form("mapping"),
):
    """scope: mapping | workpaper | both — which snapshot files to restore into this session."""
    state = load_state()
    sc = (scope or "mapping").strip().lower()
    if sc not in ("mapping", "workpaper", "both"):
        sc = "mapping"
    try:
        state = restore_prior_mapping_snapshot(
            snapshot_id,
            state,
            str(CONFIG_DIR),
            str(UPLOAD_DIR),
            scope=sc,
        )
    except FileNotFoundError:
        return JSONResponse({"status": "error", "errors": ["Snapshot not found."]}, status_code=404)
    if state.get("prior") and state.get("mapping"):
        state = record_prior_mapping_snapshot(
            state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION
        )
    save_state(state)
    return JSONResponse({"status": "ok", "state": state})


@app.get("/api/snapshots/{snapshot_id}/download-workpaper")
async def download_snapshot_workpaper(snapshot_id: str):
    """Download the workpaper (prior) file from a checkpoint without changing session state."""
    try:
        path, filename = resolve_snapshot_prior_download(str(CONFIG_DIR), snapshot_id)
    except FileNotFoundError:
        return JSONResponse({"error": "Not found"}, status_code=404)
    allowed_dir = (Path(CONFIG_DIR) / "snapshots" / snapshot_id.strip()).resolve()
    if path.parent != allowed_dir or path.name != "prior.xlsx":
        return JSONResponse({"error": "Not found"}, status_code=404)
    return FileResponse(
        str(path),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/api/use-last-output-as-prior")
async def use_last_output_as_prior():
    """Copy the most recent Generate output into this session as Prior Workpaper."""
    state = load_state()
    lo = state.get("last_output") or {}
    raw_fn = (lo.get("filename") or "").strip()
    if not raw_fn:
        return JSONResponse(
            {
                "status": "error",
                "errors": ["No generated report yet. Run Generate, then you can use that file as the prior workpaper."],
            },
            status_code=400,
        )
    safe_name = Path(raw_fn).name
    if not safe_name.lower().endswith(".xlsx"):
        return JSONResponse(
            {"status": "error", "errors": ["Last output is not a valid workbook name."]},
            status_code=400,
        )
    out_root = OUTPUT_DIR.resolve()
    src = None
    if lo.get("path"):
        cand = Path(lo["path"]).resolve()
        if cand.parent == out_root and cand.is_file():
            src = cand
    if src is None:
        cand = (OUTPUT_DIR / safe_name).resolve()
        if cand.parent == out_root and cand.is_file():
            src = cand
    if src is None:
        return JSONResponse(
            {
                "status": "error",
                "errors": ["That output file is no longer available. Generate again, then retry."],
            },
            status_code=404,
        )

    dest = UPLOAD_DIR / f"prior_{safe_name}"
    shutil.copy2(src, dest)
    state["prior"] = {
        "filename": safe_name,
        "path": str(dest.resolve()),
        "uploaded_at": datetime.now().isoformat(),
    }
    if state.get("mapping"):
        state = record_prior_mapping_snapshot(
            state, str(CONFIG_DIR), str(UPLOAD_DIR), app_version=APP_VERSION
        )
    save_state(state)
    return JSONResponse({"status": "ok", "state": state})


@app.post("/reset")
async def reset():
    for f in UPLOAD_DIR.iterdir():
        if f.is_file():
            f.unlink()
    for f in OUTPUT_DIR.iterdir():
        if f.is_file():
            f.unlink()
    clear_all_snapshots(str(CONFIG_DIR))
    save_state({
        "prior": None,
        "mapping": None,
        "balances": None,
        "quicken": None,
        "completed_months": [],
        "snapshots": [],
    })
    return JSONResponse({"status": "ok"})


if __name__ == "__main__":
    import uvicorn
    os.chdir(BASE_DIR.parent)
    uvicorn.run("wwr_app.app:app", host="127.0.0.1", port=5050, reload=True)
