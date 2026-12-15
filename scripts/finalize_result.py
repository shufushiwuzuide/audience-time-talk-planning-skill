#!/usr/bin/env python3
"""Deterministically map real artifacts into the case's result.json contract.

Run this after every material stage, not only at the end. It never invents an
artifact, scientific claim, or successful check. Missing work becomes null with a
reason (or an explicit exception). Existing case id and accumulated uncertainty
are preserved. The actual case output_contract always takes precedence over the
field names used by the local fixture.
"""
from __future__ import annotations

import argparse
import datetime
import hashlib
import json
from pathlib import Path

from init_result import contract_keys, now_iso


def read_json(path, default=None):
    if not path:
        return default if default is not None else {}
    p = Path(path)
    if not p.is_file():
        return default if default is not None else {}
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError):
        return default if default is not None else {}


def real_file(path):
    if not path:
        return None
    p = Path(path)
    return str(p) if p.is_file() and p.stat().st_size > 0 else None


def sha256(path):
    p = Path(path)
    h = hashlib.sha256()
    with p.open("rb") as f:
        for block in iter(lambda: f.read(65536), b""):
            h.update(block)
    return h.hexdigest()


def unique_strings(items):
    seen, out = set(), []
    for value in items:
        if isinstance(value, str) and value and value not in seen:
            seen.add(value)
            out.append(value)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", required=True)
    ap.add_argument("--result", required=True)
    ap.add_argument("--work", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--model", default=None)
    ap.add_argument("--pptx", default=None)
    ap.add_argument("--render-report", default=None)
    ap.add_argument("--evidence-map", default=None)
    ap.add_argument("--presentation-model", default=None)
    ap.add_argument("--verification", default=None)
    ap.add_argument("--model-check", default=None)
    ap.add_argument("--material-inventory", default=None)
    ap.add_argument("--extra-exception", action="append", default=[],
                    help="Honest known limit; repeat for time caps or missing inputs.")
    args = ap.parse_args()

    case_path = Path(args.case)
    case = read_json(case_path, {})
    output = Path(args.output)
    output.mkdir(parents=True, exist_ok=True)
    result_path = output / "result.json"
    result = read_json(result_path, read_json(args.result, {}))
    if not isinstance(result, dict):
        result = {}
    keys = contract_keys(case)
    result.setdefault("case_id", case.get("case_id") or case.get("caseId") or case.get("id"))
    result.setdefault("sources", [])
    result.setdefault("uncertainty", [])
    result.setdefault("change_records", [])
    result.setdefault("null_reasons", {})

    def _exception_category(stage, detail):
        """把工作流异常归入题面三类：material_missing / cannot_judge / run_failed。"""
        d = str(detail or "").lower()
        if stage == "model_check":
            return "cannot_judge"  # 事实/来源/规划问题，需 Agent 对照材料判断
        if any(k in d for k in ("材料", "覆盖", "未读", "unread", "加密", "缺图", "无文本")):
            return "material_missing"
        if stage in ("generation", "office_export", "pptx_readback"):
            return "run_failed"
        if any(k in d for k in ("timeout", "超时", "失败", "failed")):
            return "run_failed"
        return "cannot_judge"

    exceptions = []
    for text in args.extra_exception:
        exceptions.append({"stage": "workflow",
                           "category": _exception_category("workflow", text),
                           "detail": text})

    inventory = read_json(args.material_inventory, {})
    inventory_items = inventory.get("materials") or inventory.get("files") or inventory.get("items") or []
    sources = []
    if isinstance(inventory_items, list):
        for item in inventory_items:
            if not isinstance(item, dict):
                continue
            path = item.get("path") or item.get("file")
            record = {"path": path} if path else {}
            for key in ("sha256", "kind", "type", "status", "reason"):
                if item.get(key) is not None:
                    record[key] = item[key]
            if record:
                sources.append(record)
    if not sources and Path(args.work).joinpath("sources").is_dir():
        sources = [{"path": str(p), "sha256": sha256(p), "kind": "provided_material"}
                   for p in sorted(Path(args.work, "sources").rglob("*")) if p.is_file()]
    result["sources"] = sources

    deck = real_file(args.pptx)
    model = real_file(args.model)
    model_output = real_file(args.presentation_model or (output / "presentation_model.json"))
    evidence_map = real_file(args.evidence_map or (output / "evidence-map.json"))
    verification_path = real_file(args.verification or (output / "verification.json"))
    render_report_path = real_file(args.render_report or (output / "office-render.json"))
    model_check_path = real_file(args.model_check or (Path(args.work) / "model-check.json"))

    verification = read_json(verification_path, {})
    render = read_json(render_report_path, {})
    model_check = read_json(model_check_path, {})
    deck_obj = None
    if deck:
        deck_obj = {"path": deck, "format": "pptx", "editable": True, "sha256": sha256(deck)}

    pdf = real_file(render.get("pdf"))
    preview_paths = []
    for item in render.get("previews") or []:
        path = real_file(item.get("path") if isinstance(item, dict) else item)
        if path:
            preview_paths.append(path)
    export_obj = None
    if deck or pdf:
        export_obj = {"pptx": deck, "pdf": pdf, "render_report": render_report_path,
                      "rendered_previews": preview_paths}
    content_obj = None
    if model_output or evidence_map:
        pages = read_json(model, {}).get("slides", [])
        content_obj = {"presentation_model": model_output, "evidence_map": evidence_map,
                       "planned_pages": len(pages) if isinstance(pages, list) else None,
                       "qa_preparation_in_model": bool(read_json(model, {}).get("qa_prep"))}
    compliance_obj = {
        "model_check": {"path": model_check_path, "status": model_check.get("status") if model_check else "not_run"},
        "pptx_readback": {"path": verification_path, "status": verification.get("status") if verification else "not_run"},
        "actual_office_export": {"path": render_report_path,
                                 "status": render.get("render_status", "not_run"),
                                 "backend": render.get("backend"),
                                 "pdf_present": bool(pdf), "preview_count": len(preview_paths)},
    }

    for key in ("errors", "warnings"):
        for item in verification.get(key) or []:
            exceptions.append({"stage": "pptx_readback",
                               "category": _exception_category("pptx_readback", str(item)),
                               "detail": item})
        for item in render.get(key) or []:
            exceptions.append({"stage": "office_export",
                               "category": _exception_category("office_export", str(item)),
                               "detail": item})
    for item in model_check.get("errors") or []:
        exceptions.append({"stage": "model_check",
                           "category": _exception_category("model_check", str(item)),
                           "detail": item})
    for item in model_check.get("warnings") or []:
        exceptions.append({"stage": "model_check",
                           "category": "cannot_judge",
                           "detail": item})
    if not deck:
        exceptions.append({"stage": "generation", "category": "run_failed",
                           "detail": "no nonempty editable PPTX is present"})
    if not preview_paths:
        exceptions.append({"stage": "office_export", "category": "run_failed",
                           "detail": "no real rendered page PNGs are available; SVG layout sketches are not substituted"})

    built = {"editable_source": deck_obj, "export_artifact": export_obj,
             "content_map": content_obj, "compliance_checks": compliance_obj,
             "exceptions": exceptions}
    for key in keys:
        if key in built:
            value = built[key]
        elif key in ("sources", "source_materials"):
            value = sources
        elif key in ("uncertainty", "uncertainties"):
            value = result.get("uncertainty", [])
        elif key in ("change_records", "changes"):
            value = result.get("change_records", [])
        else:
            value = result.get(key)
        result[key] = value
        if value is None:
            result["null_reasons"][key] = "not produced by the current stage; see exceptions and compliance_checks"
        elif isinstance(value, list) and not value and key == "exceptions":
            result["null_reasons"].pop(key, None)
        else:
            result["null_reasons"].pop(key, None)

    # A completed result requires both an independently valid PPTX and a real
    # PDF/PNG export. Everything else is an honest partial state.
    complete = bool(deck and verification.get("status") == "pass" and pdf and preview_paths
                    and not (model_check and model_check.get("status") == "fail"))
    result["status"] = "completed" if complete else "partial"
    result["exceptions"] = exceptions
    result["artifacts"] = unique_strings([deck, pdf, model_output, evidence_map,
                                           verification_path, render_report_path] + preview_paths)
    result["change_records"] = (result.get("change_records") or []) + [
        {"time": now_iso(), "step": "finalize_result", "action": "real artifacts mapped into the exact case contract",
         "detail": {"contract_fields": keys, "status": result["status"],
                    "pptx_present": bool(deck), "pdf_present": bool(pdf), "preview_count": len(preview_paths)}}]
    result_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"status": result["status"], "result": str(result_path),
                      "contract_fields": keys, "exceptions": len(exceptions),
                      "pptx": bool(deck), "pdf": bool(pdf), "previews": len(preview_paths)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
