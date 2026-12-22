"""Generic hook-up / tubing & mechanical quantity auditor + 2D hotspot builder."""

from __future__ import annotations

import os
import re
import sqlite3
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import pymupdf

from .hookup_extract import parse_electrical_typical_pdf, parse_quote_pdf, parse_typical_pdf
from .hookup_spec import (
    classify_inst_area,
    compile_tag_re,
    expand_tag_keys,
    infer_area_from_location,
    load_hookup_spec,
    match_document_spec,
)
from .paths import long_path, strip_long_path


def _discover_quote_pdf(
    conn: sqlite3.Connection,
    proj_dir: str,
    quote_cfg: Dict[str, Any],
) -> Tuple[Optional[str], Optional[str]]:
    if not quote_cfg:
        return (None, None)

    path_subs = [str(s).upper() for s in (quote_cfg.get("pathSubstrings") or ["QUOTE", "COTAC", "PROPOSTA", "RFQ"])]
    extra_subdirs = [str(s) for s in (quote_cfg.get("extraSubdirs") or [])]
    content_pat = str(quote_cfg.get("contentMatchRegex") or "").strip()
    content_re = re.compile(content_pat, re.IGNORECASE) if content_pat else None

    cand_pdfs: List[Tuple[str, str]] = []
    if path_subs:
        clauses = " OR ".join("upper(rel_path) LIKE ?" for _ in path_subs)
        params = [f"%{s}%" for s in path_subs]
        sql = f"""
            SELECT rel_path FROM files
            WHERE lower(ext) = '.pdf' AND ({clauses})
            ORDER BY is_latest DESC, rel_path
        """
        for qr in conn.execute(sql, params).fetchall():
            cp = strip_long_path(os.path.abspath(os.path.join(proj_dir, qr["rel_path"])))
            if os.path.exists(long_path(cp)):
                cand_pdfs.append((qr["rel_path"], cp))

    for sub in extra_subdirs:
        qdir = os.path.join(proj_dir, sub)
        if os.path.isdir(long_path(qdir)):
            for fn in sorted(os.listdir(long_path(qdir))):
                if fn.lower().endswith(".pdf"):
                    cp = strip_long_path(os.path.abspath(os.path.join(qdir, fn)))
                    rp_c = os.path.relpath(cp, proj_dir)
                    if not any(x[1] == cp for x in cand_pdfs):
                        cand_pdfs.insert(0, (rp_c, cp))

    for rp_c, cp in cand_pdfs:
        if not content_re:
            return (rp_c, cp)
        try:
            d_chk = pymupdf.open(long_path(cp))
            p1_txt = (d_chk[0].get_text("text") or "") if len(d_chk) else ""
            d_chk.close()
            if content_re.search(p1_txt):
                return (rp_c, cp)
        except Exception:
            continue
    return (None, None)


def _synthesize_catalog(
    typical_qty: Dict[str, float],
    quote_qty: Dict[str, float],
    typical_by_key: Dict[str, List[Dict[str, Any]]],
    quote_by_key: Dict[str, List[Dict[str, Any]]],
) -> List[Dict[str, Any]]:
    keys = sorted(set(typical_qty.keys()) | set(quote_qty.keys()))
    out: List[Dict[str, Any]] = []
    for idx, k in enumerate(keys, 1):
        t_refs = typical_by_key.get(k) or []
        q_refs = quote_by_key.get(k) or []
        desc = (t_refs[0].get("desc") if t_refs else "") or (q_refs[0].get("desc") if q_refs else "") or k
        unit = (t_refs[0].get("unit") if t_refs else "") or "pç"
        out.append(
            {
                "item": idx,
                "key": k,
                "lot": "Auto-discovered",
                "baseRef": "",
                "code": k,
                "desc": desc,
                "unit": unit,
                "specialService": False,
                "recommendedBuy": int(round(typical_qty.get(k, 0.0))),
                "note": "",
                "origin": "",
                "destination": "",
                "reason": "",
            }
        )
    return out


def build_hookup_audit(
    conn: sqlite3.Connection,
    proj_dir: str,
    *,
    spec: Union[None, str, Path, Dict[str, Any]] = None,
    profile: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """Build a structured hook-up audit driven strictly by a declarative JSON spec.

    Returns None when no declarative hook-up spec is supplied or no matching documents exist.
    """
    resolved_spec = load_hookup_spec(spec, profile=profile)
    if not resolved_spec:
        return None

    doc_cfgs = resolved_spec.get("documents") or []
    if not doc_cfgs:
        return None

    pdf_rows = conn.execute(
        """
        SELECT rel_path, doc_code FROM files
        WHERE is_latest = 1 AND lower(ext) = '.pdf'
        ORDER BY rel_path
        """
    ).fetchall()

    matched_docs: Dict[str, Tuple[str, str, Dict[str, Any]]] = {}
    for r in pdf_rows:
        rp = r["rel_path"]
        dc = r["doc_code"] or Path(rp).stem
        dcfg = match_document_spec(rp, resolved_spec)
        if not dcfg:
            continue
        did = str(dcfg["id"])
        prefer_subs = [str(s).upper() for s in (dcfg.get("preferPathSubstrings") or []) if str(s).strip()]
        rp_up = rp.upper()
        if did not in matched_docs or (prefer_subs and any(s in rp_up for s in prefer_subs)):
            matched_docs[did] = (rp, dc, dcfg)

    if not matched_docs:
        return None

    labels = dict(resolved_spec["labels"])
    svc_cfg = resolved_spec["specialService"]
    p2d_group = str(labels.get("p2dGroup") or "03 · Hook-up Typicals & Quote")
    tag_re = compile_tag_re(resolved_spec)
    pid_note_re = re.compile(str(resolved_spec["pidNoteRegex"]), re.IGNORECASE) if resolved_spec.get("pidNoteRegex") else None
    quote_cfg = resolved_spec.get("quote") or {}

    quote_rel, quote_abs = _discover_quote_pdf(conn, proj_dir, quote_cfg)

    all_process_pages: List[Dict[str, Any]] = []
    all_elec_pages: List[Dict[str, Any]] = []
    typical_by_key: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    typical_qty_by_key: Dict[str, float] = defaultdict(float)
    typical_areas_by_key: Dict[str, Dict[str, float]] = defaultdict(lambda: defaultdict(float))

    for did in sorted(matched_docs.keys()):
        rp, dc, dcfg = matched_docs[did]
        abs_p = strip_long_path(os.path.abspath(os.path.join(proj_dir, rp)))
        if not os.path.exists(long_path(abs_p)):
            continue
        parser_kind = str(dcfg.get("parser") or "process").lower()
        doc_layout = dcfg.get("layout") if isinstance(dcfg.get("layout"), dict) else None
        short_label = str(dcfg.get("shortLabel") or did)

        if parser_kind == "electrical":
            parsed_elec = parse_electrical_typical_pdf(
                abs_p, rp, dc, spec=resolved_spec, layout=doc_layout, doc_id=did
            )
            for pg_obj in parsed_elec:
                pg_obj["shortDoc"] = short_label
                pg_obj["kind"] = str(dcfg.get("kind") or "Electrical")
                pg_obj["defaultTitle"] = str(dcfg.get("title") or "Electrical Typical")
                all_elec_pages.append(pg_obj)
            continue

        parsed_pgs = parse_typical_pdf(
            abs_p, rp, dc, spec=resolved_spec, layout=doc_layout, doc_id=did
        )
        page_area_overrides = {
            str(pk): str(pv)
            for pk, pv in (dcfg.get("pageAreaOverrides") or {}).items()
        }
        default_area = str(resolved_spec.get("defaultArea") or "General")

        for pg_obj in parsed_pgs:
            pg_obj["shortDoc"] = short_label
            pg_obj["kind"] = str(dcfg.get("kind") or "Process")
            pg_obj["defaultTitle"] = str(dcfg.get("title") or "Process Typical")
            all_process_pages.append(pg_obj)

            insts = pg_obj["instruments"]
            override_area = page_area_overrides.get(str(pg_obj["page"]))
            if override_area:
                weights = {override_area: 1.0}
            elif not insts:
                weights = {default_area: 1.0}
            else:
                cnts: Dict[str, int] = defaultdict(int)
                for ins in insts:
                    cnts[classify_inst_area(ins, resolved_spec)] += 1
                tot_c = sum(cnts.values()) or 1
                weights = {ak: av / tot_c for ak, av in cnts.items()}

            tags_list = [i["tag"] for i in insts if i["tag"] and i["tag"] != "-"]
            for b in pg_obj["bom"]:
                bk = b["key"]
                typical_qty_by_key[bk] += b["qty"]
                for ak, w in weights.items():
                    typical_areas_by_key[bk][ak] += b["qty"] * w
                typical_by_key[bk].append(
                    {
                        "docCode": dc,
                        "shortDoc": short_label,
                        "relPath": rp,
                        "page": pg_obj["page"],
                        "bomItem": b["item"],
                        "desc": b["desc"],
                        "unit": b["unit"],
                        "qty": b["qty"],
                        "parcial": b["parcial"],
                        "geral": b["geral"],
                        "normBbox": b["normBbox"],
                        "bbox": b["bbox"],
                        "tags": tags_list[:12],
                    }
                )

    quote_items: List[Dict[str, Any]] = []
    quote_by_key: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    quote_qty_by_key: Dict[str, float] = defaultdict(float)
    if quote_abs and quote_rel:
        q_layout = quote_cfg.get("layout") if isinstance(quote_cfg.get("layout"), dict) else None
        quote_items = parse_quote_pdf(quote_abs, quote_rel, spec=resolved_spec, layout=q_layout)
        for qi in quote_items:
            qk = qi["key"]
            quote_qty_by_key[qk] += qi["qty"]
            quote_by_key[qk].append(qi)

    catalog = resolved_spec.get("catalog") or _synthesize_catalog(
        typical_qty_by_key, quote_qty_by_key, typical_by_key, quote_by_key
    )

    audit_items: List[Dict[str, Any]] = []
    item_by_key: Dict[str, Dict[str, Any]] = {}
    for idx, entry in enumerate(catalog, 1):
        mk = str(entry["key"])
        item_num = int(entry.get("item") or idx)
        code = str(entry.get("code") or mk)
        q_typ = typical_qty_by_key.get(mk, 0.0)
        if q_typ == 0.0 and "defaultQty" in entry:
            q_typ = float(entry["defaultQty"])
        q_quoted = quote_qty_by_key.get(mk, 0.0)
        q_base = float(entry.get("baseQty") or 0.0)
        delta = round(q_quoted - q_typ, 2)

        forced = str(entry.get("forceStatus") or "").strip()
        if forced:
            status = forced
        elif q_quoted == 0 and q_typ > 0:
            status = "FALTANDO"
        elif abs(delta) < 0.01:
            status = "OK"
        elif delta > 0:
            status = "A_MAIS"
        else:
            status = "FALTANDO"

        areas_dict = {ak: round(av, 1) for ak, av in sorted(typical_areas_by_key.get(mk, {}).items())}
        rec = {
            "item": item_num,
            "key": mk,
            "spotTag": f"HK-{item_num:02d} {code}",
            "lote": str(entry.get("lot") or entry.get("lote") or ""),
            "lpItem": str(entry.get("baseRef") or entry.get("lp") or ""),
            "code": code,
            "desc": str(entry.get("desc") or ""),
            "unit": str(entry.get("unit") or "pç"),
            "specialService": bool(entry.get("specialService", False)),
            "qtdQuoted": round(q_quoted, 2),
            "qtdBase": round(q_base, 2),
            "qtdTypical": round(q_typ, 2),
            "delta": delta,
            "qtdCompra": entry.get("recommendedBuy", entry.get("qtdCompra", 0)),
            "status": status,
            "note": str(entry.get("note") or ""),
            "origin": str(entry.get("origin") or ""),
            "destination": str(entry.get("destination") or ""),
            "reason": str(entry.get("reason") or ""),
            "areas": areas_dict,
            "typicalRefs": typical_by_key.get(mk, []),
            "quoteRefs": [
                {
                    "itemNo": q["itemNo"],
                    "page": q["page"],
                    "relPath": q["relPath"],
                    "qty": q["qty"],
                    "codeRaw": q["codeRaw"],
                    "normBbox": q["normBbox"],
                    "bbox": q["bbox"],
                }
                for q in quote_by_key.get(mk, [])
            ],
        }
        audit_items.append(rec)
        item_by_key[mk] = rec

    counts: Dict[str, int] = defaultdict(int)
    for it in audit_items:
        counts[it["status"]] += 1

    # Build 2D sheet specs for _render_evidence_crops
    p2d_docs: List[Dict[str, Any]] = []
    proc_pages_by_rel: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for pg_obj in all_process_pages:
        proc_pages_by_rel[pg_obj["relPath"]].append(pg_obj)
    elec_pages_by_rel: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for pg_obj in all_elec_pages:
        elec_pages_by_rel[pg_obj["relPath"]].append(pg_obj)

    for did in sorted(matched_docs.keys()):
        rp, dc, dcfg = matched_docs[did]
        parser_kind = str(dcfg.get("parser") or "process").lower()
        doc_title = str(dcfg.get("title") or dc)
        if parser_kind == "electrical":
            pgs = elec_pages_by_rel.get(rp, [])
            if not pgs:
                continue
            sheet_pages = []
            for pg_obj in sorted(pgs, key=lambda x: x["page"]):
                spots = []
                for b in pg_obj["bom"]:
                    if not b.get("normBbox"):
                        continue
                    spots.append(
                        {
                            "tag": b["codeRaw"] or f"#{b['item']}",
                            "kind": "hookup",
                            "status": "OK",
                            "meaning": f"{b['desc']} ({b['dim']}) · Qty={b['geral']}",
                            "normBbox": b["normBbox"],
                            "bbox": b["bbox"],
                        }
                    )
                for ins in pg_obj["instruments"]:
                    if not ins.get("normBbox") or not ins.get("tag") or ins["tag"] == "-":
                        continue
                    m_tg = tag_re.search(ins["tag"])
                    sp_lbl = m_tg.group(0).upper() if m_tg else ins["tag"].upper()
                    spots.append(
                        {
                            "tag": sp_lbl,
                            "kind": "inst",
                            "status": "OK",
                            "meaning": f"Typical ({ins.get('loc') or pg_obj.get('title', '')})",
                            "normBbox": ins["normBbox"],
                            "bbox": ins["bbox"],
                        }
                    )
                sheet_pages.append({"page": pg_obj["page"], "hotspots": spots})
            p2d_docs.append(
                {
                    "rel_path": rp,
                    "doc_code": dc,
                    "doc_title": doc_title,
                    "p2dGroup": p2d_group,
                    "targetMaxDim": float(dcfg.get("targetMaxDim") or 2400.0),
                    "pagesSpec": sheet_pages,
                }
            )
            continue

        pgs = proc_pages_by_rel.get(rp, [])
        if not pgs:
            continue
        sheet_pages = []
        for pg_obj in sorted(pgs, key=lambda x: x["page"]):
            spots = []
            for b in pg_obj["bom"]:
                if not b.get("normBbox"):
                    continue
                hk = item_by_key.get(b["key"])
                st = hk["status"] if hk else "OK"
                sp_tag = hk["spotTag"] if hk else f"#{b['item']} {b['codeRaw']}"
                q_lbl = labels.get("quoteLabel") or "Quote"
                spots.append(
                    {
                        "tag": sp_tag,
                        "kind": "hookup",
                        "hookupItem": hk["item"] if hk else None,
                        "status": st,
                        "meaning": f"{b['desc']} · Typical={b['geral']}" + (f" · {q_lbl}={hk['qtdQuoted']:g}" if hk else ""),
                        "normBbox": b["normBbox"],
                        "bbox": b["bbox"],
                    }
                )
            for ins in pg_obj["instruments"]:
                if not ins.get("normBbox") or not ins.get("tag") or ins["tag"] == "-":
                    continue
                m_tg = tag_re.search(ins["tag"])
                if not m_tg:
                    continue
                spots.append(
                    {
                        "tag": m_tg.group(0).upper(),
                        "kind": "inst",
                        "status": "OK",
                        "meaning": f"Instrument in typical ({ins.get('loc') or 'field'})",
                        "normBbox": ins["normBbox"],
                        "bbox": ins["bbox"],
                    }
                )
            sheet_pages.append({"page": pg_obj["page"], "hotspots": spots})
        p2d_docs.append(
            {
                "rel_path": rp,
                "doc_code": dc,
                "doc_title": doc_title,
                "p2dGroup": p2d_group,
                "targetMaxDim": float(dcfg.get("targetMaxDim") or 2600.0),
                "pagesSpec": sheet_pages,
            }
        )

    if quote_rel and quote_items:
        quote_doc_code = str(quote_cfg.get("docCode") or "QUOTE (Tubing)")
        quote_doc_title = str(quote_cfg.get("docTitle") or "Supplier Quote — Tubing & Fittings")
        quote_by_pg: Dict[int, List[Dict[str, Any]]] = defaultdict(list)
        for q in quote_items:
            if not q.get("normBbox"):
                continue
            hk = item_by_key.get(q["key"])
            st = hk["status"] if hk else "OK"
            sp_tag = hk["spotTag"] if hk else f"QUOTE #{q['itemNo']} {q['codeRaw']}"
            quote_by_pg[q["page"]].append(
                {
                    "tag": sp_tag,
                    "kind": "hookup",
                    "hookupItem": hk["item"] if hk else None,
                    "quoteItemNo": q["itemNo"],
                    "status": st,
                    "meaning": (
                        f"Quote #{q['itemNo']} ({q['codeRaw']}): Qty={q['qty']:g}"
                        + (f" · Typical={hk['qtdTypical']:g} · Δ={hk['delta']:+g}" if hk else "")
                    ),
                    "normBbox": q["normBbox"],
                    "bbox": q["bbox"],
                }
            )
        p2d_docs.append(
            {
                "rel_path": quote_rel,
                "doc_code": quote_doc_code,
                "doc_title": quote_doc_title,
                "p2dGroup": p2d_group,
                "targetMaxDim": float(quote_cfg.get("targetMaxDim") or 2200.0),
                "pagesSpec": [{"page": p, "hotspots": quote_by_pg[p]} for p in sorted(quote_by_pg.keys())],
            }
        )

    # Build per-sensor dossier keyed by normalized tag
    sensor_dossier: Dict[str, Dict[str, Any]] = {}

    def _register_sensor_typical(pg_obj: Dict[str, Any]) -> None:
        short_doc = str(pg_obj.get("shortDoc") or pg_obj.get("docId") or pg_obj["docCode"])
        kind_lbl = str(pg_obj.get("kind") or "Typical")
        default_title = str(pg_obj.get("defaultTitle") or "Typical")
        pg_bom = []
        for b in pg_obj["bom"]:
            hk = item_by_key.get(b["key"])
            pg_bom.append(
                {
                    "item": b["item"],
                    "code": hk["code"] if hk else (b.get("codeRaw") or b["key"]),
                    "memCode": b.get("codeRaw") or "",
                    "desc": b["desc"],
                    "dim": b["dim"],
                    "parcial": b.get("parcial") or "",
                    "geral": b.get("geral") or "",
                    "specialService": bool(hk["specialService"]) if hk else bool(pg_obj.get("specialService")),
                    "hookupItem": hk["item"] if hk else None,
                }
            )
        for ins in pg_obj["instruments"]:
            raw_tg = (ins.get("tag") or "").strip()
            if not raw_tg or raw_tg == "-":
                continue
            loc = (ins.get("loc") or "").strip()
            pid = (ins.get("pid") or "").strip()
            obs = (ins.get("obs") or "").strip()
            if not pid and obs and pid_note_re and pid_note_re.search(obs):
                pid = obs
            for tk in expand_tag_keys(raw_tg, tag_re=tag_re):
                entry = sensor_dossier.setdefault(
                    tk,
                    {
                        "rawTags": [],
                        "locacao": "",
                        "areaCode": "",
                        "areaLabel": "",
                        "pid": "",
                        "specialService": False,
                        "typicals": [],
                    },
                )
                if raw_tg not in entry["rawTags"]:
                    entry["rawTags"].append(raw_tg)
                if loc and loc != "-" and not entry["locacao"]:
                    entry["locacao"] = loc
                if not entry["areaCode"]:
                    ac, al = infer_area_from_location(loc, raw_tg, resolved_spec)
                    if ac:
                        entry["areaCode"] = ac
                        entry["areaLabel"] = al
                if pid and pid != "-" and not entry["pid"]:
                    entry["pid"] = pid
                if pg_obj.get("specialService"):
                    entry["specialService"] = True
                if not any(t["shortDoc"] == short_doc and t["page"] == pg_obj["page"] for t in entry["typicals"]):
                    entry["typicals"].append(
                        {
                            "kind": kind_lbl,
                            "shortDoc": short_doc,
                            "docCode": pg_obj["docCode"],
                            "relPath": pg_obj["relPath"],
                            "page": pg_obj["page"],
                            "title": pg_obj.get("title") or default_title,
                            "specialService": bool(pg_obj.get("specialService")),
                            "bom": pg_bom,
                        }
                    )

    for pg_obj in all_process_pages:
        _register_sensor_typical(pg_obj)
    for pg_obj in all_elec_pages:
        _register_sensor_typical(pg_obj)

    labels["serviceEnabled"] = "true" if svc_cfg.get("enabled") else "false"
    labels["serviceLabel"] = str(svc_cfg.get("label") or labels.get("serviceLabel") or "Special Service")

    return {
        "specName": resolved_spec["name"],
        "summary": {
            "totalItems": len(audit_items),
            "okCount": counts["OK"],
            "missingCount": counts["FALTANDO"],
            "overOrSpecCount": counts["A_MAIS"] + counts["FORA_SPEC"] + counts["DOC_ERROR"],
            "ownerCount": counts["OWNER"],
            "sensorDossierCount": len(sensor_dossier),
            "vendorQuoteRelPath": quote_rel or "",
            "typicalDocs": [
                {
                    "id": did,
                    "shortDoc": str(v[2].get("shortLabel") or did),
                    "docCode": v[1],
                    "relPath": v[0],
                }
                for did, v in sorted(matched_docs.items())
            ],
            "labels": labels,
        },
        "items": audit_items,
        "sensorDossier": sensor_dossier,
        "p2dDocs": p2d_docs,
    }
