"""Generic vector/annotation PDF table extraction for hook-up typicals and supplier quotes."""

from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

import pymupdf

from .hookup_spec import (
    DEFAULT_ELECTRICAL_LAYOUT,
    DEFAULT_PROCESS_LAYOUT,
    DEFAULT_QUOTE_LAYOUT,
    canonical_bom_key,
    compile_tag_re,
    norm_code,
    parse_num,
)
from .paths import long_path


def rect_to_norm(pg: pymupdf.Page, rect: pymupdf.Rect) -> Optional[List[float]]:
    r = pymupdf.Rect(rect)
    if pg.rotation != 0:
        r = r * pg.rotation_matrix
    pw = pg.rect.width or 1.0
    ph = pg.rect.height or 1.0
    nx0 = max(0.0, min(1.0, (r.x0 - pg.rect.x0) / pw))
    ny0 = max(0.0, min(1.0, (r.y0 - pg.rect.y0) / ph))
    nx1 = max(0.0, min(1.0, (r.x1 - pg.rect.x0) / pw))
    ny1 = max(0.0, min(1.0, (r.y1 - pg.rect.y0) / ph))
    if nx1 <= nx0 or ny1 <= ny0:
        return None
    return [round(nx0, 5), round(ny0, 5), round(nx1, 5), round(ny1, 5)]


def _in_range(val: float, rng: List[float]) -> bool:
    return float(rng[0]) <= val < float(rng[1])


def _dedup_hlines(values: List[float], min_gap: float = 4.0) -> List[float]:
    out: List[float] = []
    for yv in sorted(set(values)):
        if not out or (yv - out[-1]) >= min_gap:
            out.append(yv)
    return out


def parse_typical_pdf(
    abs_pdf: str,
    rel_path: str,
    doc_code: str,
    *,
    spec: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    doc_id: str = "",
) -> List[Dict[str, Any]]:
    """Extract CAD-gridline-snapped BOM rows, instrument rows, and notes from process/pneumatic typical PDFs."""
    cfg = dict(DEFAULT_PROCESS_LAYOUT)
    if spec and isinstance((spec.get("layouts") or {}).get("process"), dict):
        cfg.update(spec["layouts"]["process"])
    if isinstance(layout, dict):
        cfg.update(layout)

    svc_cfg = (spec or {}).get("specialService") or {}
    svc_pat = str(svc_cfg.get("noteRegex") or "")
    svc_re = re.compile(svc_pat, re.IGNORECASE) if svc_pat else None

    start_page = 1 if cfg.get("skipFirstPage", True) else 0
    right_min_x = float(cfg["rightMinX"])
    bom_kw = str(cfg["bomHeaderKeyword"]).upper()
    inst_kw = str(cfg["instHeaderKeyword"]).upper()
    valve_kw = str(cfg["valveHeaderKeyword"]).upper()
    loc_kw = str(cfg["locHeaderKeyword"]).upper()
    pid_kw = str(cfg["pidHeaderKeyword"]).upper()
    obs_kw = str(cfg["obsHeaderKeyword"]).upper()
    notes_kw = str(cfg["notesHeaderKeyword"]).upper()

    doc = pymupdf.open(long_path(abs_pdf))
    pages_out: List[Dict[str, Any]] = []
    try:
        for pno in range(start_page, len(doc)):
            pg = doc[pno]
            annots = []
            for a in (pg.annots() or []):
                c = re.sub(r"\s+", " ", (a.info or {}).get("content", "")).strip()
                if c:
                    annots.append((a.rect.y0, a.rect.x0, a.rect.y1, a.rect.x1, c, a.rect))
            right = [x for x in annots if x[1] >= right_min_x]
            if not right:
                continue

            y_mat = min([x[0] for x in right if x[4].upper() == bom_kw], default=float(cfg["defaultMatY"]))
            y_inst = min(
                [x[0] for x in right if inst_kw in x[4].upper() and x[1] >= float(cfg["instMinX"]) - 10.0],
                default=float(cfg["defaultInstY"]),
            )
            y_notas = min([x[0] for x in right if x[4].upper().startswith(notes_kw)], default=float(cfg["defaultNotesY"]))
            y_tb = float(cfg["footerY"])

            bom_hlines_raw: List[float] = []
            tbl_x0 = float(cfg["defaultTblX0"])
            tbl_x1 = float(cfg["defaultTblX1"])
            for d in pg.get_drawings():
                dr = d["rect"]
                if (
                    float(cfg["tblMinX0"]) <= dr.x0 <= float(cfg["tblMaxX0"])
                    and float(cfg["tblMinX1"]) <= dr.x1 <= float(cfg["tblMaxX1"])
                    and dr.y0 < y_inst
                ):
                    tbl_x0, tbl_x1 = dr.x0, dr.x1
                    bom_hlines_raw.append(round(dr.y0, 2))
                    bom_hlines_raw.append(round(dr.y1, 2))
            bom_hlines = _dedup_hlines(bom_hlines_raw, 4.0)

            bom_annots = [x for x in right if (y_mat + 14) <= x[0] < (y_inst - 4)]
            item_anchors = sorted(
                [(x[0], int(x[4])) for x in bom_annots if x[1] < float(cfg["itemMaxX"]) and x[4].isdigit()],
                key=lambda t: t[0],
            )
            bom_rows: List[Dict[str, Any]] = []
            for idx, (ya, ino) in enumerate(item_anchors):
                y_lo = ya - 5
                y_hi = (item_anchors[idx + 1][0] - 5) if idx + 1 < len(item_anchors) else (y_inst - 4)
                band = sorted(
                    [x for x in bom_annots if y_lo <= x[0] < y_hi],
                    key=lambda t: (round(t[0] / 4), t[1]),
                )
                dim = " ".join(x[4] for x in band if _in_range(x[1], cfg["dimRange"])).strip()
                desc = " ".join(x[4] for x in band if _in_range(x[1], cfg["descRange"])).strip()
                cod = " ".join(x[4] for x in band if _in_range(x[1], cfg["codeRange"])).strip()
                parc = " ".join(x[4] for x in band if _in_range(x[1], cfg["partialRange"])).strip()
                ger = " ".join(x[4] for x in band if x[1] >= float(cfg["totalMinX"])).strip()
                if not desc and not cod:
                    continue

                item_yc = ya + 6.0
                above = [hl for hl in bom_hlines if hl <= item_yc]
                below = [hl for hl in bom_hlines if hl > item_yc]
                if above and below and (below[0] - above[-1]) <= float(cfg["maxRowHeight"]):
                    ry0, ry1 = above[-1] + 0.6, below[0] - 0.6
                elif below:
                    ry1 = below[0] - 0.6
                    ry0 = ry1 - float(cfg["fallbackRowHeight"])
                else:
                    ry0, ry1 = min(x[0] for x in band) - 1.0, max(x[2] for x in band) + 1.0

                row_rect = pymupdf.Rect(tbl_x0 + 0.5, ry0, tbl_x1 - 0.5, ry1)
                nb = rect_to_norm(pg, row_rect)
                bbox_str = f"{row_rect.x0:.1f},{row_rect.y0:.1f},{row_rect.x1:.1f},{row_rect.y1:.1f}"
                key = canonical_bom_key(doc_code, pno + 1, desc, dim, cod, spec=spec, doc_id=doc_id)
                ger_low = ger.lower()
                unit = "m" if ("m" in ger_low and "pç" not in ger_low and "pc" not in ger_low) else "pç"
                bom_rows.append(
                    {
                        "item": ino,
                        "key": key,
                        "dim": dim,
                        "desc": desc,
                        "codeRaw": cod,
                        "parcial": parc,
                        "geral": ger,
                        "qty": parse_num(ger),
                        "unit": unit,
                        "normBbox": nb,
                        "bbox": bbox_str,
                    }
                )

            hdr = [x for x in right if abs(x[0] - y_inst) <= 8]
            x_valv = next((x[1] for x in hdr if valve_kw in x[4].upper()), float(cfg["defaultValveX"]))
            x_loc = next((x[1] for x in hdr if loc_kw in x[4].upper()), float(cfg["defaultLocX"]))
            x_pid = next((x[1] for x in hdr if pid_kw in x[4].upper()), float(cfg["defaultPidX"]))
            x_obs = next((x[1] for x in hdr if obs_kw in x[4].upper()), float(cfg["defaultObsX"]))
            has_pid_hdr = any(pid_kw in h[4].upper() for h in hdr)

            inst_annots = sorted(
                [x for x in right if (y_inst + 10) <= x[0] < (y_notas - 4) and x[1] >= float(cfg["instMinX"])],
                key=lambda t: (t[0], t[1]),
            )
            irows_raw: List[List[Any]] = []
            for x in inst_annots:
                if irows_raw and abs(x[0] - irows_raw[-1][0]) <= 7:
                    irows_raw[-1][1].append(x)
                else:
                    irows_raw.append([x[0], [x]])

            instruments: List[Dict[str, Any]] = []
            for _, grp in irows_raw:
                grp.sort(key=lambda t: t[1])
                tag_items = [x for x in grp if x[1] < x_valv - 5]
                tag = " ".join(x[4] for x in tag_items).strip()
                loc = " ".join(x[4] for x in grp if (x_loc - 10) <= x[1] < (x_pid - 10)).strip()
                pid = " ".join(x[4] for x in grp if (x_pid - 10) <= x[1] < (x_obs - 10)).strip() if has_pid_hdr else ""
                obs = " ".join(x[4] for x in grp if x[1] >= (x_obs - 15)).strip()
                t_rect = None
                if tag_items:
                    t_rect = pymupdf.Rect(
                        min(x[1] for x in tag_items),
                        min(x[0] for x in tag_items),
                        max(x[3] for x in tag_items),
                        max(x[2] for x in tag_items),
                    )
                if tag or loc:
                    instruments.append(
                        {
                            "tag": tag,
                            "loc": loc,
                            "pid": pid,
                            "obs": obs,
                            "normBbox": rect_to_norm(pg, t_rect) if t_rect else None,
                            "bbox": f"{t_rect.x0:.1f},{t_rect.y0:.1f},{t_rect.x1:.1f},{t_rect.y1:.1f}" if t_rect else "",
                        }
                    )

            notes = [
                x[4]
                for x in sorted([x for x in right if (y_notas + 8) <= x[0] < y_tb], key=lambda t: (t[0], t[1]))
            ]
            special_svc = any(svc_re.search(n) for n in notes) if svc_re else False
            pages_out.append(
                {
                    "docCode": doc_code,
                    "docId": doc_id,
                    "relPath": rel_path,
                    "page": pno + 1,
                    "specialService": special_svc,
                    "bom": bom_rows,
                    "instruments": instruments,
                    "notes": notes,
                }
            )
    finally:
        doc.close()
    return pages_out


def parse_electrical_typical_pdf(
    abs_pdf: str,
    rel_path: str,
    doc_code: str,
    *,
    spec: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    doc_id: str = "",
) -> List[Dict[str, Any]]:
    """Extract electrical/instrumentation hook-up typicals (portrait or rotated pages)."""
    cfg = dict(DEFAULT_ELECTRICAL_LAYOUT)
    if spec and isinstance((spec.get("layouts") or {}).get("electrical"), dict):
        cfg.update(spec["layouts"]["electrical"])
    if isinstance(layout, dict):
        cfg.update(layout)

    tag_re = compile_tag_re(spec)
    start_page = 1 if cfg.get("skipFirstPage", True) else 0
    fallback_prefix = re.sub(r"[^A-Za-z0-9_-]+", "", (doc_id or doc_code or "ELEC").upper()) or "ELEC"
    skip_tags = {str(t).upper() for t in (cfg.get("skipTags") or [])}
    bom_kw = str(cfg["bomHeaderKeyword"]).upper()
    hy_min, hy_max = float(cfg["hlineYRange"][0]), float(cfg["hlineYRange"][1])

    doc = pymupdf.open(long_path(abs_pdf))
    pages_out: List[Dict[str, Any]] = []
    try:
        for pno in range(start_page, len(doc)):
            pg = doc[pno]
            pw = pg.rect.width or 1.0
            ph = pg.rect.height or 1.0
            rm = pg.rotation_matrix if pg.rotation else pymupdf.Matrix(1, 0, 0, 1, 0, 0)
            ann: List[Tuple[float, float, float, float, str, pymupdf.Rect]] = []
            for a in (pg.annots() or []):
                c = re.sub(r"\s+", " ", (a.info or {}).get("content", "")).strip()
                if not c:
                    continue
                r = (a.rect * rm) if pg.rotation else pymupdf.Rect(a.rect)
                ann.append((r.y0, r.x0, r.y1, r.x1, c, r))
            if not ann:
                continue

            def _vis_norm(rc: pymupdf.Rect) -> Optional[List[float]]:
                nx0 = max(0.0, min(1.0, (rc.x0 - pg.rect.x0) / pw))
                ny0 = max(0.0, min(1.0, (rc.y0 - pg.rect.y0) / ph))
                nx1 = max(0.0, min(1.0, (rc.x1 - pg.rect.x0) / pw))
                ny1 = max(0.0, min(1.0, (rc.y1 - pg.rect.y0) / ph))
                if nx1 <= nx0 or ny1 <= ny0:
                    return None
                return [round(nx0, 5), round(ny0, 5), round(nx1, 5), round(ny1, 5)]

            bom_hlines_raw: List[float] = []
            default_x0 = float(cfg["defaultTblX0"])
            default_x1 = float(cfg["defaultTblX1"])
            tbl_x0, tbl_x1 = default_x0, default_x1
            for d in pg.get_drawings():
                dr = (d["rect"] * rm) if pg.rotation else pymupdf.Rect(d["rect"])
                if abs(dr.y1 - dr.y0) < 2.0 and (dr.x1 - dr.x0) > float(cfg["minHlineWidth"]) and hy_min <= dr.y0 <= hy_max:
                    tbl_x0 = min(tbl_x0, dr.x0) if tbl_x0 != default_x0 else dr.x0
                    tbl_x1 = max(tbl_x1, dr.x1) if tbl_x1 != default_x1 else dr.x1
                    bom_hlines_raw.append(round(dr.y0, 2))
            bom_hlines = _dedup_hlines(bom_hlines_raw, 4.0)

            title = (
                " · ".join(x[4] for x in sorted(ann) if x[0] < 80 and len(x[4]) > 3).strip()
                or str(cfg["defaultTitle"])
            )

            y_bom_hdr = max(
                [x[0] for x in ann if x[4].upper() == bom_kw and x[0] > float(cfg["bomHeaderMinY"])],
                default=float(cfg["defaultBomHeaderY"]),
            )
            item_nums = sorted(
                [
                    (x[0], int(x[4]), x[5])
                    for x in ann
                    if x[1] < float(cfg["itemMaxX"]) and (y_bom_hdr - 200) <= x[0] < (y_bom_hdr - 5) and x[4].isdigit()
                ],
                key=lambda t: t[0],
                reverse=True,
            )
            bom_rows: List[Dict[str, Any]] = []
            for ya, ino, i_rc in item_nums:
                yc = (i_rc.y0 + i_rc.y1) / 2.0
                above = [hl for hl in bom_hlines if hl <= yc]
                below = [hl for hl in bom_hlines if hl > yc]
                if above and below and (below[0] - above[-1]) <= float(cfg["maxRowHeight"]):
                    ry0, ry1 = above[-1] + 0.6, below[0] - 0.6
                else:
                    ry0, ry1 = ya - 6.0, ya + 10.5
                band = [x for x in ann if (ry0 - 2.0) <= ((x[0] + x[2]) / 2.0) <= (ry1 + 2.0)]
                dim = " ".join(x[4] for x in sorted(band, key=lambda t: t[1]) if _in_range(x[1], cfg["dimRange"])).strip()
                desc = " ".join(x[4] for x in sorted(band, key=lambda t: (t[0], t[1])) if _in_range(x[1], cfg["descRange"])).strip()
                erp = " ".join(x[4] for x in sorted(band, key=lambda t: t[1]) if _in_range(x[1], cfg["erpRange"])).strip()
                cod = " ".join(x[4] for x in sorted(band, key=lambda t: t[1]) if _in_range(x[1], cfg["codeRange"])).strip()
                ger = " ".join(x[4] for x in sorted(band, key=lambda t: t[1]) if x[1] >= float(cfg["totalMinX"])).strip()
                if not desc and not cod:
                    continue
                rc = pymupdf.Rect(tbl_x0 + 0.5, ry0, tbl_x1 - 0.5, ry1)
                ger_low = ger.lower()
                unit = "m" if ("m" in ger_low and "pç" not in ger_low and "pc" not in ger_low) else "pç"
                bom_rows.append(
                    {
                        "item": ino,
                        "key": cod or f"{fallback_prefix}-P{pno + 1}-{ino}",
                        "dim": dim,
                        "desc": desc,
                        "erp": erp,
                        "codeRaw": cod,
                        "parcial": "1 pç",
                        "geral": ger,
                        "qty": parse_num(ger),
                        "unit": unit,
                        "normBbox": _vis_norm(rc),
                        "bbox": f"{rc.x0:.1f},{rc.y0:.1f},{rc.x1:.1f},{rc.y1:.1f}",
                    }
                )

            y_bom_top = (
                (min(hl for hl in bom_hlines if hl >= hy_min) - 2.0)
                if bom_hlines
                else ((min(x[0] for x in item_nums) - 12.0) if item_nums else 430.0)
            )
            instruments: List[Dict[str, Any]] = []

            def _parse_inst_block(x_min: float, x_max: float, x_loc: float, x_pid: float, y_min: float) -> None:
                blk = sorted(
                    [x for x in ann if x_min <= x[1] < x_max and y_min <= x[0] < y_bom_top],
                    key=lambda t: (t[0], t[1]),
                )
                irows: List[List[Any]] = []
                for x in blk:
                    if irows and abs(x[0] - irows[-1][0]) <= 6.5:
                        irows[-1][1].append(x)
                    else:
                        irows.append([x[0], [x]])
                for _, grp in irows:
                    grp.sort(key=lambda t: t[1])
                    tag_items = [x for x in grp if x[1] < x_loc]
                    tag = " ".join(x[4] for x in tag_items).strip()
                    loc = " ".join(x[4] for x in grp if x_loc <= x[1] < x_pid).strip()
                    pid = " ".join(x[4] for x in grp if x[1] >= x_pid).strip()
                    if not tag or tag.upper() in skip_tags:
                        continue
                    t_rc = None
                    if tag_items:
                        t_rc = pymupdf.Rect(
                            min(x[1] for x in tag_items),
                            min(x[0] for x in tag_items),
                            max(x[3] for x in tag_items),
                            max(x[2] for x in tag_items),
                        )
                    instruments.append(
                        {
                            "tag": tag,
                            "loc": loc,
                            "pid": pid,
                            "obs": "",
                            "normBbox": _vis_norm(t_rc) if t_rc else None,
                            "bbox": f"{t_rc.x0:.1f},{t_rc.y0:.1f},{t_rc.x1:.1f},{t_rc.y1:.1f}" if t_rc else "",
                        }
                    )

            rt = cfg.get("rightInstTable") or DEFAULT_ELECTRICAL_LAYOUT["rightInstTable"]
            _parse_inst_block(float(rt["xMin"]), float(rt["xMax"]), float(rt["xLoc"]), float(rt["xPid"]), float(rt["yMin"]))

            lt = cfg.get("leftInstTable") or DEFAULT_ELECTRICAL_LAYOUT["leftInstTable"]
            has_left_tbl = any(
                float(lt["xMin"]) <= x[1] < float(lt.get("detectMaxX", 150.0))
                and float(lt["yMin"]) <= x[0] < y_bom_top
                and tag_re.search(x[4])
                for x in ann
            )
            if has_left_tbl:
                _parse_inst_block(float(lt["xMin"]), float(lt["xMax"]), float(lt["xLoc"]), float(lt["xPid"]), float(lt["yMin"]))

            n_inst = len(instruments) or 1
            for b in bom_rows:
                q_tot = b["qty"]
                if q_tot > 0 and n_inst > 0:
                    per_u = q_tot / n_inst
                    if abs(per_u - round(per_u)) < 0.05 and round(per_u) >= 1:
                        b["parcial"] = f"{int(round(per_u))} {b['unit']}"
                    elif q_tot >= n_inst:
                        b["parcial"] = f"~{per_u:.1f} {b['unit']}"

            pages_out.append(
                {
                    "docCode": doc_code,
                    "docId": doc_id,
                    "relPath": rel_path,
                    "page": pno + 1,
                    "title": title,
                    "specialService": False,
                    "bom": bom_rows,
                    "instruments": instruments,
                    "notes": [],
                }
            )
    finally:
        doc.close()
    return pages_out


def parse_quote_pdf(
    abs_pdf: str,
    rel_path: str,
    *,
    spec: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    """Extract supplier quotation line items snapped to horizontal vector table lines."""
    cfg = dict(DEFAULT_QUOTE_LAYOUT)
    if spec and isinstance((spec.get("layouts") or {}).get("quote"), dict):
        cfg.update(spec["layouts"]["quote"])
    if isinstance(layout, dict):
        cfg.update(layout)

    min_w = float(cfg["minHlineWidth"])
    min_h = float(cfg["minRowHeight"])
    rx0, rx1 = float(cfg["rowXRange"][0]), float(cfg["rowXRange"][1])

    doc = pymupdf.open(long_path(abs_pdf))
    items: List[Dict[str, Any]] = []
    try:
        for pno, pg in enumerate(doc):
            drawings = pg.get_drawings()
            hlines = sorted(
                set(
                    round(d["rect"].y0, 1)
                    for d in drawings
                    if abs(d["rect"].y1 - d["rect"].y0) < 2 and (d["rect"].x1 - d["rect"].x0) > min_w
                )
            )
            words = pg.get_text("words")
            for y0, y1 in zip(hlines[:-1], hlines[1:]):
                if y1 - y0 < min_h:
                    continue
                rw = [w for w in words if (y0 - 1) <= (w[1] + w[3]) / 2.0 <= (y1 + 1)]
                it = "".join(w[4] for w in sorted(rw, key=lambda w: (w[1], w[0])) if w[0] < float(cfg["itemMaxX"])).strip()
                if not it.isdigit():
                    continue
                code = "".join(w[4] for w in sorted(rw, key=lambda w: (w[1], w[0])) if _in_range(w[0], cfg["codeRange"])).strip()
                desc = " ".join(w[4] for w in sorted(rw, key=lambda w: (w[1], w[0])) if _in_range(w[0], cfg["descRange"])).strip()
                qty_s = " ".join(w[4] for w in sorted(rw, key=lambda w: (w[1], w[0])) if _in_range(w[0], cfg["qtyRange"])).strip()
                row_rect = pymupdf.Rect(rx0, y0, rx1, y1)
                nb = rect_to_norm(pg, row_rect)
                items.append(
                    {
                        "itemNo": int(it),
                        "page": pno + 1,
                        "relPath": rel_path,
                        "codeRaw": code,
                        "key": norm_code(code, spec),
                        "qty": parse_num(qty_s),
                        "desc": desc,
                        "normBbox": nb,
                        "bbox": f"{row_rect.x0:.1f},{row_rect.y0:.1f},{row_rect.x1:.1f},{row_rect.y1:.1f}",
                    }
                )
    finally:
        doc.close()
    items.sort(key=lambda x: x["itemNo"])
    return items


_rect_to_norm = rect_to_norm
