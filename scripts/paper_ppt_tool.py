#!/usr/bin/env python3
"""论文转学术 PPT 轻量探底与渲染审计微工具 v4.1（单文件纯标准库核心）。"""
from __future__ import annotations
import argparse, hashlib, json, posixpath, re, shutil, struct, subprocess, sys, unicodedata, zipfile, zlib
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CORE_KEYS = ("case_id", "mode", "status", "deck", "evidence_map", "rendering", "change_records", "sources", "uncertainty", "limits")
SCHEMA_META = {"$schema", "$id", "$defs", "definitions", "additionalProperties", "allOf", "anyOf", "oneOf"}
COMMON_FONTS = {"arial", "calibri", "cambria", "times new roman", "helvetica", "simsun", "simhei", "microsoft yahei", "noto sans", "noto serif", "noto sans cjk sc", "dejavu sans", "liberation sans"}
_U = r"(?:%|℃|°C|×|个百分点|百分点|(?:ms|mW|mV|W|s|Hz|nm|μm|um|mm|cm|mL|uL|mg|kg|KB|MB|GB|BLEU|F1|AUC|RMSE|MAE|mA/cm2)\b)"
NUM_UNIT_RE = re.compile(rf"(?<![\d.,])\d{{1,3}}(?:,\d{{3}})*(?:\.\d+)?\s*{_U}|(?<![\d.,])\d+(?:\.\d+)?\s*{_U}")
_ATOM = r"[SA]?\d+(?:[-.]\d+)?(?:\([a-z]\)|[a-z])?(?:\s*[-–]\s*\([a-z]\))?"
_SEQ = rf"({_ATOM}(?:\s*(?:,\s*(?:and|&)|[-–,]|and|&|[、和与])\s*{_ATOM})*)"
FIG_PAT = re.compile(rf"(?:\b(?:Fig(?:ure)?s?|FIGs?)\.?|(?<![直方柱折线散点雷达热力])图(?!表|像|片|形|谱|例))\s*{_SEQ}", re.I)
TAB_PAT = re.compile(rf"(?:\b(?:Tab(?:le)?s?)\.?|(?<![图代])表(?!示|明|现|达|征|面))\s*{_SEQ}", re.I)
CJK_RE = re.compile(r"[\u4e00-\u9fff]")

def norm_text(text: str) -> str: return re.sub(r"([A-Za-z])-\s*\n\s*([A-Za-z])", r"\1\2", unicodedata.normalize("NFKC", str(text or "")).replace("\u00ad", ""))
def _get_c(d: dict, k: str): return d[k] if k in d else (d["constraints"].get(k) if isinstance(d.get("constraints"), dict) else None)
def parse_int(v) -> int | None: return None if isinstance(v, bool) or v is None else (v if isinstance(v, int) else (int(m.group(1)) if (m := re.fullmatch(r"\s*(\d+)\s*", str(v))) else None))
def parse_preserve(raw) -> list[int]: return [] if raw is None else list(dict.fromkeys(int(n) for it in (raw if isinstance(raw, list) else re.split(r"[,;\s]+", str(raw))) for n in re.findall(r"\d+", str(it))))
def _norm_zip(base: str, target: str) -> str: return posixpath.normpath(target.lstrip("/") if target.startswith("/") else f"{base}/{target}").lstrip("/")
def _add_fonts(root: ET.Element, fonts: set[str]) -> None: fonts.update(tf for fn in root.findall(".//a:latin", NS) + root.findall(".//a:ea", NS) if (tf := fn.attrib.get("typeface", "")) and not tf.startswith("+"))
def _has_ea(root: ET.Element) -> bool: return any((e.attrib.get("typeface") or "").strip() and not e.attrib.get("typeface", "").startswith("+") for e in root.findall(".//a:ea", NS))

def canonical_ref(ref: str) -> str:
    s = re.sub(r"\s+", " ", norm_text(ref).strip())
    for pat, pfx in ((r"^(?:Fig(?:ure)?s?|FIGs?|图)\.?\s*([SA]?\d+(?:[-.]\d+)?)(?:\s*\(([a-z])\)|\s*([a-z]))?$", "Fig. "), (r"^(?:Tab(?:le)?s?|表)\.?\s*([SA]?\d+(?:[-.]\d+)?)(?:\s*\(([a-z])\)|\s*([a-z]))?$", "Table ")):
        if (m := re.match(pat, s, re.I)): return f"{pfx}{m.group(1).upper() if m.group(1)[0].isalpha() else m.group(1)}{(m.group(2) or m.group(3) or '').lower()}"
    return s
def base_ref(ref: str) -> str: c = canonical_ref(ref); return f"{m.group(1)} {m.group(2)}" if (m := re.match(r"^(Fig\.|Table)\s+([SA]?\d+(?:[-.]\d+)?)[a-z]$", c)) else c
def load_case_json(in_dir: Path) -> tuple[dict, str | None]:
    p = in_dir / "case.json"
    if not p.exists(): return {}, None
    try: d = json.loads(p.read_text(encoding="utf-8-sig")); return (d, None) if isinstance(d, dict) else ({}, "case.json 根节点不是 JSON 对象")
    except Exception as exc: return {}, f"case.json 解析失败: {exc}"

def extract_refs(text: str) -> tuple[set[str], set[str]]:
    clean = norm_text(text)
    def _from(pat: re.Pattern, pfx: str) -> set[str]:
        out: set[str] = set()
        for m in pat.finditer(clean):
            for part in (p.strip() for p in re.split(r"\s*(?:,\s*(?:and|&)|,|and|&|[、和与])\s*", m.group(1), flags=re.I) if p.strip()):
                if (sm := re.fullmatch(r"([SA]?\d+)\s*\(([a-z])\)\s*[-–]\s*\(([a-z])\)", part, re.I)) and ord(sm.group(2).lower()) <= ord(sm.group(3).lower()):
                    out.update(canonical_ref(f"{pfx}{sm.group(1)}{chr(ch)}") for ch in range(ord(sm.group(2).lower()), ord(sm.group(3).lower()) + 1))
                elif (rm := re.fullmatch(r"([SA]?)(\d+)\s*[-–]\s*([SA]?)(\d+)", part, re.I)):
                    p1, n1, p2, n2 = rm.group(1).upper(), int(rm.group(2)), rm.group(3).upper(), int(rm.group(4))
                    if p1 == p2 and n1 < n2 <= n1 + 20: out.update(canonical_ref(f"{pfx}{p1}{n}") for n in range(n1, n2 + 1))
                    else: out.add(canonical_ref(f"{pfx}{p1}{n1}-{p2}{n2}"))
                elif re.fullmatch(r"[SA]?\d+(?:[-.]\d+)?(?:\([a-z]\)|[a-z])?", part, re.I): out.add(canonical_ref(pfx + part))
        return out
    return _from(FIG_PAT, "Fig. "), _from(TAB_PAT, "Table ")

def _walk_keys(obj, defs: dict, seen: set[str]) -> list[str]:
    if isinstance(obj, list): return list(dict.fromkeys(str(v) for f in obj if (v := (f.get("name") or f.get("field") or f.get("key") if isinstance(f, dict) else f))))
    if not isinstance(obj, dict): return []
    if isinstance(obj.get("$ref"), str): rn = obj["$ref"].split("/")[-1]; return _walk_keys(defs[rn], defs, seen | {rn}) if rn in defs and rn not in seen else []
    keys = [k for c in ("allOf", "anyOf", "oneOf") if isinstance(obj.get(c), list) for sub in obj[c] for k in _walk_keys(sub, defs, seen)]
    if isinstance(obj.get("schema"), (dict, list)): keys.extend(_walk_keys(obj["schema"], defs, seen))
    for lk in ("fields", "required_fields"):
        if lk in obj: keys.extend(_walk_keys(obj[lk], defs, seen))
    if isinstance(obj.get("required"), list): keys.extend(str(x) for x in obj["required"])
    elif isinstance(obj.get("properties"), dict): keys.extend(str(k) for k in obj["properties"])
    elif not keys: keys.extend(k for k in obj if k not in (SCHEMA_META | {"type", "title", "description", "version", "$ref", "properties", "required", "items"}))
    return list(dict.fromkeys(keys))

def extract_contract_keys(case_data: dict) -> list[str]:
    obj = next((case_data[k] for k in ("output_contract", "result_schema", "expected_output", "contract") if isinstance(case_data.get(k), (dict, list))), None)
    if obj is None: return []
    defs = {k: v for r in ([obj, obj.get("schema")] if isinstance(obj, dict) else []) if isinstance(r, dict) for dk in ("$defs", "definitions") if isinstance(r.get(dk), dict) for k, v in r[dk].items()}
    return _walk_keys(obj, defs, set())

def find_schema_pollution(obj, path: str = "") -> list[str]:
    if isinstance(obj, dict): return [c for k, v in obj.items() for c in ([f"{path}.{k}" if path else str(k)] if k in SCHEMA_META or (k in ("properties", "required") and obj.get("type") == "object") else []) + find_schema_pollution(v, f"{path}.{k}" if path else str(k))]
    return [c for i, v in enumerate(obj) for c in find_schema_pollution(v, f"{path}[{i}]")] if isinstance(obj, list) else []

def probe_png(png_path: Path) -> dict:
    if not png_path.exists() or png_path.stat().st_size == 0: return {"corrupt": True, "blank": False, "reason": "0 字节或不存在"}
    data = png_path.read_bytes()
    if len(data) < 33 or data[:8] != b"\x89PNG\r\n\x1a\n": return {"corrupt": True, "blank": False, "reason": "PNG 头损坏"}
    pos, w, h, bd, ct, idat = 8, 0, 0, 8, 2, bytearray()
    while pos + 12 <= len(data):
        clen, ctype = struct.unpack(">I", data[pos:pos + 4])[0], data[pos + 4:pos + 8]; cdata = data[pos + 8:pos + 8 + clen]; pos += 12 + clen
        if ctype == b"IHDR" and len(cdata) >= 13: w, h, bd, ct = struct.unpack(">IIBB", cdata[:10])
        elif ctype == b"IDAT": idat.extend(cdata)
        elif ctype == b"IEND": break
    if w <= 0 or h <= 0 or not idat: return {"corrupt": True, "blank": False, "reason": "缺 IHDR/IDAT"}
    try: raw = zlib.decompress(bytes(idat))
    except Exception as exc: return {"corrupt": True, "blank": False, "reason": f"IDAT 解压失败: {exc}"}
    bpp = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}.get(ct)
    if bd != 8 or not bpp or len(raw) < h * (w * bpp + 1): return {"corrupt": bool(bpp and len(raw) < h * (w * bpp + 1)), "blank": False}
    try: from PIL import Image; pxs = list(Image.open(png_path).convert("RGB").resize((48, 48)).getdata())
    except Exception: stride = w * bpp; pxs = [(row[x * bpp], row[x * bpp + 1], row[x * bpp + 2]) if bpp >= 3 else (row[x * bpp],) * 3 for y in range(0, h, max(1, h // 32)) for row in [raw[y * (stride + 1) + 1:(y + 1) * (stride + 1)]] for x in range(0, w, max(1, w // 32))] if all(raw[y * (stride + 1)] == 0 for y in range(0, h, max(1, h // 32))) else []
    if not pxs: return {"corrupt": False, "blank": False}
    bg = pxs[0]; ratio = sum(1 for px in pxs if max(abs(px[0] - bg[0]), abs(px[1] - bg[1]), abs(px[2] - bg[2])) > 12) / len(pxs)
    return {"corrupt": False, "blank": ratio < 0.005 and (all(c >= 245 for c in bg) or all(c <= 10 for c in bg)), "non_bg_ratio": round(ratio, 4)}

def _ordered_slides(zf: zipfile.ZipFile, names: list[str]) -> list[str]:
    if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
        proot, rroot = ET.fromstring(zf.read("ppt/presentation.xml")), ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rmap = {el.attrib.get("Id", ""): _norm_zip("ppt", el.attrib.get("Target", "")) for el in rroot}
        if (ordered := [rmap[rid] for s in proot.findall(".//p:sldIdLst/p:sldId", NS) if (rid := s.attrib.get(f"{{{NS['r']}}}id", "")) in rmap and rmap[rid] in names]): return ordered
    return sorted([n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)], key=lambda s: int(re.search(r"(\d+)", s).group(1)))

def inspect_pptx_ooxml(pptx_path: Path) -> dict:
    info = {"valid": False, "slide_count": 0, "visible_slide_count": 0, "layouts": [], "master_count": 0, "fonts": [], "slides": []}
    if not pptx_path.exists(): return info
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = zf.namelist(); slide_files = _ordered_slides(zf, names); fonts: set[str] = set(); master_ea = False
            for lf in sorted(n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)):
                root = ET.fromstring(zf.read(lf)); cs = root.find("p:cSld", NS); info["layouts"].append(cs.attrib.get("name", Path(lf).stem) if cs is not None else Path(lf).stem); _add_fonts(root, fonts)
            master_files = [n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n)]
            for mf in master_files: mr = ET.fromstring(zf.read(mf)); _add_fonts(mr, fonts); master_ea = master_ea or _has_ea(mr)
            for idx, sf in enumerate(slide_files, 1):
                root = ET.fromstring(zf.read(sf)); hidden = root.attrib.get("show") == "0"; _add_fonts(root, fonts)
                tbl_ps = {id(p) for tbl in root.findall(".//a:tbl", NS) for p in tbl.findall(".//a:p", NS)}; all_p, body_p = [], []
                for p in root.findall(".//a:p", NS):
                    if (pt := "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()):
                        all_p.append(pt)
                        if id(p) not in tbl_ps: body_p.append(pt)
                rels_file, notes_text = f"ppt/slides/_rels/{Path(sf).name}.rels", ""
                if rels_file in names:
                    for rel in ET.fromstring(zf.read(rels_file)):
                        if "notesslide" in rel.attrib.get("Type", "").lower() and (nf := _norm_zip("ppt/slides", rel.attrib.get("Target", ""))) in names:
                            notes_text = " ".join("".join(t.text or "" for t in p.findall(".//a:t", NS)).strip() for p in ET.fromstring(zf.read(nf)).findall(".//a:p", NS)).strip(); break
                joined = "\n".join(all_p); figs, tabs = extract_refs(joined); pic_cnt, tbl_cnt = len(root.findall(".//p:pic", NS)), len(root.findall(".//a:tbl", NS))
                t_sha = hashlib.sha256(re.sub(r"\s+", " ", joined).strip().encode("utf-8")).hexdigest()[:16]
                n_sha = hashlib.sha256(re.sub(r"\s+", " ", notes_text).strip().encode("utf-8")).hexdigest()[:12]
                info["slides"].append({
                    "index": idx, "hidden": hidden, "title": body_p[0] if body_p else (all_p[0] if all_p else ""), "para_count": len(body_p), "table_count": tbl_cnt, "pic_count": pic_cnt,
                    "char_count": len(joined), "has_notes": bool(notes_text), "cjk_missing_ea": bool(CJK_RE.search(joined)) and not (_has_ea(root) or master_ea), "text_sha256": t_sha,
                    "composite_sha256": hashlib.sha256(f"{t_sha}|{pic_cnt}|{tbl_cnt}|{int(hidden)}|{n_sha}".encode()).hexdigest()[:16], "paragraphs": all_p, "preview": joined[:200],
                    "numbers": NUM_UNIT_RE.findall(norm_text(joined)), "fig_refs": sorted(figs), "tab_refs": sorted(tabs),
                })
            info.update(valid=len(slide_files) > 0, slide_count=len(slide_files), visible_slide_count=sum(1 for s in info["slides"] if not s["hidden"]), master_count=len(master_files), fonts=sorted(fonts))
    except Exception as exc: info["error"] = str(exc)
    return info

def extract_pdf_text(pdf_path: Path) -> tuple[str, int, list[str]]:
    if shutil.which("pdftotext"):
        proc = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
        if proc.returncode == 0:
            raw_pages = [norm_text(pg) for pg in proc.stdout.split("\f")]
            if len(raw_pages) > 1 and not raw_pages[-1].strip(): raw_pages = raw_pages[:-1]
            pages = max(1, len(raw_pages))
            if shutil.which("pdfinfo") and (m := re.search(r"^Pages:\s*(\d+)", subprocess.run(["pdfinfo", str(pdf_path)], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30).stdout, re.M)): pages = int(m.group(1))
            joined = "\f".join(raw_pages)
            return (joined, pages, raw_pages) if joined.replace("\f", "").strip() else ("", pages, [])
    for mod in ("pypdf", "pdfplumber"):
        try:
            if mod == "pypdf": import pypdf; plist = [norm_text(p.extract_text() or "") for p in pypdf.PdfReader(str(pdf_path)).pages]
            else:
                import pdfplumber
                with pdfplumber.open(str(pdf_path)) as pdf: plist = [norm_text(p.extract_text() or "") for p in pdf.pages]
            return "\f".join(plist), len(plist), plist
        except Exception: pass
    raw = pdf_path.read_bytes().decode("latin1", errors="ignore")
    txt = norm_text("\n".join(m.group(1).replace(r"\(", "(").replace(r"\)", ")").replace(r"\\", "\\") for m in re.finditer(r"\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*Tj", raw)))
    return txt, max(1, len(re.findall(r"/Type\s*/Page\b", raw))), [txt] if txt else []

def check_missing_fonts(fonts: list[str]) -> list[str]:
    if not fonts: return []
    if shutil.which("fc-list"):
        avail = {ln.strip().lower() for ln in subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=20).stdout.splitlines() if ln.strip()}
        return [f for f in fonts if not any(f.lower() in a for a in avail)]
    return [f for f in fonts if f.lower() not in COMMON_FONTS]

def _collect_nested(obj, keys: tuple[str, ...]) -> list[str]:
    if isinstance(obj, dict): return [v.strip() for k, v in obj.items() if k in keys and isinstance(v, str) and v.strip()] + [s for k, v in obj.items() if k not in keys and isinstance(v, (dict, list)) for s in _collect_nested(v, keys)]
    return [s for it in obj for s in _collect_nested(it, keys)] if isinstance(obj, list) else []

def find_input_decks(in_dir: Path, case_data: dict) -> tuple[Path | None, Path | None]:
    def _res(cands: list[str], exc: Path | None = None) -> Path | None: return next((c for val in cands if (c := Path(val) if Path(val).is_absolute() else (in_dir / val)).exists() and c.is_file() and (exc is None or c.resolve() != exc.resolve())), None)
    all_pptx = [p for p in sorted(in_dir.rglob("*.pptx")) if not any(part.startswith(".") for part in p.relative_to(in_dir).parts)]
    start = _res(_collect_nested(case_data, ("starting_deck", "initial_deck", "draft_pptx", "source_deck", "input_pptx", "existing_deck")))
    tpl = _res(_collect_nested(case_data, ("template", "template_pptx", "target_template", "template_path", "master_template", "master", "theme_pptx")), exc=start)
    edit_hint = (str(case_data.get("mode", "")).lower() == "edit") or bool(parse_preserve(_get_c(case_data, "preserve_slides"))) or bool(_get_c(case_data, "edit_slides"))
    rem = [p for p in all_pptx if p not in (start, tpl)]
    if not start:
        start = next((p for p in rem if any(w in p.name.lower() for w in ("starting", "initial", "draft", "existing"))), None) or (rem[0] if edit_hint and rem else None)
        if start in rem: rem.remove(start)
    if not tpl: tpl = next((p for p in rem if any(w in p.name.lower() for w in ("template", "master", "theme"))), None) or (rem[0] if rem else None)
    return start, tpl

def gather_sources(in_dir: Path) -> tuple[str, list[dict], set[str], set[str], bool]:
    texts, items, all_figs, all_tabs, any_pdf_scanned = [], [], set(), set(), False
    for p in sorted(in_dir.rglob("*")):
        if not p.is_file() or any(part.startswith(".") for part in p.relative_to(in_dir).parts): continue
        rel, ext = p.relative_to(in_dir).as_posix(), p.suffix.lower()
        if ext == ".pdf": txt, pages, plist = extract_pdf_text(p)
        elif ext in (".txt", ".md") and p.name.lower() != "task.md": txt, pages, plist = norm_text(p.read_text(encoding="utf-8-sig", errors="replace")), 1, []
        else: continue
        clean_len = len(txt.replace("\f", "").strip()); figs, tabs = extract_refs(txt); all_figs |= figs; all_tabs |= tabs
        texts.append(f"### FILE: {rel}\n" + ("\n".join(f"=== [Page {i}] ===\n{pg}" for i, pg in enumerate(plist, 1)) if plist else txt))
        item = {"file": rel, "ext": ext, "pages": pages, "char_count": clean_len, "figure_refs": sorted(figs), "table_refs": sorted(tabs), "numbers": sorted(set(NUM_UNIT_RE.findall(txt)))[:20]}
        if ext == ".pdf" and clean_len < 50: item["scanned_or_empty"] = True; any_pdf_scanned = True
        items.append(item)
    return "\n\n".join(texts), items, all_figs, all_tabs, any_pdf_scanned

def cmd_inspect(args: argparse.Namespace) -> int:
    in_dir, work_dir = Path(args.input), Path(args.work); work_dir.mkdir(parents=True, exist_ok=True)
    case_data, case_err = load_case_json(in_dir)
    if case_err: print(f"[ERROR] {case_err}"); return 1
    start_path, tpl_path = find_input_decks(in_dir, case_data); full_text, src_items, all_figs, all_tabs, any_pdf_scanned = gather_sources(in_dir)
    if full_text: (work_dir / "paper_text.txt").write_text(full_text, encoding="utf-8")
    tpl_info, start_info = (inspect_pptx_ooxml(tpl_path) if tpl_path else None), (inspect_pptx_ooxml(start_path) if start_path else None)
    fonts = sorted(set((tpl_info["fonts"] if tpl_info else []) + (start_info["fonts"] if start_info else [])))
    report = {"case_id": case_data.get("case_id", ""), "mode": case_data.get("mode") or ("edit" if start_path else "generate"),
              "constraints": {k: v for k in ("audience", "time_minutes", "max_slides", "preserve_slides", "edit_slides", "required_questions") if (v := _get_c(case_data, k)) is not None},
              "required_contract_keys": extract_contract_keys(case_data), "sources": src_items, "any_pdf_scanned": any_pdf_scanned, "paper_text_path": str(work_dir / "paper_text.txt") if full_text else None,
              "paper_figure_whitelist": sorted(all_figs), "paper_table_whitelist": sorted(all_tabs), "template_path": str(tpl_path) if tpl_path else None, "template_info": tpl_info,
              "starting_deck_path": str(start_path) if start_path else None, "starting_deck_baseline": start_info, "missing_fonts": check_missing_fonts(fonts)}
    (work_dir / "inspect_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"); print(json.dumps(report, ensure_ascii=False, indent=2)); return 0
def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, out_dir, work_dir = Path(args.input), Path(args.output), Path(args.work); work_dir.mkdir(parents=True, exist_ok=True)
    case_data, case_err = load_case_json(in_dir); errors, warns, res, res_loaded = ([case_err] if case_err else []), [], {}, False
    res_path = out_dir / "result.json"
    if not res_path.exists(): errors.append("缺少 /app/output/result.json")
    else:
        try:
            parsed = json.loads(res_path.read_text(encoding="utf-8-sig"))
            if isinstance(parsed, dict): res, res_loaded = parsed, True
            else: errors.append("result.json 根节点不是 JSON 对象")
        except Exception as exc: errors.append(f"result.json 非合法 JSON: {exc}")
    pptx_path = out_dir / str(_get_c(case_data, "output_pptx") or case_data.get("output_filename") or "slides.pptx")
    if not pptx_path.exists(): pptx_path = next(iter(sorted(out_dir.glob("*.pptx"))), pptx_path)
    ppt_info = inspect_pptx_ooxml(pptx_path); vis_cnt = ppt_info.get("visible_slide_count", ppt_info["slide_count"])
    if not ppt_info["valid"]: errors.append(f"PPTX 无效或无法打开: {pptx_path.name}")
    if (max_s := parse_int(_get_c(case_data, "max_slides"))) is not None and vis_cnt > max_s: errors.append(f"页数超限: {vis_cnt} > max_slides={max_s}")
    preview_dir = out_dir / "preview"; preview_dir.mkdir(parents=True, exist_ok=True)
    soffice, pdftoppm = shutil.which("soffice") or shutil.which("libreoffice"), shutil.which("pdftoppm")
    pdf_pages, png_count, renderer_ok, pdf_file_out, png_files_out, pdf_text, r_err = 0, 0, False, None, [], "", ""
    if ppt_info["valid"] and soffice and pdftoppm:
        for old in list(preview_dir.glob("slide-*.png")) + [preview_dir / "preview.pdf", preview_dir / f"{pptx_path.stem}.pdf"]: old.unlink(missing_ok=True)
        p1 = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(preview_dir), str(pptx_path)], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
        r_err += (p1.stderr or "").strip(); raw_pdf, pdf_file = preview_dir / f"{pptx_path.stem}.pdf", preview_dir / "preview.pdf"
        if p1.returncode == 0 and raw_pdf.exists():
            if raw_pdf != pdf_file: raw_pdf.replace(pdf_file)
            pdf_file_out = pdf_file.name
            p2 = subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_file), str(preview_dir / "slide")], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
            if p2.stderr: r_err = (r_err + "\n" + p2.stderr.strip()).strip()
            for pg in list(preview_dir.glob("slide-*.png")):
                if (m := re.match(r"^slide-(\d+)\.png$", pg.name)) and len(m.group(1)) < 2: pg.replace(preview_dir / f"slide-{int(m.group(1)):02d}.png")
            pngs = sorted(preview_dir.glob("slide-*.png"), key=lambda p: int(re.search(r"(\d+)", p.stem).group(1)))
            pdf_text, pdf_pages, _ = extract_pdf_text(pdf_file); png_files_out, png_count = [p.name for p in pngs], len(pngs); renderer_ok = p2.returncode == 0 and png_count > 0
            for pg in pngs:
                if (pr := probe_png(pg))["corrupt"]: errors.append(f"预览图损坏 {pg.name}: {pr.get('reason')}")
                elif pr["blank"]: warns.append(f"预览图 {pg.name} 疑似近空白页 (non_bg={pr.get('non_bg_ratio')})")
    missing_f = check_missing_fonts(ppt_info["fonts"])
    if args.sync_rendering and res_loaded:
        res["rendering"] = {"pptx_path": f"/app/output/{pptx_path.name}", "pdf_path": f"/app/output/preview/{pdf_file_out}" if pdf_file_out else None, "png_paths": [f"/app/output/preview/{n}" for n in png_files_out],
                            "page_counts": {"pptx": vis_cnt, "pdf": pdf_pages, "png": png_count}, "font_check": {"required_fonts": ppt_info["fonts"], "missing_fonts": missing_f}, "renderer_cmd": "soffice + pdftoppm" if renderer_ok else "unavailable", "checked": renderer_ok}
        res_path.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    if res_loaded:
        if case_data.get("case_id") and res.get("case_id") != case_data["case_id"]: errors.append(f"case_id 不匹配: 期望 {case_data['case_id']}, 实际 {res.get('case_id')}")
        if res.get("status") not in ("success", "partial", "failed"): errors.append(f"非法 status: {res.get('status')}")
        if (polluted := find_schema_pollution(res)): errors.append(f"result.json 含 Schema 元键污染: {polluted[:5]}")
        errors.extend(f"result.json 缺少必填键: {k}" for k in (extract_contract_keys(case_data) or list(CORE_KEYS)) if k not in res)
        if res.get("status") in ("partial", "failed") and not (res.get("uncertainty") or res.get("limits")): errors.append(f"status={res.get('status')} 但 uncertainty 与 limits 均为空")
        if res.get("status") == "success" and (not renderer_ok or pdf_pages != vis_cnt or png_count != vis_cnt): errors.append(f"status=success 但缺少完整三方一致渲染预览 (visible_pptx={vis_cnt}, pdf={pdf_pages}, png={png_count})")
        rnd = res.get("rendering") if isinstance(res.get("rendering"), dict) else {}
        for dp in ([rnd.get("pdf_path")] if rnd.get("pdf_path") else []) + (rnd.get("png_paths") or []):
            if isinstance(dp, str):
                rd = dp[len("/app/output/"):] if dp.startswith("/app/output/") else dp
                if not (Path(rd) if Path(rd).is_absolute() else (out_dir / rd)).exists(): errors.append(f"result.json 声明的预览文件不存在: {dp}")
    if not renderer_ok: warns.append("当前环境未生成真实 PDF/PNG 预览（如无渲染器需诚实标 partial）")
    if missing_f: warns.append(f"检测到系统可能缺失字体: {missing_f}")
    start_path, tpl_path = find_input_decks(in_dir, case_data)
    if tpl_path and not start_path and ppt_info["valid"] and (tl := set(inspect_pptx_ooxml(tpl_path)["layouts"])) and not (tl & set(ppt_info["layouts"])): warns.append(f"输出版式与目标模板 ({tpl_path.name}) 无交集，请确认已继承母版")
    if start_path and (preserve := parse_preserve(_get_c(case_data, "preserve_slides"))):
        bm, om = {s["index"]: s["composite_sha256"] for s in inspect_pptx_ooxml(start_path)["slides"]}, {s["index"]: s["composite_sha256"] for s in ppt_info["slides"]}
        for idx in preserve:
            if idx in bm and om.get(idx) != bm[idx]:
                if bm[idx] in om.values(): warns.append(f"保留页 Slide {idx} 发生页序顺延，请核对 change_records")
                else: errors.append(f"保留页 Slide {idx} 被修改、删图/表或删除")
    src_text, _, known_figs, known_tabs, any_pdf_scanned = gather_sources(in_dir)
    if any_pdf_scanned: warns.append("检测到无文本层扫描件 PDF，已跳过原文图号核对（请使用 OCR 或在 uncertainty 披露局限）")
    kf, kt, sc, pc = known_figs | {base_ref(x) for x in known_figs}, known_tabs | {base_ref(x) for x in known_tabs}, re.sub(r"\s+", "", src_text), re.sub(r"\s+", "", pdf_text)
    for s in ppt_info["slides"]:
        if not any_pdf_scanned and sc and kf: warns.extend(f"Slide {s['index']} 图号 {r} 未在源文白名单中复现，请核对" for r in s["fig_refs"] if r not in kf and base_ref(r) not in kf)
        if not any_pdf_scanned and sc and kt: warns.extend(f"Slide {s['index']} 表号 {r} 未在源文白名单中复现，请核对" for r in s["tab_refs"] if r not in kt and base_ref(r) not in kt)
        if s["char_count"] > 900 or s["para_count"] > 10: warns.append(f"Slide {s['index']} 正文偏密 ({s['char_count']} chars, {s['para_count']} body paras)")
        if s["index"] > 1 and not s["hidden"] and not s["has_notes"]: warns.append(f"Slide {s['index']} 缺少演讲备注")
        if s["cjk_missing_ea"]: warns.append(f"Slide {s['index']} 含中文但未显式设置东亚字体 a:ea")
        if sc and not any_pdf_scanned: warns.extend(f"Slide {s['index']} 数值 '{n}' 未在源文本复现，请核对" for n in s["numbers"] if re.sub(r"\s+", "", n) not in sc)
        if renderer_ok and pc and not s["hidden"] and (mp := [p[:30] for p in s["paragraphs"] if len(re.sub(r"\s+", "", p)) >= 4 and re.sub(r"\s+", "", norm_text(p)) not in pc]): warns.append(f"Slide {s['index']} 渲染 PDF 疑似丢字/截断 ({len(mp)} 段): {mp[:2]}")
    report = {"errors": errors, "warnings": warns, "pptx": ppt_info, "render": {"renderer_ok": renderer_ok, "pdf_file": pdf_file_out, "png_files": png_files_out, "pdf_pages": pdf_pages, "png_count": png_count, "stderr": r_err[:800]}}
    (work_dir / "audit_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("".join(f"[ERROR] {e}\n" for e in errors) + "".join(f"[WARN] {w}\n" for w in warns) + f"AUDIT RESULT: {len(errors)} errors, {len(warns)} warnings"); return 1 if errors else 0
def main() -> int:
    ap = argparse.ArgumentParser(description="Paper-to-Academic-PPT inspect & audit micro-tool v4.1"); sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("inspect", "audit"):
        sp = sub.add_parser(name); sp.add_argument("--input", required=True); sp.add_argument("--work", required=True)
        if name == "audit": sp.add_argument("--output", required=True); sp.add_argument("--sync-rendering", action="store_true")
    args = ap.parse_args(); return cmd_inspect(args) if args.cmd == "inspect" else cmd_audit(args)
if __name__ == "__main__": sys.exit(main())
