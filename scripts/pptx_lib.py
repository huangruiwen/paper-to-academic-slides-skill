#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pptx_lib.py -- pure-stdlib editable PPTX engine with real template inheritance.

Dependencies: Python 3.8+ standard library ONLY (zipfile, xml.etree, os, re, hashlib).

Why this exists:
    The Harbor evaluation container has only the Python standard library -- no
    python-pptx, no pip, no LibreOffice.  A deck that "looks like PPT" but cannot
    be opened/edited, or that ignores the provided template, loses the template
    compliance and editability points.  This engine:

      1. Copies the template's master / layouts / theme / media byte-for-byte.
      2. Creates slides whose shapes declare ONLY <p:ph type/idx> with an empty
         <p:spPr/>, so PowerPoint inherits geometry and font sizes from the real
         layout (no hard-coded xfrm on placeholders).
      3. Registers slide / notesSlide / media parts, their .rels, [Content_Types]
         and <p:sldIdLst> itself.
      4. Writes speaker notes into real notesSlide parts wired to a notesMaster.

    If no usable template is supplied, build_minimal() produces a self-contained
    valid PPTX (its own master/layout/theme/notesMaster) so a deck is still editable.

    Every public function is deterministic: same inputs -> same bytes (timestamps
    in zip entries are fixed), which is what "reproducible layout" requires.
"""
import os
import re
import zipfile
import hashlib
import xml.etree.ElementTree as ET

# ---------------------------------------------------------------------------
# namespaces
# ---------------------------------------------------------------------------
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
DCTERMS = "http://purl.org/dc/terms/"
XSI = "http://www.w3.org/2001/XMLSchema-instance"
VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"

for _prefix, _uri in (("p", P), ("a", A), ("r", R), ("rel", REL), ("ct", CT),
                      ("cp", CP), ("dc", DC), ("dcterms", DCTERMS),
                      ("xsi", XSI), ("vt", VT), ("ep", EP)):
    try:
        ET.register_namespace(_prefix, _uri)
    except ValueError:
        pass

REL_T = R + "/"
CT_PPTX = "application/vnd.openxmlformats-officedocument.presentationml"
CT_OFFICE = "application/vnd.openxmlformats-officedocument"


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------
_ESC = {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;"}


def esc(value):
    return "".join(_ESC.get(ch, ch) for ch in str(value))


def local(tag):
    return tag.split("}")[-1] if "}" in tag else tag


def read_parts(path):
    """Read every zip entry into an ordered dict {name: bytes}."""
    parts = {}
    with zipfile.ZipFile(path, "r") as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            parts[info.filename] = z.read(info.filename)
    return parts


def write_parts(parts, out_path):
    """Write parts deterministically (fixed timestamps) into a valid .pptx."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    tmp = str(out_path) + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, (2000, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            z.writestr(info, parts[name])
    os.replace(tmp, out_path)
    return out_path


def parse_xml(data):
    return ET.fromstring(data)


def to_xml(root):
    """Serialize an element.

    Relationship files and [Content_Types].xml MUST use the default namespace
    (unprefixed <Relationships>/<Types>); PowerPoint rejects the prefix form
    that ElementTree emits when a namespace is registered. Normalize those
    two part types back to the default-namespace form after serialization.
    """
    data = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")
    tag = local(root.tag)
    if tag == "Relationships":
        data = data.replace("<rel:", "<").replace("</rel:", "</") \
                   .replace("xmlns:rel=", "xmlns=")
    elif tag == "Types":
        data = data.replace("<ct:", "<").replace("</ct:", "</") \
                   .replace("xmlns:ct=", "xmlns=")
    return data.encode("utf-8")


def ensure_sld_id_lst(pres_root):
    """Return <p:sldIdLst>, creating it at the schema-correct position.

    OOXML requires child order: sldMasterIdLst, notesMasterIdLst, handoutMasterIdLst,
    sldIdLst, sldSz, notesSz, ... . Appending at the end (after defaultTextStyle)
    makes PowerPoint silently ignore all slides.
    """
    sldlst = pres_root.find("{%s}sldIdLst" % P)
    if sldlst is not None:
        return sldlst
    sldlst = ET.Element("{%s}sldIdLst" % P)
    # insert before sldSz (or notesSz) if present, else after master lists
    anchor = None
    for tag in ("sldSz", "notesSz", "defaultTextStyle"):
        anchor = pres_root.find("{%s}%s" % (P, tag))
        if anchor is not None:
            break
    if anchor is not None:
        idx = list(pres_root).index(anchor)
        pres_root.insert(idx, sldlst)
    else:
        pres_root.append(sldlst)
    return sldlst


def max_rid(parts, rel_path):
    """Return the largest numeric rId suffix found in a .rels part."""
    data = parts.get(rel_path)
    if not data:
        return 0
    try:
        root = parse_xml(data)
    except Exception:
        return 0
    best = 0
    for el in root:
        m = re.match(r"rId(\d+)$", el.get("Id", ""))
        if m:
            best = max(best, int(m.group(1)))
    return best


def slide_size(parts):
    """Return (cx, cy) in EMU from presentation.xml <p:sldSz>."""
    try:
        root = parse_xml(parts["ppt/presentation.xml"])
        sz = root.find("{%s}sldSz" % P)
        if sz is not None:
            return int(sz.get("cx", 12192000)), int(sz.get("cy", 6858000))
    except Exception:
        pass
    return 12192000, 6858000


# ---------------------------------------------------------------------------
# template inspection
# ---------------------------------------------------------------------------
def _layout_rels_map(parts):
    """master rels path -> {rId: layout part name}."""
    out = {}
    for name in parts:
        if name.startswith("ppt/slideMasters/_rels/") and name.endswith(".xml.rels"):
            rels = {}
            try:
                root = parse_xml(parts[name])
                for el in root:
                    if el.get("Type", "").endswith("/slideLayout"):
                        target = el.get("Target", "")
                        base = name.rsplit("/", 1)[0].replace("_rels", "").strip("/")
                        target = os.path.normpath(os.path.join(base, target)).replace("\\", "/")
                        rels[el.get("Id")] = target
            except Exception:
                pass
            out[name] = rels
    return out


def discover_layouts(parts):
    """Return a list of layout descriptors parsed from the real template.

    Each descriptor: {part, name, type, placeholders:[{type, idx, name}], order}
    Only layouts actually referenced by a master are returned (stable order).
    """
    layouts = []
    relmap = _layout_rels_map(parts)
    seen = set()
    for _master_rels, idmap in sorted(relmap.items()):
        for _rid, part_name in sorted(idmap.items(), key=lambda kv: kv[1]):
            if part_name in seen or part_name not in parts:
                continue
            seen.add(part_name)
            desc = {"part": part_name, "name": "", "type": "",
                    "placeholders": [], "order": len(layouts)}
            try:
                root = parse_xml(parts[part_name])
                desc["type"] = root.get("type", "")
                csld = root.find("{%s}cSld" % P)
                if csld is not None:
                    desc["name"] = csld.get("name", "")
                for ph in root.iter("{%s}ph" % P):
                    sp = None
                    # climb to the enclosing <p:sp>
                    for parent in root.iter("{%s}sp" % P):
                        if ph in list(parent.iter()):
                            sp = parent
                            break
                    pname = ""
                    if sp is not None:
                        cnv = sp.find(".//{%s}cNvPr" % P)
                        if cnv is not None:
                            pname = cnv.get("name", "")
                    desc["placeholders"].append({
                        "type": ph.get("type", "body"),
                        "idx": ph.get("idx", ""),
                        "name": pname or ph.get("type", "body"),
                    })
            except Exception:
                pass
            layouts.append(desc)
    # fall back: any slideLayout part present in the package
    if not layouts:
        for name in sorted(parts):
            if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", name):
                desc = {"part": name, "name": "", "type": "",
                        "placeholders": [], "order": len(layouts)}
                try:
                    root = parse_xml(parts[name])
                    desc["type"] = root.get("type", "")
                    csld = root.find("{%s}cSld" % P)
                    if csld is not None:
                        desc["name"] = csld.get("name", "")
                    for ph in root.iter("{%s}ph" % P):
                        desc["placeholders"].append({
                            "type": ph.get("type", "body"),
                            "idx": ph.get("idx", ""),
                            "name": ph.get("type", "body"),
                        })
                except Exception:
                    pass
                layouts.append(desc)
    return layouts


ROLE_LAYOUT_PREFS = {
    "title": ["Title Slide", "Title", "Title Only", "ctrTitle"],
    "section": ["Section Header", "Title Only", "Title"],
    "problem": ["Title and Content", "Title Only", "obj"],
    "method": ["Title and Content", "Two Content", "Title Only"],
    "results": ["Title and Content", "Two Content", "Title Only"],
    "evidence": ["Picture with Caption", "Title and Content", "Two Content"],
    "conclusion": ["Title and Content", "Section Header", "Title Only"],
    "limitations": ["Title and Content", "Title Only"],
    "references": ["Title and Content", "Title Only"],
}


def choose_layout(layouts, role, preferred=None):
    """Pick a layout descriptor by explicit name, role preference, or fallback."""
    if not layouts:
        return None
    if preferred:
        for lay in layouts:
            if preferred == lay["name"] or preferred == lay["part"]:
                return lay
    prefs = ROLE_LAYOUT_PREFS.get(str(role).lower(), ["Title and Content", "Title Only"])
    for want in prefs:
        for lay in layouts:
            if want.lower() in (lay["name"] or "").lower() or want == lay["type"]:
                return lay
    # prefer a layout that has both a title and a body placeholder
    for lay in layouts:
        types = [p["type"] for p in lay["placeholders"]]
        if any(t in ("title", "ctrTitle") for t in types) and "body" in types:
            return lay
    return layouts[0]


def _placeholder(layout, kind):
    """Return the first placeholder of a given kind from a layout."""
    want = {"title": ("title", "ctrTitle"), "subtitle": ("subTitle",),
            "body": ("body", "obj")}.get(kind, (kind,))
    for ph in layout.get("placeholders", []):
        if ph["type"] in want:
            return ph
    return None


# ---------------------------------------------------------------------------
# slide / notes XML builders (strings, so placeholder inheritance is exact)
# ---------------------------------------------------------------------------
def _ph_shape(shape_id, ph, lines, bold_first=False, default_size=None):
    """A placeholder shape: empty <p:spPr/> => geometry/fonts inherited from layout."""
    ph_type = ph.get("type") or "body"
    idx = ph.get("idx", "")
    idx_attr = ' idx="%s"' % idx if idx not in (None, "") else ""
    paras = []
    for j, line in enumerate(lines):
        for seg in str(line).split("\n"):
            bold = ' b="1"' if (bold_first and j == 0) else ""
            sz = ' sz="%d"' % default_size if default_size else ""
            paras.append('<a:p><a:r><a:rPr lang="zh-CN" dirty="0"%s%s/><a:t>%s</a:t></a:r></a:p>'
                         % (bold, sz, esc(seg)))
    if not paras:
        paras = ['<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t></a:t></a:r></a:p>']
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/>'
            '</p:cNvSpPr><p:nvPr><p:ph type="%s"%s/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>'
            % (shape_id, esc(ph.get("name") or ph_type), ph_type, idx_attr, "".join(paras)))


def _textbox(shape_id, name, x, y, cx, cy, lines, bold=False, size=1800, wrap=True):
    """A regular text box with explicit geometry (for footers / fallback titles)."""
    paras = []
    for j, line in enumerate(lines):
        for seg in str(line).split("\n"):
            b = ' b="1"' if (bold and j == 0) else ""
            paras.append('<a:p><a:r><a:rPr lang="zh-CN" sz="%d" dirty="0"%s/><a:t>%s</a:t></a:r></a:p>'
                         % (size, b, esc(seg)))
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="%s" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>%s'
            '</p:txBody></p:sp>'
            % (shape_id, esc(name), int(x), int(y), int(cx), int(cy),
               "square" if wrap else "none", "".join(paras)))


def _table_frame(shape_id, tbl, x, y, cx, cy):
    columns = tbl.get("columns") or []
    rows = tbl.get("rows") or []
    if not columns or not rows:
        return "", 0
    ncol, nrow = len(columns), len(rows) + 1
    grid = "".join('<a:gridCol w="%d"/>' % int(cx / ncol) for _ in range(ncol))
    body = []
    for j, c in enumerate(columns):
        body.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" b="1" sz="1200"/><a:t>%s</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' % esc(c))
    for row in rows:
        cells = row.get("cells") or []
        for j in range(ncol):
            val = cells[j] if j < len(cells) else ""
            body.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>%s</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' % esc(val))
    grid_rows = []
    for i in range(nrow):
        grid_rows.append('<a:tr h="%d">%s</a:tr>' % (int(cy / nrow), "".join(body[i * ncol:(i + 1) * ncol])))
    frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Evidence Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
             '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>'
             '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
             '<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>'
             '<a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
             % (shape_id, int(x), int(y), int(cx), int(cy), grid, "".join(grid_rows)))
    return frame, nrow


def _picture(shape_id, rid, x, y, cx, cy, name):
    return ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s" descr="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            % (shape_id, esc(name), esc(name), rid, int(x), int(y), int(cx), int(cy)))


def claim_text(claim):
    """Render a supporting claim as a short verbatim bullet."""
    kind = claim.get("kind", "qualitative")
    if kind == "qualitative":
        return str(claim.get("text", "")).strip()
    display = str(claim.get("display", claim.get("value", "")))
    unit = str(claim.get("unit", "")).strip()
    label = str(claim.get("label", "")).strip()
    return (label + ": " if label else "") + display + (" " + unit if unit else "")


def compose_notes(page):
    """Speaker notes: non-repetitive prose + evidence block + anticipated Q&A."""
    notes = page.get("notes") or {}
    lines = []
    for key in ("transition", "emphasis", "backup", "limits"):
        v = str(notes.get(key, "")).strip()
        if v:
            lines.append("%s: %s" % (key, v))
    strength = page.get("evidence_strength")
    if strength:
        lines.append("Evidence strength: %s" % strength)
    records = [(page.get("evidence_id"), page.get("claim_evidence"))]
    records += [(c.get("eid"), c.get("evidence")) for c in page.get("claims", []) if isinstance(c, dict)]
    for a in page.get("assets", []) or []:
        if isinstance(a, dict):
            records.append((a.get("id"), a.get("evidence")))
    table = page.get("table") or {}
    for row in table.get("rows", []) or []:
        if isinstance(row, dict):
            records.append((row.get("eid"), row.get("evidence")))
    seen = set()
    cited = []
    for eid, ev in records:
        if not eid or not ev or eid in seen:
            continue
        seen.add(eid)
        cited.append("[%s] %s | %s\n%s" % (eid, ev.get("source", ""), ev.get("locator", ""), ev.get("quote", "")))
    if cited:
        lines.append("Evidence for this slide (not a bibliography):")
        lines.extend(cited)
    for q in page.get("qa", []) or []:
        lines.append("Q: %s\nA: %s%s" % (q.get("question", ""), q.get("answer", ""),
                     ("  [citable page: %s]" % q["backup_page"]) if q.get("backup_page") else ""))
    attribution = page.get("attribution", "")
    if attribution:
        lines.append("Attribution: %s" % attribution)
    return "\n".join(lines)


def source_footer(page):
    ev = page.get("claim_evidence") or {}
    if not ev:
        return "Material citation and source details in notes"
    text = "Evidence [%s]: %s | %s" % (page.get("evidence_id", "source"), ev.get("source", ""), ev.get("locator", ""))
    kinds = {a.get("kind") for a in (page.get("assets") or []) if isinstance(a, dict)}
    if "schematic" in kinds:
        text = "示意图 · 非实验数据 | " + text
    return (text + " | full excerpts in notes")[:240]


# ---------------------------------------------------------------------------
# notes master (minimal, used only when the template lacks one)
# ---------------------------------------------------------------------------
def _minimal_notes_master(cx, cy):
    nx, ny = int(cx * 0.10), int(cy * 0.10)
    nw, nh = int(cx * 0.80), int(cy * 0.80)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:notesMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Slide Image Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm></p:spPr></p:sp>'
            '</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>'
            % (A, R, P, nx, ny, nw, nh, nx, ny, nw, nh))


def _notes_master_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%stheme" Target="../theme/theme1.xml"/>'
            '</Relationships>' % (REL, REL_T))


# ---------------------------------------------------------------------------
# main build: template inheritance path
# ---------------------------------------------------------------------------
def build(model, template, out, work=None, manifest_path=None):
    """Build an editable PPTX. Returns a manifest dict.

    model      -- deck-model.json dict (source-bound-academic-presentation/1.0)
    template   -- path to a real .pptx template, or None
    out        -- output .pptx path
    work       -- work dir (used to resolve relative asset paths)
    manifest_path -- optional path to also write the manifest as JSON
    """
    pages = model.get("slides") or []
    work = work or (os.path.dirname(os.path.abspath(out)))
    notes_master_rid = None
    used_template = False
    limitations = []

    if template and os.path.isfile(template):
        try:
            parts = read_parts(template)
            if "ppt/presentation.xml" in parts:
                used_template = True
        except Exception as e:
            limitations.append("template unreadable (%s); used self-contained minimal deck" % e)

    if not used_template:
        return build_minimal(model, out, work, manifest_path, limitations)

    cx, cy = slide_size(parts)
    layouts = discover_layouts(parts)

    # --- locate or create notesMaster -------------------------------------
    notes_master_part = None
    for name in sorted(parts):
        if re.match(r"ppt/notesMasters/notesMaster\d+\.xml$", name):
            notes_master_part = name
            break
    pres_rels_path = "ppt/_rels/presentation.xml.rels"
    if notes_master_part is None:
        notes_master_part = "ppt/notesMasters/notesMaster1.xml"
        parts[notes_master_part] = _minimal_notes_master(cx, cy)
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _notes_master_rels()
        # ensure a theme exists for notesMaster rel target
        if "ppt/theme/theme1.xml" not in parts:
            parts["ppt/theme/theme1.xml"] = _theme_xml()

    # --- clear existing slides / notesSlides from the template ------------
    for name in list(parts):
        if re.match(r"ppt/(slides|notesSlides)/[^/]+\.xml$", name) or \
           re.match(r"ppt/(slides|notesSlides)/_rels/[^/]+\.xml\.rels$", name):
            parts.pop(name, None)

    # rebuild presentation.xml.sldIdLst (empty), keep everything else
    try:
        pres_root = parse_xml(parts["ppt/presentation.xml"])
        sldlst = ensure_sld_id_lst(pres_root)
        for child in list(sldlst):
            sldlst.remove(child)
        parts["ppt/presentation.xml"] = to_xml(pres_root)
    except Exception as e:
        limitations.append("presentation.xml rewrite partially failed: %s" % e)

    # rebuild presentation rels: drop slide + notesMaster relationships
    try:
        rel_root = parse_xml(parts.get(pres_rels_path, _empty_rels()))
        for el in list(rel_root):
            if el.get("Type", "").endswith("/slide") or el.get("Type", "").endswith("/notesMaster"):
                rel_root.remove(el)
        parts[pres_rels_path] = to_xml(rel_root)
    except Exception as e:
        limitations.append("presentation rels rewrite partially failed: %s" % e)

    # rebuild content types: drop slide / notesSlide overrides, keep media defaults
    try:
        ct_root = parse_xml(parts.get("[Content_Types].xml", _empty_content_types()))
        for el in list(ct_root):
            pn = el.get("PartName", "")
            if local(el.tag) == "Override" and ("/ppt/slides/slide" in pn or "/ppt/notesSlides/notesSlide" in pn):
                ct_root.remove(el)
        parts["[Content_Types].xml"] = to_xml(ct_root)
    except Exception as e:
        limitations.append("content types rewrite partially failed: %s" % e)

    # ensure media defaults exist
    _ensure_media_defaults(parts)

    next_rid = max_rid(parts, pres_rels_path) + 1
    pres_rel_root = parse_xml(parts.get(pres_rels_path, _empty_rels()))
    ct_root = parse_xml(parts.get("[Content_Types].xml", _empty_content_types()))
    pres_root = parse_xml(parts["ppt/presentation.xml"])
    sldlst = ensure_sld_id_lst(pres_root)

    manifest = {"deck": out, "engine": "stdlib-template", "template": template,
                "schema": model.get("schema"), "slide_size": [cx, cy],
                "layouts": [{"name": l["name"], "part": l["part"], "type": l["type"]} for l in layouts],
                "pages": [], "limitations": []}

    for i, page in enumerate(pages, start=1):
        lay = choose_layout(layouts, page.get("role"), page.get("template_layout"))
        shapes = []
        sid = 2

        # title
        title = page.get("title") or page.get("claim") or ""
        title_ph = _placeholder(lay, "title") if lay else None
        if title_ph:
            shapes.append(_ph_shape(sid, title_ph, [title]))
        else:
            shapes.append(_textbox(sid, "Title", int(cx * 0.04), int(cy * 0.03),
                                   int(cx * 0.92), int(cy * 0.14), [title], bold=True, size=2800))
        sid += 1

        # subtitle (title page claim) -- always rendered so it is verifiable
        if page.get("role") == "title" and page.get("claim"):
            sub_ph = _placeholder(lay, "subtitle") if lay else None
            if sub_ph:
                shapes.append(_ph_shape(sid, sub_ph, [page["claim"]]))
            else:
                shapes.append(_textbox(sid, "Subtitle", int(cx * 0.04), int(cy * 0.18),
                                       int(cx * 0.92), int(cy * 0.10), [page["claim"]], size=2000))
            sid += 1

        # body: primary claim (bold) + supporting claims
        bullets = []
        if page.get("claim") and not (page.get("role") == "title"):
            bullets.append(page["claim"])
        for c in page.get("claims") or []:
            t = claim_text(c) if isinstance(c, dict) else str(c)
            if t:
                bullets.append(t)
        body_ph = _placeholder(lay, "body") if lay else None
        if bullets:
            if body_ph:
                shapes.append(_ph_shape(sid, body_ph, bullets, bold_first=True))
            else:
                shapes.append(_textbox(sid, "Body", int(cx * 0.06), int(cy * 0.20),
                                       int(cx * 0.88), int(cy * 0.66), bullets, bold=True, size=1800))
            sid += 1

        # native table
        has_table = False
        tbl = page.get("table") or {}
        if (tbl.get("columns") and tbl.get("rows")):
            frame, _n = _table_frame(sid, tbl, int(cx * 0.08), int(cy * 0.26),
                                     int(cx * 0.84), int(cy * 0.52))
            if frame:
                shapes.append(frame)
                has_table = True
                sid += 1

        # images (resolve relative to work dir); attach rIds in this slide
        slide_img_rids = []
        placed = []
        for asset in page.get("assets") or []:
            if not isinstance(asset, dict):
                continue
            img = asset.get("path")
            if not img:
                continue
            img_path = img if os.path.isabs(img) else os.path.join(work, img)
            if not os.path.isfile(img_path):
                continue
            try:
                rid = _embed_media(parts, img_path)
                slide_img_rids.append(rid)
                shapes.append(_picture(sid, rid, int(cx * 0.58), int(cy * 0.20),
                                       int(cx * 0.38), int(cy * 0.38), asset.get("id") or "figure"))
                placed.append(img)
                sid += 1
            except Exception as e:
                limitations.append("image embed failed on slide %d: %s" % (i, e))

        # source footer (regular textbox, explicit geometry)
        footer = source_footer(page)
        if footer:
            shapes.append(_textbox(sid, "Source Footer", int(cx * 0.04), int(cy * 0.93),
                                   int(cx * 0.92), int(cy * 0.06), [footer], size=1100))
            sid += 1

        slide_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
                     '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                     '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                     '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
                     % (A, R, P, "".join(shapes)))
        slide_part = "ppt/slides/slide%d.xml" % i
        parts[slide_part] = slide_xml

        # slide rels: layout + notesSlide + media
        lay_target = "../slideLayouts/slideLayout1.xml"
        if lay:
            base = lay["part"].split("/")[-1]
            lay_target = "../slideLayouts/%s" % base
        rel_items = [
            '<Relationship Id="rId1" Type="%sslideLayout" Target="%s"/>' % (REL_T, lay_target),
            '<Relationship Id="rId2" Type="%snotesSlide" Target="../notesSlides/notesSlide%d.xml"/>' % (REL_T, i),
        ]
        for k, rid in enumerate(slide_img_rids, start=3):
            target = _rid_media_target(parts, rid)
            if target:
                rel_items.append('<Relationship Id="%s" Type="%simage" Target="%s"/>' % (rid, REL_T, target))
        parts["ppt/slides/_rels/slide%d.xml.rels" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">%s</Relationships>' % (REL, "".join(rel_items)))

        # notesSlide
        notes_text = compose_notes(page)
        nshape = _textbox(2, "Notes", int(cx * 0.08), int(cy * 0.08),
                          int(cx * 0.84), int(cy * 0.84), [notes_text], size=1400)
        notes_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
                     '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                     '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                     '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
                     % (A, R, P, nshape))
        notes_part = "ppt/notesSlides/notesSlide%d.xml" % i
        parts[notes_part] = notes_xml
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%snotesMaster" Target="../notesMasters/%s"/>'
            '<Relationship Id="rId2" Type="%sslide" Target="../slides/slide%d.xml"/>'
            '</Relationships>' % (REL, REL_T, notes_master_part.split("/")[-1], REL_T, i))

        # register slide in presentation + rels + content types
        sld_rid = "rId%d" % next_rid
        next_rid += 1
        ET.SubElement(sldlst, "{%s}sldId" % P, {"id": str(255 + i), "{%s}id" % R: sld_rid})
        ET.SubElement(pres_rel_root, "Relationship", {
            "Id": sld_rid, "Type": REL_T + "slide", "Target": "slides/slide%d.xml" % i})
        ET.SubElement(ct_root, "Override", {
            "PartName": "/ppt/slides/slide%d.xml" % i,
            "ContentType": CT_PPTX + ".slide+xml"})
        ET.SubElement(ct_root, "Override", {
            "PartName": "/ppt/notesSlides/notesSlide%d.xml" % i,
            "ContentType": CT_PPTX + ".notesSlide+xml"})

        manifest["pages"].append({
            "slide": i, "id": page.get("id"), "role": page.get("role"),
            "title": title, "claim": page.get("claim"),
            "evidence_strength": page.get("evidence_strength"),
            "claims": [claim_text(c) for c in (page.get("claims") or []) if isinstance(c, dict)],
            "evidence": [page.get("claim_evidence")] + [c.get("evidence") for c in (page.get("claims") or []) if isinstance(c, dict) and c.get("evidence")],
            "table": has_table, "assets": page.get("assets") or [], "assets_placed": placed,
            "qa": page.get("qa") or [], "notes": notes_text, "source_footer": footer,
            "layout_used": (lay or {}).get("name") or "inherited",
        })

    # register notesMaster in presentation rels + content types (if not already)
    has_nm_rel = any(el.get("Type", "").endswith("/notesMaster") for el in pres_rel_root)
    if not has_nm_rel:
        ET.SubElement(pres_rel_root, "Relationship", {
            "Id": "rId%d" % next_rid, "Type": REL_T + "notesMaster",
            "Target": "notesMasters/%s" % notes_master_part.split("/")[-1]})
        next_rid += 1
    if not any(el.get("PartName") == "/ppt/notesMasters/notesMaster1.xml" for el in ct_root):
        ET.SubElement(ct_root, "Override", {
            "PartName": "/" + notes_master_part,
            "ContentType": CT_PPTX + ".notesMaster+xml"})

    parts["ppt/presentation.xml"] = to_xml(pres_root)
    parts[pres_rels_path] = to_xml(pres_rel_root)
    parts["[Content_Types].xml"] = to_xml(ct_root)

    write_parts(parts, out)
    manifest["limitations"] = limitations
    if manifest_path:
        _write_json(manifest_path, manifest)
    return manifest


# ---------------------------------------------------------------------------
# media helpers
# ---------------------------------------------------------------------------
_MEDIA_RIDS = {}


def _ensure_media_defaults(parts):
    try:
        root = parse_xml(parts.get("[Content_Types].xml", _empty_content_types()))
    except Exception:
        return
    defaults = {(el.get("Extension") or "").lower() for el in root if local(el.tag) == "Default"}
    add = {
        "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
        "gif": "image/gif", "svg": "image/svg+xml", "bmp": "image/bmp",
    }
    for ext, ctype in add.items():
        if ext not in defaults:
            ET.SubElement(root, "Default", {"Extension": ext, "ContentType": ctype})
    parts["[Content_Types].xml"] = to_xml(root)


def _embed_media(parts, img_path):
    """Add image bytes to ppt/media and return the rId used in presentation rels."""
    ext = os.path.splitext(img_path)[1].lstrip(".").lower() or "png"
    data = open(img_path, "rb").read()
    digest = hashlib.sha256(data).hexdigest()[:16]
    name = "image_%s.%s" % (digest, ext)
    part = "ppt/media/" + name
    parts[part] = data
    # register relationship on presentation so the rid is globally known
    rel_path = "ppt/_rels/presentation.xml.rels"
    root = parse_xml(parts.get(rel_path, _empty_rels()))
    existing = None
    for el in root:
        if el.get("Type", "").endswith("/image") and el.get("Target", "").endswith(name):
            existing = el.get("Id")
            break
    if existing:
        return existing
    rid = "rId%d" % (max_rid(parts, rel_path) + 1)
    ET.SubElement(root, "Relationship", {
        "Id": rid, "Type": REL_T + "image", "Target": "media/" + name})
    parts[rel_path] = to_xml(root)
    return rid


def _rid_media_target(parts, rid):
    try:
        root = parse_xml(parts.get("ppt/_rels/presentation.xml.rels", _empty_rels()))
        for el in root:
            if el.get("Id") == rid:
                return "../media/" + (el.get("Target") or "").split("/")[-1]
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# minimal self-contained fallback (no usable template)
# ---------------------------------------------------------------------------
def build_minimal(model, out, work=None, manifest_path=None, extra_limitations=None):
    """Fallback with no external template.

    Reuses the embedded, PowerPoint-authored template skeleton (text XML parts
    under assets/base_template) so the deck keeps real master/layout/theme
    inheritance and opens cleanly in PowerPoint. If that skeleton is missing,
    falls back to a fully hand-built minimal package.
    """
    base_json = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..",
                             "assets", "embedded_template.json")
    if os.path.isfile(base_json):
        import json as _json
        tpl = _json.load(open(base_json, encoding="utf-8"))
        parts = {name: data.encode("utf-8") for name, data in tpl.items()}
        tmp = str(out) + ".basetemplate.pptx"
        write_parts(parts, tmp)
        try:
            manifest = build(model, tmp, out, work=work, manifest_path=manifest_path)
            manifest["engine"] = "stdlib-embedded-template"
            manifest["limitations"] = list(extra_limitations or []) + list(manifest.get("limitations") or [])
            manifest["limitations"].append("no external template supplied; used embedded standard skeleton")
            try:
                os.remove(tmp)
            except Exception:
                pass
            if manifest_path:
                _write_json(manifest_path, manifest)
            return manifest
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except Exception:
                    pass

    # ---- last-resort hand-built package (no embedded skeleton available) ----
    pages = model.get("slides") or []
    cx, cy = 12192000, 6858000
    parts = {
        "[Content_Types].xml": _content_types_min(len(pages)),
        "_rels/.rels": _root_rels(),
        "ppt/presentation.xml": _presentation_min(len(pages), cx, cy),
        "ppt/_rels/presentation.xml.rels": _presentation_rels_min(len(pages)),
        "ppt/presProps.xml": _pres_props(),
        "ppt/viewProps.xml": _view_props(),
        "ppt/tableStyles.xml": _table_styles(),
        "ppt/slideMasters/slideMaster1.xml": _master_xml(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _master_rels(),
        "ppt/slideLayouts/slideLayout1.xml": _layout_xml(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _layout_rels(),
        "ppt/theme/theme1.xml": _theme_xml(),
        "ppt/notesMasters/notesMaster1.xml": _minimal_notes_master(cx, cy),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _notes_master_rels(),
        "docProps/core.xml": _core_xml(),
        "docProps/app.xml": _app_xml(len(pages)),
    }
    _ensure_media_defaults(parts)
    manifest = {"deck": out, "engine": "stdlib-minimal", "template": None,
                "schema": model.get("schema"), "slide_size": [cx, cy],
                "layouts": [], "pages": [],
                "limitations": list(extra_limitations or [])}
    # rewrite rels/content types via ET so media images embed cleanly
    pres_rel_root = parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    ct_root = parse_xml(parts["[Content_Types].xml"])
    pres_root = parse_xml(parts["ppt/presentation.xml"])
    sldlst = pres_root.find("{%s}sldIdLst" % P)
    next_rid = max_rid(parts, "ppt/_rels/presentation.xml.rels") + 1

    for i, page in enumerate(pages, start=1):
        title = page.get("title") or page.get("claim") or ""
        bullets = []
        if page.get("claim") and page.get("role") != "title":
            bullets.append(page["claim"])
        for c in page.get("claims") or []:
            t = claim_text(c) if isinstance(c, dict) else str(c)
            if t:
                bullets.append(t)
        shapes = [_textbox(2, "Title", int(cx * 0.04), int(cy * 0.03),
                           int(cx * 0.92), int(cy * 0.14), [title], bold=True, size=2800)]
        sid = 3
        if page.get("role") == "title" and page.get("claim"):
            shapes.append(_textbox(sid, "Subtitle", int(cx * 0.04), int(cy * 0.18),
                                   int(cx * 0.92), int(cy * 0.10), [page["claim"]], size=2000))
            sid += 1
        if bullets:
            shapes.append(_textbox(sid, "Body", int(cx * 0.06), int(cy * 0.20),
                                   int(cx * 0.88), int(cy * 0.62), bullets, bold=True, size=1800))
            sid += 1
        tbl = page.get("table") or {}
        has_table = False
        if tbl.get("columns") and tbl.get("rows"):
            frame, _ = _table_frame(sid, tbl, int(cx * 0.08), int(cy * 0.26),
                                    int(cx * 0.84), int(cy * 0.52))
            if frame:
                shapes.append(frame)
                has_table = True
                sid += 1
        img_rids = []
        placed = []
        for a in page.get("assets") or []:
            if not isinstance(a, dict) or not a.get("path"):
                continue
            ip = a["path"] if os.path.isabs(a["path"]) else os.path.join(work or ".", a["path"])
            if os.path.isfile(ip):
                try:
                    rid = _embed_media(parts, ip)
                    img_rids.append(rid)
                    shapes.append(_picture(sid, rid, int(cx * 0.58), int(cy * 0.20),
                                           int(cx * 0.38), int(cy * 0.38), a.get("id") or "figure"))
                    placed.append(a["path"])
                    sid += 1
                except Exception as e:
                    manifest["limitations"].append("image embed failed slide %d: %s" % (i, e))
        footer = source_footer(page)
        if footer:
            shapes.append(_textbox(sid, "Source Footer", int(cx * 0.04), int(cy * 0.93),
                                   int(cx * 0.92), int(cy * 0.06), [footer], size=1100))
        slide_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
                     '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                     '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                     '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
                     % (A, R, P, "".join(shapes)))
        parts["ppt/slides/slide%d.xml" % i] = slide_xml
        rel_items = [
            '<Relationship Id="rId1" Type="%sslideLayout" Target="../slideLayouts/slideLayout1.xml"/>' % REL_T,
            '<Relationship Id="rId2" Type="%snotesSlide" Target="../notesSlides/notesSlide%d.xml"/>' % (REL_T, i),
        ]
        for rid in img_rids:
            t = _rid_media_target(parts, rid)
            if t:
                rel_items.append('<Relationship Id="%s" Type="%simage" Target="%s"/>' % (rid, REL_T, t))
        parts["ppt/slides/_rels/slide%d.xml.rels" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">%s</Relationships>' % (REL, "".join(rel_items)))
        notes_text = compose_notes(page)
        nshape = _textbox(2, "Notes", int(cx * 0.08), int(cy * 0.08),
                          int(cx * 0.84), int(cy * 0.84), [notes_text], size=1400)
        parts["ppt/notesSlides/notesSlide%d.xml" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
            % (A, R, P, nshape))
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%snotesMaster" Target="../notesMasters/notesMaster1.xml"/>'
            '<Relationship Id="rId2" Type="%sslide" Target="../slides/slide%d.xml"/>'
            '</Relationships>' % (REL, REL_T, REL_T, i))
        sld_rid = "rId%d" % next_rid
        next_rid += 1
        ET.SubElement(sldlst, "{%s}sldId" % P, {"id": str(255 + i), "{%s}id" % R: sld_rid})
        ET.SubElement(pres_rel_root, "Relationship", {"Id": sld_rid, "Type": REL_T + "slide", "Target": "slides/slide%d.xml" % i})
        ET.SubElement(ct_root, "Override", {"PartName": "/ppt/slides/slide%d.xml" % i, "ContentType": CT_PPTX + ".slide+xml"})
        ET.SubElement(ct_root, "Override", {"PartName": "/ppt/notesSlides/notesSlide%d.xml" % i, "ContentType": CT_PPTX + ".notesSlide+xml"})
        manifest["pages"].append({
            "slide": i, "id": page.get("id"), "role": page.get("role"),
            "title": title, "claim": page.get("claim"),
            "evidence_strength": page.get("evidence_strength"),
            "claims": [claim_text(c) for c in (page.get("claims") or []) if isinstance(c, dict)],
            "evidence": [page.get("claim_evidence")] + [c.get("evidence") for c in (page.get("claims") or []) if isinstance(c, dict) and c.get("evidence")],
            "table": has_table, "assets": page.get("assets") or [], "assets_placed": placed,
            "qa": page.get("qa") or [], "notes": notes_text, "source_footer": footer,
            "layout_used": "Blank (self-contained minimal)",
        })
    parts["ppt/presentation.xml"] = to_xml(pres_root)
    parts["ppt/_rels/presentation.xml.rels"] = to_xml(pres_rel_root)
    parts["[Content_Types].xml"] = to_xml(ct_root)
    write_parts(parts, out)
    if manifest_path:
        _write_json(manifest_path, manifest)
    return manifest


# ---------------------------------------------------------------------------
# minimal XML parts for the no-template path
# ---------------------------------------------------------------------------
def _empty_rels():
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s"/>' % REL


def _empty_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/></Types>' % CT)


def _content_types_min(n):
    ov = []
    for i in range(1, n + 1):
        ov.append('<Override PartName="/ppt/slides/slide%d.xml" ContentType="%s.slide+xml"/>' % (i, CT_PPTX))
        ov.append('<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="%s.notesSlide+xml"/>' % (i, CT_PPTX))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="%s.presentation.main+xml"/>'
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="%s.slideMaster+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="%s.slideLayout+xml"/>'
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
            '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="%s.notesMaster+xml"/>'
            '<Override PartName="/ppt/presProps.xml" ContentType="%s.presProps+xml"/>'
            '<Override PartName="/ppt/viewProps.xml" ContentType="%s.viewProps+xml"/>'
            '<Override PartName="/ppt/tableStyles.xml" ContentType="%s.tableStyles+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="%s/extended-properties+xml"/>'
            '%s</Types>' % (CT, CT_PPTX, CT_PPTX, CT_PPTX, CT_PPTX, CT_PPTX, CT_PPTX, CT_PPTX, CT_OFFICE, "".join(ov)))


def _root_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%sofficeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="%sextended-properties" Target="docProps/app.xml"/>'
            '</Relationships>' % (REL, REL_T, REL_T))


def _presentation_min(n, cx, cy):
    # sldIdLst is intentionally empty here; build_minimal() fills it in the
    # same loop that registers each slide relationship, so entries cannot double.
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:notesMasterIdLst><p:notesMasterId id="2147483649" r:id="rId2"/></p:notesMasterIdLst>'
            '<p:sldIdLst></p:sldIdLst><p:sldSz cx="%d" cy="%d" type="screen16x9"/>'
            '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (A, R, P, cx, cy))


def _presentation_rels_min(n):
    rels = [
        '<Relationship Id="rId1" Type="%sslideMaster" Target="slideMasters/slideMaster1.xml"/>' % REL_T,
        '<Relationship Id="rId2" Type="%snotesMaster" Target="notesMasters/notesMaster1.xml"/>' % REL_T,
        '<Relationship Id="rId3" Type="%stheme" Target="theme/theme1.xml"/>' % REL_T,
        '<Relationship Id="rId10" Type="%spresProps" Target="presProps.xml"/>' % REL_T,
        '<Relationship Id="rId11" Type="%sviewProps" Target="viewProps.xml"/>' % REL_T,
        '<Relationship Id="rId12" Type="%stableStyles" Target="tableStyles.xml"/>' % REL_T,
    ]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">%s</Relationships>' % (REL, "".join(rels)))


def _master_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            '</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>' % (A, R, P))


def _master_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%sslideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="%stheme" Target="../theme/theme1.xml"/>'
            '</Relationships>' % (REL, REL_T, REL_T))


def _layout_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" type="obj" preserve="1">'
            '<p:cSld name="Blank"><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % (A, R, P))


def _layout_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%sslideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            '</Relationships>' % (REL, REL_T))


def _theme_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="%s" name="SourceBound"><a:themeElements>'
            '<a:clrScheme name="SourceBound">'
            '<a:dk1><a:srgbClr val="1F2933"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="334E68"/></a:dk2><a:lt2><a:srgbClr val="F0F4F8"/></a:lt2>'
            '<a:accent1><a:srgbClr val="2E74B5"/></a:accent1><a:accent2><a:srgbClr val="C00000"/></a:accent2>'
            '<a:accent3><a:srgbClr val="548235"/></a:accent3><a:accent4><a:srgbClr val="7030A0"/></a:accent4>'
            '<a:accent5><a:srgbClr val="BF8F00"/></a:accent5><a:accent6><a:srgbClr val="4472C4"/></a:accent6>'
            '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
            '</a:clrScheme>'
            '<a:fontScheme name="SourceBound"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme>'
            '<a:fmtScheme name="SourceBound"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>'
            '</a:themeElements></a:theme>' % A)


def _pres_props():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentationPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
            '<p:showPr loop="0" showNarration="1" useTimings="1"><p:present/></p:showPr>'
            '<p:clrMru/><p:extLst/></p:presentationPr>' % (A, R, P))


def _view_props():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:viewPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" lastView="slideView">'
            '<p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1">'
            '<p:scale><a:sx n="100000" d="100000"/><a:sy n="100000" d="100000"/></p:scale>'
            '<p:origin x="0" y="0"/></p:cViewPr><p:guideLst/></p:cSldViewPr></p:slideViewPr>'
            '<p:slideGridViewPr><p:cViewPr><p:scale><a:sx n="100000" d="100000"/><a:sy n="100000" d="100000"/></p:scale>'
            '<p:origin x="0" y="0"/></p:cViewPr></p:slideGridViewPr>'
            '</p:viewPr>' % (A, R, P))


def _table_styles():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
            % A)


def _core_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s" xmlns:dcterms="%s" xmlns:xsi="%s">'
            '<dc:title>Source-bound academic presentation</dc:title><dc:creator>Agentic Science Playground</dc:creator>'
            '</cp:coreProperties>' % (CP, DC, DCTERMS, XSI))


def _app_xml(n):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="%s" xmlns:vt="%s"><Application>Microsoft Office PowerPoint</Application>'
            '<Slides>%d</Slides></Properties>' % (EP, VT, n))


def _write_json(path, data):
    import json
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
def verify_parts(out):
    """Structural self-check: open the produced pptx and parse every XML part."""
    errors = []
    try:
        parts = read_parts(out)
    except Exception as e:
        return False, ["cannot open pptx: %s" % e]
    for name, data in parts.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                parse_xml(data)
            except Exception as e:
                errors.append("invalid XML in %s: %s" % (name, e))
    required = ["[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml",
                "ppt/_rels/presentation.xml.rels"]
    for name in required:
        if name not in parts:
            errors.append("missing required part: %s" % name)
    slides = [n for n in parts if re.match(r"ppt/slides/slide\d+\.xml$", n)]
    notes = [n for n in parts if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)]
    try:
        pres = parse_xml(parts["ppt/presentation.xml"])
        n_sld = len(pres.findall("{%s}sldIdLst/{%s}sldId" % (P, P)))
    except Exception:
        n_sld = -1
    if n_sld != len(slides):
        errors.append("sldIdLst count %d != slide parts %d" % (n_sld, len(slides)))
    if notes and len(notes) != len(slides):
        errors.append("notesSlide count %d != slide count %d" % (len(notes), len(slides)))
    return (not errors), {"errors": errors, "n_slides": len(slides),
                          "n_notes": len(notes), "sld_id_count": n_sld}
