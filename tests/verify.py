"""산출물 검증: zip 무결성·relationship 정합성·오피스 라이브러리 열림·개체 수·수식."""
import html, json, re, sys, zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "out"
REPORT = {}
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
}

def check_package(path: Path):
    info = {"file": path.name, "size": path.stat().st_size, "parts": 0, "zip_ok": None,
            "xml_errors": [], "missing_rels": [], "missing_content_types": [], "dup_parts": []}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        info["parts"] = len(names)
        info["dup_parts"] = sorted({n for n in names if names.count(n) > 1})
        bad = z.testzip()
        info["zip_ok"] = bad is None
        if bad:
            info["zip_bad_member"] = bad
        # XML parse
        for n in names:
            if n.endswith((".xml", ".rels")):
                try:
                    ET.fromstring(z.read(n))
                except Exception as e:
                    info["xml_errors"].append(f"{n}: {e}")
        # rels targets exist
        for n in names:
            if not n.endswith(".rels"):
                continue
            base = n.replace("_rels/", "").rsplit(".rels", 1)[0]
            base_dir = "/".join(base.split("/")[:-1])
            root = ET.fromstring(z.read(n))
            for rel in root:
                target = rel.get("Target")
                if not target or rel.get("TargetMode") == "External":
                    continue
                parts = []
                if target.startswith("/"):
                    parts = [target.lstrip("/")]
                else:
                    parts = [p for p in (base_dir + "/" + target).split("/") if p]
                    resolved = []
                    for p in parts:
                        if p == "..":
                            resolved = resolved[:-1] if resolved else []
                        elif p == ".":
                            continue
                        else:
                            resolved.append(p)
                    parts = resolved
                joined = "/".join(parts)
                if joined not in names:
                    info["missing_rels"].append(f"{n} -> {target}")
        # content types cover every part
        ct = ET.fromstring(z.read("[Content_Types].xml"))
        defaults = {d.get("Extension").lower() for d in ct if d.tag.endswith("Default")}
        overrides = {o.get("PartName").lstrip("/") for o in ct if o.tag.endswith("Override")}
        for n in names:
            if n.endswith("/"):
                continue
            ext = n.rsplit(".", 1)[-1].lower()
            if n in overrides or ext in defaults:
                continue
            info["missing_content_types"].append(n)
    return info

def check_docx(path: Path):
    import docx
    d = docx.Document(str(path))
    text = "\n".join(p.text for p in d.paragraphs)
    for t in d.tables:
        for row in t.rows:
            text += "\n" + " | ".join(c.text for c in row.cells)
    with zipfile.ZipFile(path) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        charts = [n for n in z.namelist() if re.match(r"word/charts/chart\d+\.xml$", n)]
        refs = []
        for ch in charts:
            x = z.read(ch).decode("utf-8")
            refs += [html.unescape(m.replace("<c:f>","").replace("</c:f>","")) for m in re.findall(r"<c:f>[^<]+</c:f>", x)]
        embeds = [n for n in z.namelist() if n.startswith("word/embeddings/")]
        chart_frames = len(doc.findall(".//c:chart", {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}))
        headers = [n for n in z.namelist() if n.startswith("word/header")]
        footers = [n for n in z.namelist() if n.startswith("word/footer")]
        title_pg = len(doc.findall(".//w:titlePg", NS))
        styles = z.read("word/styles.xml").decode()
        footer = z.read("word/footer1.xml").decode() if "word/footer1.xml" in z.namelist() else ""
    return {
        "paragraphs": len(d.paragraphs),
        "tables": len(d.tables),
        "text_chars": len(text),
        "fonts_korean": "맑은 고딕" in styles,
        "charts": len(charts),
        "chart_frames_in_doc": chart_frames,
        "chart_refs": refs[:8],
        "embedded_workbooks": len(embeds),
        "header_parts": len(headers),
        "footer_parts": len(footers),
        "titlePg": title_pg,
        "page_field": "PAGE" in footer,
        "has_toc": "목차" in text,
        "has_sources": "참고 자료" in text,
        "has_verification": "데이터 검증 내역" in text,
        "sample_texts": {
            "제목": "2026년 4분기 신제품 출시 제안서" in text,
            "수치": "4조 2,000억" in text or "42,000" in text or "42000" in text,
            "출처표기": "[1]" in text,
            "합계": "합계" in text,
        },
    }

def check_pptx(path: Path):
    from pptx import Presentation
    prs = Presentation(str(path))
    tables = 0
    charts = 0
    texts = []
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.has_table:
                tables += 1
            if sh.has_chart:
                charts += 1
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append(sh.text_frame.text.strip())
    with zipfile.ZipFile(path) as z:
        refs = []
        for ch in [n for n in z.namelist() if re.match(r"ppt/charts/chart\d+\.xml$", n)]:
            refs += re.findall(r"<c:f>([^<]+)</c:f>", z.read(ch).decode())
        embeds = [n for n in z.namelist() if n.startswith("ppt/embeddings/")]
    return {
        "slides": len(prs.slides),
        "slide_width": prs.slide_width,
        "slide_height": prs.slide_height,
        "tables": tables,
        "charts": charts,
        "text_frames": len(texts),
        "chart_refs": refs[:6],
        "embedded_workbooks": len(embeds),
        "titles": [t for t in texts if len(t) < 40][:12],
        "has_source_slide": any("참고 자료" == t for t in texts),
        "has_verify_slide": any("데이터 검증 내역" == t for t in texts),
    }

def check_xlsx(path: Path):
    import openpyxl
    wb = openpyxl.load_workbook(str(path), data_only=False)
    wbv = openpyxl.load_workbook(str(path), data_only=True)
    formulas = []
    values = []
    for ws in wb.worksheets:
        wsv = wbv[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas.append((ws.title, c.coordinate, c.value, wsv[c.coordinate].value))
    charts = sum(len(ws._charts) for ws in wb.worksheets)
    freeze = {ws.title: ws.freeze_panes for ws in wb.worksheets}
    filters = {ws.title: (ws.auto_filter.ref if ws.auto_filter else None) for ws in wb.worksheets}
    with zipfile.ZipFile(path) as z:
        chart_xml = [n for n in z.namelist() if n.startswith("xl/charts/chart")]
        refs = []
        for ch in chart_xml:
            refs += re.findall(r"<c:f>([^<]+)</c:f>", z.read(ch).decode())
        calc = z.read("xl/workbook.xml").decode()
    return {
        "sheets": wb.sheetnames,
        "formulas": len(formulas),
        "formula_samples": formulas[:8],
        "formulas_with_cache": sum(1 for f in formulas if f[3] is not None),
        "charts": charts,
        "chart_refs": refs,
        "freeze_panes": freeze,
        "auto_filter": filters,
        "fullCalcOnLoad": "fullCalcOnLoad=\"1\"" in calc,
        "merged": {ws.title: len(ws.merged_cells.ranges) for ws in wb.worksheets},
    }

def main():
    files = sorted([f for f in OUT.glob("*.*") if f.suffix in (".docx", ".pptx", ".xlsx")])
    report = {}
    for f in files:
        key = f.stem
        entry = {"package": check_package(f)}
        try:
            if f.suffix == ".docx":
                entry.update(check_docx(f))
            elif f.suffix == ".pptx":
                entry.update(check_pptx(f))
            elif f.suffix == ".xlsx":
                entry.update(check_xlsx(f))
        except Exception as e:
            entry["open_error"] = f"{type(e).__name__}: {e}"
        report[key] = entry
    (OUT / "verify.json").write_text(json.dumps(report, ensure_ascii=False, indent=1))
    print(json.dumps(report, ensure_ascii=False, indent=1)[:6000])

if __name__ == "__main__":
    main()
