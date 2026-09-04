"""
Mail-merge engine for Incorporation Document Generator.

Replaces Word MERGEFIELDs in .docx templates with values from a dict, and
optionally performs cross-run plain-text find-and-replace.
Handles both <w:fldSimple> and complex <w:fldChar> field constructs.
"""
from __future__ import annotations
import re
import zipfile
from pathlib import Path
from datetime import datetime, date
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
NSMAP = {"w": W_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def format_value(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d %B %Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _replace_in_fld_simple(root, values):
    for fld in root.iter(f"{W}fldSimple"):
        instr = fld.get(f"{W}instr") or ""
        m = re.search(r'MERGEFIELD\s+"?([^"\s\\]+)', instr)
        if not m:
            continue
        field_name = m.group(1)
        if field_name not in values:
            continue
        value = format_value(values[field_name])
        ts = list(fld.iter(f"{W}t"))
        if not ts:
            continue
        ts[0].text = value
        if value and value != value.strip():
            ts[0].set(XML_SPACE, "preserve")
        for t in ts[1:]:
            t.text = ""


def _replace_in_complex_fields(root, values):
    for paragraph in root.iter(f"{W}p"):
        runs = paragraph.findall(f"{W}r")
        i = 0
        while i < len(runs):
            r = runs[i]
            fldchars = r.findall(f"{W}fldChar")
            if any((fc.get(f"{W}fldCharType") == "begin") for fc in fldchars):
                instr_text = ""
                separator_idx = None
                end_idx = None
                for j in range(i, len(runs)):
                    rj = runs[j]
                    for it in rj.findall(f"{W}instrText"):
                        instr_text += (it.text or "")
                    for fc in rj.findall(f"{W}fldChar"):
                        ft = fc.get(f"{W}fldCharType")
                        if ft == "separate" and separator_idx is None:
                            separator_idx = j
                        elif ft == "end" and end_idx is None:
                            end_idx = j
                            break
                    if end_idx is not None:
                        break
                if end_idx is not None and separator_idx is not None and separator_idx < end_idx:
                    m = re.search(r'MERGEFIELD\s+"?([^"\s\\]+)', instr_text)
                    if m:
                        field_name = m.group(1)
                        if field_name in values:
                            value = format_value(values[field_name])
                            wrote = False
                            for j in range(separator_idx + 1, end_idx):
                                for t in runs[j].findall(f"{W}t"):
                                    t.text = value if not wrote else ""
                                    if not wrote and value and value != value.strip():
                                        t.set(XML_SPACE, "preserve")
                                    wrote = True
                    i = end_idx + 1
                    continue
            i += 1


def _process_xml(xml_bytes, values):
    root = etree.fromstring(xml_bytes)
    _replace_in_fld_simple(root, values)
    _replace_in_complex_fields(root, values)
    return root


def apply_text_replacements_across_runs(root, text_replacements):
    """Replace strings that may span multiple <w:t> runs in the same paragraph."""
    if not text_replacements:
        return
    for p in root.iter(f"{W}p"):
        ts = []
        for r in p.findall(f".//{W}r"):
            for t in r.findall(f"{W}t"):
                ts.append(t)
        if not ts:
            continue
        for old, new in text_replacements.items():
            if not old:
                continue
            current_texts = [t.text or "" for t in ts]
            full = "".join(current_texts)
            if old not in full:
                continue
            offsets = []
            pos = 0
            for txt in current_texts:
                offsets.append((pos, pos + len(txt)))
                pos += len(txt)
            spans = []
            cursor = 0
            idx = full.find(old, cursor)
            while idx != -1:
                spans.append((idx, idx + len(old)))
                cursor = idx + len(old)
                idx = full.find(old, cursor)
            new_texts = list(current_texts)
            for start, end in reversed(spans):
                placed = False
                for run_idx, (s, e) in enumerate(offsets):
                    if e <= start or s >= end:
                        continue
                    local_start = max(0, start - s)
                    local_end = min(e - s, end - s)
                    cur = new_texts[run_idx]
                    if not placed:
                        new_texts[run_idx] = cur[:local_start] + new + cur[local_end:]
                        placed = True
                    else:
                        new_texts[run_idx] = cur[:local_start] + cur[local_end:]
            for t, txt in zip(ts, new_texts):
                t.text = txt
                if txt and txt != txt.strip():
                    t.set(XML_SPACE, "preserve")


def read_paragraph_text_with_marker(template_path, marker):
    """Return the full text of the first paragraph containing `marker`."""
    with zipfile.ZipFile(template_path) as z:
        xml = z.read("word/document.xml")
    root = etree.fromstring(xml)
    for p in root.iter(f"{W}p"):
        txt = "".join((t.text or "") for r in p.findall(f".//{W}r") for t in r.findall(f"{W}t"))
        if marker in txt:
            return txt
    return None


def flatten_merge_fields(root):
    """Convert populated MERGEFIELDs into plain static text so the OUTPUT document
    contains no live field codes. Only MERGEFIELDs are flattened - other field
    types (PAGE, NUMPAGES, etc., e.g. footer page numbers) are left intact."""
    # 1) simple fields: <w:fldSimple instr="MERGEFIELD X">runs</w:fldSimple> -> its runs
    for fld in list(root.iter(f"{W}fldSimple")):
        instr = fld.get(f"{W}instr") or ""
        if "MERGEFIELD" not in instr.upper():
            continue
        parent = fld.getparent()
        if parent is None:
            continue
        idx = list(parent).index(fld)
        for j, child in enumerate(list(fld)):
            parent.insert(idx + j, child)
        parent.remove(fld)

    # 2) complex fields: drop the begin..separate plumbing + the end run,
    #    keep only the result runs (the merged value).
    for p in root.iter(f"{W}p"):
        runs = p.findall(f"{W}r")
        to_remove = []
        i = 0
        while i < len(runs):
            r = runs[i]
            if any(fc.get(f"{W}fldCharType") == "begin" for fc in r.findall(f"{W}fldChar")):
                instr_text = ""
                sep = end = None
                j = i
                while j < len(runs):
                    rj = runs[j]
                    for it in rj.findall(f"{W}instrText"):
                        instr_text += (it.text or "")
                    for fc in rj.findall(f"{W}fldChar"):
                        ft = fc.get(f"{W}fldCharType")
                        if ft == "separate" and sep is None:
                            sep = j
                        elif ft == "end" and end is None:
                            end = j
                    if end is not None:
                        break
                    j += 1
                if end is not None and "MERGEFIELD" in instr_text.upper():
                    if sep is not None:
                        to_remove.extend(runs[i:sep + 1])   # begin..separate (+instr)
                        to_remove.append(runs[end])          # end marker
                    else:
                        to_remove.extend(runs[i:end + 1])    # no result -> drop whole field
                    i = end + 1
                    continue
            i += 1
        for r in to_remove:
            rp = r.getparent()
            if rp is not None:
                rp.remove(r)


def merge_docx(template_path, output_path, values, text_replacements=None):
    template_path = Path(template_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(template_path, "r") as zin:
        names = zin.namelist()
        contents = {n: zin.read(n) for n in names}

    target_re = re.compile(r"^word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$")
    for name in list(contents.keys()):
        if target_re.match(name):
            xml = contents[name]
            root = _process_xml(xml, values)
            if text_replacements:
                apply_text_replacements_across_runs(root, text_replacements)
            flatten_merge_fields(root)
            new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            contents[name] = new_xml

    tmp_path = output_path.with_suffix(output_path.suffix + ".tmp")
    if tmp_path.exists():
        tmp_path.unlink()
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in contents.items():
            zout.writestr(name, data)
    if output_path.exists():
        output_path.unlink()
    tmp_path.rename(output_path)


def find_unresolved_placeholders(docx_path):
    """Post-merge integrity check.

    Scan a finished .docx for merge placeholders that were never populated,
    i.e. visible chevron markers like «Field_Name» left in the body,
    headers or footers. A field inserted in Word but never calculated renders
    as its chevron name; catching these prevents shipping a pack that looks
    done but still shows placeholders. Returns a sorted list of placeholder
    names found (empty list => clean).
    """
    found = set()
    with zipfile.ZipFile(docx_path) as z:
        for name in z.namelist():
            if re.match(r"^word/(document|header\d+|footer\d+)\.xml$", name):
                root = etree.fromstring(z.read(name))
                body = "".join((t.text or "") for t in root.iter(f"{W}t"))
                for m in re.finditer(r"«([^»]+)»", body):
                    found.add(m.group(1).strip())
    return sorted(found)
