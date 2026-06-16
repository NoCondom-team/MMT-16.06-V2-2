#!/usr/bin/env python3
"""Convert text.docx content to HTML and update index.html."""

import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"w": W_NS, "r": R_NS, "a": A_NS}

COLOR_MAP = {
    "ff0000": "red",
    "0000ff": "blue",
    "008000": "green",
    "000000": "black",
}

SPEAKER_RE = re.compile(
    r"^(Журналист:|Доктор Норпулатов[^:]*:|Fardona YAXSHIBOYEVA:|Dr\. Norpulatov:)\s*(.*)$",
    re.DOTALL,
)
FORM_MARKER = "ЗДЕСЬ ФОРМА"
INDENT = "                          "


def split_checkmarks(text):
    parts = re.split(r"(?=✓)", text)
    return [p.strip() for p in parts if p.strip()]


def postprocess_html(html):
    lines = html.split("\n")
    result = []
    for line in lines:
        if "<p>" in line and line.count("✓") > 1:
            inner = re.sub(r"^" + re.escape(INDENT) + r"<p>|</p>$", "", line)
            for item in split_checkmarks(inner):
                result.append(f"{INDENT}<p>{item}</p>")
            continue
        if re.search(r"<p>⚠️", line) and "ВНИМАНИЕ" in line:
            inner = re.sub(r"^" + re.escape(INDENT) + r"<p>|</p>$", "", line)
            inner = inner.replace("⚠️", "").strip()
            inner = re.sub(r"<b>\s*", "<b>", inner)
            result.append(f"{INDENT}<h1>⚠️{inner}</h1>")
            continue
        result.append(line)
    return "\n".join(result)


def w_val(el, attr="val"):
    if el is None:
        return None
    return el.get(f"{{{W_NS}}}{attr}")


def color_name(hex_color):
    if not hex_color or hex_color == "auto":
        return None
    return COLOR_MAP.get(hex_color.lower(), f"#{hex_color}")


def wrap_inline(text, bold=False, italic=False, color=None):
  if not text:
      return ""
  inner = text
  if italic:
      inner = f"<i>{inner}</i>"
  if bold:
      inner = f"<b>{inner}</b>"
  if color:
      inner = f'<span style="color: {color}">{inner}</span>'
  return inner


def process_runs(paragraph):
    parts = []
    for child in paragraph:
        tag = child.tag.split("}")[-1]
        if tag == "r":
            r_pr = child.find("w:rPr", NS)
            bold = r_pr is not None and r_pr.find("w:b", NS) is not None
            italic = r_pr is not None and r_pr.find("w:i", NS) is not None
            color_el = r_pr.find("w:color", NS) if r_pr is not None else None
            color = color_name(w_val(color_el))
            text = "".join(t.text or "" for t in child.findall("w:t", NS))
            if text:
                parts.append(wrap_inline(text, bold, italic, color))
        elif tag == "hyperlink":
            for r in child.findall("w:r", NS):
                parts.extend(process_runs_element(r))
    return parts


def process_runs_element(run):
    r_pr = run.find("w:rPr", NS)
    bold = r_pr is not None and r_pr.find("w:b", NS) is not None
    italic = r_pr is not None and r_pr.find("w:i", NS) is not None
    color_el = r_pr.find("w:color", NS) if r_pr is not None else None
    color = color_name(w_val(color_el))
    text = "".join(t.text or "" for t in run.findall("w:t", NS))
    return [wrap_inline(text, bold, italic, color)] if text else []


def get_images(paragraph, rels):
    images = []
    for blip in paragraph.iter(f"{{{A_NS}}}blip"):
        embed = blip.get(f"{{{R_NS}}}embed")
        if embed and embed in rels:
            images.append(rels[embed])
    return images


def paragraph_plain_text(paragraph):
    return "".join(t.text or "" for t in paragraph.iter(f"{{{W_NS}}}t"))


def is_fully_bold(paragraph):
    has_text = False
    for r in paragraph.findall("w:r", NS):
        text = "".join(t.text or "" for t in r.findall("w:t", NS))
        if not text:
            continue
        has_text = True
        r_pr = r.find("w:rPr", NS)
        if r_pr is None or r_pr.find("w:b", NS) is None:
            return False
    return has_text


def is_list_item(paragraph):
    p_pr = paragraph.find("w:pPr", NS)
    if p_pr is None:
        return False
    return p_pr.find("w:numPr", NS) is not None


def render_image(media_path, img_counter):
    ext = Path(media_path).suffix.lower()
    if ext == ".jpg":
        ext = ".jpeg"
    filename = f"image{img_counter}{ext}"
    return (
        f'{INDENT}<p style="text-align: center">\n'
        f'{INDENT}  <img loading="lazy" src="docx_media/{filename}" style="max-width: 700px; width: 100%" />\n'
        f"{INDENT}</p>"
    ), filename, media_path


def render_paragraph_html(inner_html, is_title=False, is_heading=False):
    plain = re.sub(r"<[^>]+>", "", inner_html).strip()
    if not plain and not inner_html.strip():
        return ""

    if is_title:
        return f'{INDENT}<h1 style="text-align: center"><b>{plain}</b></h1>'

    if is_heading:
        return f"{INDENT}<h1><b>{plain}</b></h1>"

    if plain.startswith("✓") or is_list_item_flag:
        return f"{INDENT}<p>{inner_html}</p>"

    return f"{INDENT}<p>{inner_html}</p>"


def split_speaker(paragraph_html, plain):
    m = SPEAKER_RE.match(plain)
    if not m:
        return None
    label, rest = m.group(1), m.group(2).strip()
    blocks = [f"{INDENT}<h1><b>{label}</b></h1>"]
    if rest:
        rest_html = paragraph_html
        label_plain = label
        if rest_html.startswith(f"<b>{label_plain}</b>"):
            rest_html = rest_html[len(f"<b>{label_plain}</b>") :].lstrip()
        elif rest_html.startswith(label_plain):
            rest_html = rest_html[len(label_plain) :].lstrip()
        rest_html = rest_html.lstrip(": ").lstrip()
        if rest_html:
            blocks.append(f"{INDENT}<p>{rest_html}</p>")
    return "\n".join(blocks)


def convert_docx(docx_path, media_dir):
    media_dir = Path(media_dir)
    media_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(docx_path) as zf:
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
        rels = {rel.get("Id"): rel.get("Target") for rel in rels_root}
        media_files = {name: zf.read(name) for name in zf.namelist() if name.startswith("word/media/")}

    body = doc_root.find("w:body", NS)
    html_before = []
    html_after = []
    target = html_before
    img_counter = 0
    first_para = True
    form_found = False

    for element in body:
        tag = element.tag.split("}")[-1]
        if tag == "tbl":
            rows_html = []
            for row in element.findall("w:tr", NS):
                cells = []
                for cell in row.findall("w:tc", NS):
                    cell_parts = []
                    for p in cell.findall("w:p", NS):
                        t = paragraph_plain_text(p)
                        if t.strip():
                            cell_parts.append(t.strip())
                    cells.append(" ".join(cell_parts))
                if any(cells):
                    rows_html.append(f"{INDENT}<p>{' | '.join(cells)}</p>")
            block = "\n".join(rows_html)
            target.append(block)
            continue

        if tag != "p":
            continue

        plain = paragraph_plain_text(element)
        if FORM_MARKER in plain:
            form_found = True
            pre_form = plain.split(FORM_MARKER)[0].strip()
            if pre_form:
                pre_html = "".join(process_runs(element))
                pre_html = pre_html.split(FORM_MARKER)[0]
                speaker_block = split_speaker(pre_html, pre_form)
                if speaker_block:
                    target.append(speaker_block)
                elif pre_html.strip():
                    target.append(f"{INDENT}<p>{pre_html.strip()}</p>")
            post_form = plain.split(FORM_MARKER, 1)[1].strip()
            target = html_after
            if post_form:
                post_html = "".join(process_runs(element))
                post_parts = post_html.split(FORM_MARKER, 1)
                rest_html = post_parts[1] if len(post_parts) > 1 else ""
                speaker_block = split_speaker(rest_html, post_form)
                if speaker_block:
                    target.append(speaker_block)
                elif rest_html.strip():
                    target.append(f"{INDENT}<p>{rest_html.strip()}</p>")
            continue

        images = get_images(element, rels)
        runs_html = "".join(process_runs(element))

        for media_rel in images:
            img_counter += 1
            media_path = f"word/{media_rel}"
            block, filename, _ = render_image(media_rel, img_counter)
            target.append(block)
            src = media_dir / filename
            if media_path in media_files:
                src.write_bytes(media_files[media_path])

        if not plain.strip() and not runs_html.strip():
            continue

        global is_list_item_flag
        is_list_item_flag = is_list_item(element)

        if first_para:
            first_para = False
            target.append(f'{INDENT}<h1 style="text-align: center"><b>{plain}</b></h1>')
            continue

        if is_fully_bold(element) and len(plain) < 250:
            target.append(f"{INDENT}<h1><b>{plain}</b></h1>")
            continue

        speaker_block = split_speaker(runs_html, plain)
        if speaker_block:
            target.append(speaker_block)
            continue

        if is_list_item_flag:
            list_text = plain if plain.startswith("✓") else f"✓ {plain}"
            target.append(f"{INDENT}<p>{list_text}</p>")
            continue

        target.append(f"{INDENT}<p>{runs_html}</p>")

    before = postprocess_html("\n".join(html_before))
    after = postprocess_html("\n".join(html_after))
    return before, after, form_found


def update_index_html(index_path, before_form, after_form):
    with open(index_path, encoding="utf-8") as f:
        html = f.read()

    span_open = '<span style="color: black !important">'
    oneform = '<span id="oneform"></span>'
    comments = '<div data-name="div-4o5knr8aa" id="comments">'

    span_start = html.index(span_open)
    oneform_start = html.index(oneform)
    form_block_start = html.index('<div id="form-block">', oneform_start)

    depth = 0
    i = form_block_start
    form_block_end = None
    while i < len(html):
        if html.startswith("<div", i):
            depth += 1
            i = html.index(">", i) + 1
            continue
        if html.startswith("</div>", i):
            depth -= 1
            if depth == 0:
                form_block_end = i + len("</div>")
                break
            i += 6
            continue
        i += 1

    comments_start = html.index(comments)
    span_close = html.rindex("</span>", form_block_end, comments_start)

    form_section = html[oneform_start:form_block_end]
    if not form_section.startswith(INDENT):
        form_section = INDENT + form_section.lstrip()
    tail = html[span_close:]

    new_content = (
        html[: span_start + len(span_open)]
        + "\n"
        + before_form
        + "\n"
        + form_section
        + "\n"
        + after_form
        + "\n"
        + tail
    )

    title_match = re.search(r"<h1[^>]*><b>(.*?)</b></h1>", before_form, re.DOTALL)
    if title_match:
        title = title_match.group(1).strip()
        new_content = re.sub(
            r"(<title>\s*)(.*?)(\s*</title>)",
            lambda m: m.group(1) + title + m.group(3),
            new_content,
            count=1,
            flags=re.DOTALL,
        )

    with open(index_path, "w", encoding="utf-8") as f:
        f.write(new_content)


def main():
    workspace = Path("/workspace")
    before, after, form_found = convert_docx(workspace / "text.docx", workspace / "docx_media")
    if not form_found:
        raise SystemExit("Form marker 'ЗДЕСЬ ФОРМА' not found in docx")
    update_index_html(workspace / "index.html", before, after)
    print(f"Converted successfully. Images: {len(list((workspace / 'docx_media').glob('*')))}")
    print(f"Before form lines: {before.count(chr(10))}")
    print(f"After form lines: {after.count(chr(10))}")


if __name__ == "__main__":
    main()
