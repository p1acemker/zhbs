from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


IMAGE_TAGS = {
    qn("w:drawing"),
    qn("w:pict"),
}


def iter_body_blocks(doc):
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield "paragraph", child
        elif child.tag == qn("w:tbl"):
            yield "table", child


def paragraph_has_image(paragraph_element) -> bool:
    return any(node.tag in IMAGE_TAGS for node in paragraph_element.iter())


def para_from_element(doc, paragraph_element):
    for paragraph in doc.paragraphs:
        if paragraph._p is paragraph_element:
            return paragraph
    return None


def caption_issue_targets(audit_json: Path) -> list[tuple[int | None, str]]:
    data = json.loads(audit_json.read_text(encoding="utf-8"))
    targets: list[tuple[int | None, str]] = []
    for issue in data.get("issues", []):
        if issue.get("code") != "IMAGE_CAPTION_NUMBER":
            continue
        expected = str(issue.get("expected", "")).strip()
        if not expected:
            continue
        # Keep the expected numeric prefix, but preserve the more natural
        # existing suffix used by the formatted document.
        match = re.match(r"^(图\s+[0-9.]+)\s+名称$", expected)
        target = f"{match.group(1)} 图片名称" if match else expected
        location_match = re.search(r"图片段落(\d+)", str(issue.get("location", "")))
        block_no = int(location_match.group(1)) if location_match else None
        targets.append((block_no, target))
    return targets


def find_next_caption_paragraph(doc, blocks, image_index):
    for next_kind, next_element in blocks[image_index + 1 :]:
        if next_kind != "paragraph":
            continue
        paragraph = para_from_element(doc, next_element)
        if paragraph is not None and paragraph.text.strip():
            return paragraph
    return None


def find_caption_for_reported_block(doc, blocks, block_no: int):
    zero_index = block_no - 1
    search_indexes = [zero_index]
    for distance in range(1, 9):
        search_indexes.extend([zero_index - distance, zero_index + distance])

    for index in search_indexes:
        if index < 0 or index >= len(blocks):
            continue
        kind, element = blocks[index]
        if kind == "paragraph" and paragraph_has_image(element):
            caption = find_next_caption_paragraph(doc, blocks, index)
            if caption is not None:
                return caption
    return None


def find_image_caption_paragraphs(doc):
    blocks = list(iter_body_blocks(doc))
    caption_paragraphs = []
    for index, (kind, element) in enumerate(blocks):
        if kind != "paragraph" or not paragraph_has_image(element):
            continue
        caption = find_next_caption_paragraph(doc, blocks, index)
        if caption is not None:
            caption_paragraphs.append(caption)
    return caption_paragraphs


def set_paragraph_text(paragraph, text: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def main() -> int:
    parser = argparse.ArgumentParser(description="Fix image caption numbering from a bid DOCX audit JSON.")
    parser.add_argument("docx", type=Path)
    parser.add_argument("--audit-json", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    targets = caption_issue_targets(args.audit_json)
    if not targets:
        raise SystemExit("No IMAGE_CAPTION_NUMBER targets found in audit JSON.")

    doc = Document(str(args.docx))
    blocks = list(iter_body_blocks(doc))
    captions = []
    for block_no, target in targets:
        paragraph = find_caption_for_reported_block(doc, blocks, block_no) if block_no else None
        if paragraph is None:
            captions = find_image_caption_paragraphs(doc)
            break
        captions.append(paragraph)

    if not captions:
        captions = find_image_caption_paragraphs(doc)
    if len(captions) < len(targets):
        raise SystemExit(f"Found {len(captions)} image captions, but audit expects {len(targets)} fixes.")

    for paragraph, (_block_no, target) in zip(captions, targets):
        set_paragraph_text(paragraph, target)

    args.out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(args.out))
    print(f"Updated {len(targets)} image captions -> {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
