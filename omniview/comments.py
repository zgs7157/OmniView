"""文档批注后端：PDF 原生批注（PyMuPDF）与 Word 原生批注（python-docx），写回标准格式。"""
from __future__ import annotations

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

AUTHOR = "zgs7157"
INITIALS = "ZG"


# ==================== PDF 批注 ====================

def pdf_list_annot(doc) -> list[dict]:
    out: list[dict] = []
    try:
        n = len(doc)
    except Exception:
        return out
    for pno in range(n):
        page = doc.load_page(pno)
        try:
            it = page.annots()
            annots = list(it) if it is not None else []
        except Exception:
            continue
        for a in annots:
            try:
                if a.type and a.type[0] == fitz_link_code():
                    continue
            except Exception:
                pass
            info = a.info or {}
            r = a.rect
            out.append({
                "kind": "pdf",
                "key": a.xref,
                "page": pno + 1,
                "author": info.get("title", "") or "批注",
                "content": info.get("content", "") or "",
                "type_name": a.type[1] if a.type else "批注",
                "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1)),
            })
    return out


def fitz_link_code() -> int:
    try:
        import pymupdf
        return pymupdf.PDF_ANNOT_LINK
    except Exception:
        try:
            import fitz
            return fitz.PDF_ANNOT_LINK
        except Exception:
            return 2


def pdf_find_annot(doc, xref: int):
    for pno in range(len(doc)):
        page = doc.load_page(pno)
        for a in (list(page.annots() or [])):
            if a.xref == int(xref):
                return page, a
    return None, None


# ==================== Word (DOCX) 批注 ====================

def _anchor_info(doc, cid) -> tuple[str, int]:
    """找到某条批注锚定的段落文本与段落序号（找不到返回空串与 -1）。"""
    cid_s = str(cid)
    target = None
    for el in doc.element.findall(".//" + qn("w:commentRangeStart")):
        if el.get(qn("w:id")) == cid_s:
            target = el
            break
    if target is None:
        return "", -1
    node = target.getparent()
    while node is not None and node.tag != qn("w:p"):
        node = node.getparent()
    if node is None:
        return "", -1
    try:
        para = Paragraph(node, doc)
        text = para.text.strip()
        idx = next((i for i, p in enumerate(doc.paragraphs) if p._p is node), -1)
        return text, idx
    except Exception:
        return "", -1


def docx_list(path: str) -> list[dict]:
    from docx import Document
    d = Document(path)
    out = []
    for c in list(d.comments):
        cid = c.comment_id
        snippet, pidx = _anchor_info(d, cid)
        out.append({
            "kind": "docx",
            "key": str(cid),
            "cid": str(cid),
            "author": c.author or AUTHOR,
            "content": (c.text or "").strip(),
            "anchor": snippet,
            "para_idx": pidx,
            "timestamp": str(c.timestamp or "")[:16],
        })
    return out


def docx_paragraphs(path: str) -> list[tuple[int, str]]:
    """返回 [(段落索引, 预览文本)]，供添加批注时选择锚定段落。"""
    from docx import Document
    d = Document(path)
    res = []
    for i, p in enumerate(d.paragraphs):
        t = p.text.strip().replace("\n", " ")
        if t:
            res.append((i, t[:40] + ("…" if len(t) > 40 else "")))
    return res


def docx_add(path: str, para_idx: int, text: str) -> str:
    from docx import Document
    d = Document(path)
    ps = d.paragraphs
    if not ps:
        raise RuntimeError("文档没有可批注的段落")
    para_idx = max(0, min(len(ps) - 1, int(para_idx)))
    p = ps[para_idx]
    runs = list(p.runs)
    if not runs:
        runs = [p.add_run(" ")]
    c = d.add_comment(runs, text=text, author=AUTHOR, initials=INITIALS)
    d.save(path)
    return str(c.comment_id)


def docx_edit(path: str, cid: str, new_text: str) -> None:
    from docx import Document
    d = Document(path)
    for c in list(d.comments):
        if str(c.comment_id) == str(cid):
            # 保留批注段首的 annotationRef 引用图标 run，只改正文 run
            paras = c.paragraphs
            if not paras:
                c.add_paragraph(new_text)
            else:
                cp = paras[0]
                text_runs = [r for r in cp.runs if r._r.find(qn("w:t")) is not None]
                if text_runs:
                    text_runs[0].text = new_text
                    for extra in text_runs[1:]:
                        extra._r.getparent().remove(extra._r)
                else:
                    cp.add_run(new_text)
            d.save(path)
            return
    raise RuntimeError("找不到这条批注（可能已被删除）")


def docx_delete(path: str, cid: str) -> None:
    from docx import Document
    d = Document(path)
    cid = str(cid)
    found = False
    for c in list(d.comments):
        if str(c.comment_id) == cid:
            c._element.getparent().remove(c._element)
            found = True
            break
    if not found:
        raise RuntimeError("找不到这条批注")
    root = d.element
    for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
        for el in root.findall(".//" + qn(tag)):
            if el.get(qn("w:id")) == cid:
                el.getparent().remove(el)
    for ref in root.findall(".//" + qn("w:commentReference")):
        if ref.get(qn("w:id")) == cid:
            r = ref.getparent()
            r.getparent().remove(r)
    d.save(path)
