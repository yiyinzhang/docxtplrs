"""Non-standard namespace prefix normalization (WPS / LibreOffice exports)."""

import io
import os
import sys
import zipfile

sys.path.insert(0, os.path.dirname(__file__))
from helpers import make_docx, read_docx_part, text_of, tp

from docxtplrs import DocxTemplate


def _rewrite_docx(blob, fn):
    src = zipfile.ZipFile(io.BytesIO(blob))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for n in src.namelist():
            data = src.read(n)
            if n == "word/document.xml":
                data = fn(data.decode()).encode()
            z.writestr(n, data)
    return out.getvalue()


def test_ns0_prefixed_document_renders():
    def ns0(x):
        x = x.replace("xmlns:w=", "xmlns:ns0=")
        return x.replace("w:", "ns0:")

    blob = _rewrite_docx(make_docx(tp("{{ v }}")), ns0)
    tpl = DocxTemplate(io.BytesIO(blob))
    tpl.render({"v": "works"})
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert "works" in text_of(xml)
    assert "ns0:" not in xml
    assert "<w:p" in xml
    # the document model sees the normalized tree too
    assert [p.text for p in tpl.paragraphs] == ["works"]


def test_default_namespace_document_renders():
    def de_pref(x):
        x = x.replace("xmlns:w=", "xmlns=")
        x = x.replace("<w:", "<").replace("</w:", "</")
        x = x.replace(" w:", " ")
        return x

    blob = _rewrite_docx(make_docx(tp("{{ v }}")), de_pref)
    tpl = DocxTemplate(io.BytesIO(blob))
    tpl.render({"v": "ok"})
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert "ok" in text_of(xml)
    assert "<w:p" in xml
    assert 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' in xml
    assert [p.text for p in tpl.paragraphs] == ["ok"]


def test_default_namespace_table_loop():
    def de_pref(x):
        x = x.replace("xmlns:w=", "xmlns=")
        x = x.replace("<w:", "<").replace("</w:", "</")
        x = x.replace(" w:", " ")
        return x

    from helpers import tbl, tr, cell, tp as tpp

    body = tbl([tr(cell(tpp("{%tr for i in items %}"))), tr(cell(tpp("{{ i }}"))), tr(cell(tpp("{%tr endfor %}")))])
    blob = _rewrite_docx(make_docx(body), de_pref)
    tpl = DocxTemplate(io.BytesIO(blob))
    tpl.render({"items": [1, 2]})
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert "1" in text_of(xml) and "2" in text_of(xml)
    assert "<w:tbl>" in xml
