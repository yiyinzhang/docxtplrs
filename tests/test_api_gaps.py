"""Tests for the API-parity additions: XmlElement escape hatch
(settings/document/styles.element), get_file_crc, HEADER_URI/FOOTER_URI,
get_headers_footers, Table.style, Cell.merge, Section header/footer variants."""

import binascii
import io
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(__file__))
from helpers import make_docx, read_docx_part, docx_names, text_of, tp, p, run, cell, tr, tbl, make_png

from docxtplrs import DocxTemplate

WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def saved_part(tpl, name):
    out = io.BytesIO()
    tpl.save(out)
    return read_docx_part(out.getvalue(), name)


# ---------------- XmlElement: settings.element ----------------

def test_settings_element_read_write():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    el = tpl.settings.element
    assert el.tag == "w:settings"
    el.append(f'<w:zoom {WNS} w:percent="120"/>')
    zoom = el.find("w:zoom")
    assert zoom is not None
    assert zoom.get("w:percent") == "120"
    zoom.set("w:percent", "150")
    assert el.find("w:zoom").get("w:percent") == "150"
    tpl.render({})
    xml = saved_part(tpl, "word/settings.xml")
    assert 'w:zoom' in xml and 'w:percent="150"' in xml


def test_settings_element_creates_part():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    _ = tpl.settings.element  # part created on demand
    out = io.BytesIO()
    tpl.save(out)
    assert "word/settings.xml" in docx_names(out.getvalue())


def test_settings_element_remove_and_attrib():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    el = tpl.settings.element
    el.append(f'<w:zoom {WNS} w:percent="100"/>')
    zoom = el.find("w:zoom")
    assert zoom.attrib["w:percent"] == "100"
    el.remove(zoom)
    assert el.find("w:zoom") is None
    el.set("w:custom", "1")
    assert el.get("w:custom") == "1"
    el.remove_attr("w:custom")
    assert el.get("w:custom") is None


def test_settings_element_odd_even_still_works():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    tpl.settings.odd_and_even_pages_header_footer = True
    el = tpl.settings.element
    assert el.find("w:evenAndOddHeaders") is not None
    tpl.settings.odd_and_even_pages_header_footer = False
    assert tpl.settings.element.find("w:evenAndOddHeaders") is None


# ---------------- XmlElement: document.element & styles.element ----------------

def test_document_element():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("hello"))))
    el = tpl.element  # delegated to Document.element
    assert el.tag == "w:document"
    body = el.find("w:body")
    assert body is not None
    tags = [c.tag for c in body.children]
    assert "w:p" in tags and "w:sectPr" in tags
    p = body.find("w:p")
    assert p.text == "hello"
    assert len(body) >= 2


def test_document_element_mutation():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("hello"))))
    body = tpl.get_docx().element.find("w:body")
    sectpr = body.find("w:sectPr")
    body.insert(0, f'<w:p {WNS}><w:r><w:t>injected</w:t></w:r></w:p>')
    assert body.find("w:p").text == "injected"
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert "injected" in text_of(xml)


def test_document_element_append_xmlelement():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("a") + tp("b"))))
    body = tpl.element.find("w:body")
    first_p = body.find("w:p")
    body.append(first_p)  # deep-copies the element
    ps = body.findall("w:p")
    assert len(ps) == 3
    assert ps[-1].text == "a"


def test_styles_element():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    el = tpl.styles.element
    assert el.tag == "w:styles"
    ids = [s.get("w:styleId") for s in el.findall("w:style")]
    assert "Normal" in ids
    el.append(
        f'<w:style {WNS} w:type="paragraph" w:styleId="ZZ"><w:name w:val="zz"/></w:style>'
    )
    assert "ZZ" in [s.style_id for s in tpl.styles]
    tpl.render({})
    assert 'w:styleId="ZZ"' in saved_part(tpl, "word/styles.xml")


def test_xmlelement_str_and_errors():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    el = tpl.settings.element
    el.append(f'<w:zoom {WNS} w:percent="90"/>')
    assert 'w:percent="90"' in str(el)
    with pytest.raises(ValueError):
        el.append("<not-closed>")
    with pytest.raises(ValueError):
        # not a direct child (different part)
        el.remove(tpl.element.find("w:body"))


# ---------------- get_file_crc / URIs / get_headers_footers ----------------

def test_header_footer_uri_constants():
    assert DocxTemplate.HEADER_URI.endswith("relationships/header")
    assert DocxTemplate.FOOTER_URI.endswith("relationships/footer")


def test_get_file_crc():
    data = b"\x89PNG\r\n\x1a\n" + bytes(range(256))
    expected = binascii.crc32(data) & 0xFFFFFFFF
    assert DocxTemplate.get_file_crc(data) == expected
    assert DocxTemplate.get_file_crc(io.BytesIO(data)) == expected


def test_get_file_crc_path(tmp_path):
    p = tmp_path / "blob.bin"
    p.write_bytes(b"hello world")
    assert DocxTemplate.get_file_crc(str(p)) == binascii.crc32(b"hello world") & 0xFFFFFFFF


def test_get_headers_footers():
    tpl = DocxTemplate(
        io.BytesIO(
            make_docx(
                tp("x"),
                headers={"header1.xml": tp("hdr text")},
                footers={"footer1.xml": tp("ftr text")},
            )
        )
    )
    hdrs = tpl.get_headers_footers(DocxTemplate.HEADER_URI)
    ftrs = tpl.get_headers_footers(DocxTemplate.FOOTER_URI)
    assert len(hdrs) == 1 and len(ftrs) == 1
    rid, el = hdrs[0]
    assert isinstance(rid, str) and rid
    assert el.tag == "w:hdr"
    assert el.find("w:p").text == "hdr text"
    assert ftrs[0][1].find("w:p").text == "ftr text"
    # the element proxy is live
    el.find("w:p").append(f'<w:r {WNS}><w:t>+added</w:t></w:r>')
    tpl.render({})
    assert "added" in text_of(saved_part(tpl, "word/header1.xml"))


def test_get_headers_footers_empty():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    assert tpl.get_headers_footers(DocxTemplate.HEADER_URI) == []


# ---------------- Table.style ----------------

def test_table_style():
    styles = '<w:style w:type="table" w:styleId="MyTbl"><w:name w:val="my table"/></w:style>'
    tpl = DocxTemplate(io.BytesIO(make_docx(tbl([tr(cell(tp("a")))], widths=(2000,)), styles=styles)))
    t = tpl.tables[0]
    assert t.style is None
    t.style = "my table"  # by name
    assert t.style == "MyTbl"
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert '<w:tblStyle w:val="MyTbl"/>' in xml


# ---------------- Cell.merge ----------------

def test_cell_merge_horizontal():
    tpl = DocxTemplate(io.BytesIO(make_docx(
        tbl([tr(cell(tp("L")), cell(tp("M")), cell(tp("R")))], widths=(1000, 1000, 1000))
    )))
    t = tpl.tables[0]
    m = t.cell(0, 0).merge(t.cell(0, 2))
    assert m.text == "LMR"
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert 'w:gridSpan w:val="3"' in xml
    assert xml.count("<w:tc>") == 1


def test_cell_merge_vertical():
    tpl = DocxTemplate(io.BytesIO(make_docx(
        tbl([tr(cell(tp("top"))), tr(cell(tp("mid"))), tr(cell(tp("bot")))], widths=(1000,))
    )))
    t = tpl.tables[0]
    m = t.cell(0, 0).merge(t.cell(1, 0))
    assert m.text == "topmid"
    assert t.cell(2, 0).text == "bot"  # untouched
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert '<w:vMerge w:val="restart"/>' in xml
    assert "<w:vMerge/>" in xml
    assert xml.count("<w:tr>") == 3  # rows are kept for vertical merges


def test_cell_merge_rectangular():
    tpl = DocxTemplate(io.BytesIO(make_docx(
        tbl([
            tr(cell(tp("A")), cell(tp("B"))),
            tr(cell(tp("C")), cell(tp("D"))),
        ], widths=(1000, 1000))
    )))
    t = tpl.tables[0]
    m = t.cell(0, 0).merge(t.cell(1, 1))
    assert m.text == "ABCD"
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert 'w:gridSpan w:val="2"' in xml
    assert '<w:vMerge w:val="restart"/>' in xml
    assert "<w:vMerge/>" in xml


def test_cell_merge_different_tables_rejected():
    tpl = DocxTemplate(io.BytesIO(make_docx(
        tbl([tr(cell(tp("a")))], widths=(1000,)) + tbl([tr(cell(tp("b")))], widths=(1000,))
    )))
    with pytest.raises(ValueError):
        tpl.tables[0].cell(0, 0).merge(tpl.tables[1].cell(0, 0))


# ---------------- Section header/footer variants ----------------

def test_section_first_page_header_footer():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    sec = tpl.sections[0]
    assert sec.first_page_header.is_linked_to_previous
    sec.different_first_page_header_footer = True
    sec.first_page_header.add_paragraph("first hdr")
    sec.first_page_footer.add_paragraph("first ftr")
    assert [p.text for p in sec.first_page_header.paragraphs] == ["first hdr"]
    assert [p.text for p in sec.first_page_footer.paragraphs] == ["first ftr"]
    # default header unaffected
    assert sec.header.is_linked_to_previous
    tpl.render({})
    out = io.BytesIO()
    tpl.save(out)
    names = docx_names(out.getvalue())
    assert any("header" in n for n in names) and any("footer" in n for n in names)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert '<w:headerReference w:type="first"' in xml
    assert '<w:footerReference w:type="first"' in xml


def test_section_even_page_header_footer():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    sec = tpl.sections[0]
    tpl.settings.odd_and_even_pages_header_footer = True
    sec.even_page_header.add_paragraph("even hdr")
    sec.even_page_footer.add_paragraph("even ftr")
    assert [p.text for p in sec.even_page_header.paragraphs] == ["even hdr"]
    assert [p.text for p in sec.even_page_footer.paragraphs] == ["even ftr"]
    tpl.render({})
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert '<w:headerReference w:type="even"' in xml
    assert '<w:footerReference w:type="even"' in xml


def test_section_variants_unlink():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    sec = tpl.sections[0]
    sec.first_page_header.add_paragraph("first hdr")
    assert not sec.first_page_header.is_linked_to_previous
    sec.first_page_header.is_linked_to_previous = True
    assert sec.first_page_header.is_linked_to_previous
    xml = tpl.get_xml()
    assert '<w:headerReference w:type="first"' not in xml


# ---------------- RichText.xml setter ----------------

def test_richtext_xml_setter():
    from docxtplrs import RichText

    rt = RichText("hello", bold=True)
    assert "hello" in rt.xml and "hello" in str(rt)
    # the setter replaces the generated xml wholesale
    donor = RichText("world", italic=True)
    rt.xml = donor.xml
    assert rt.xml == donor.xml
    assert str(rt) == donor.xml
    # and it is what gets rendered through {{r rt }}
    tpl = DocxTemplate(io.BytesIO(make_docx(p(run("{{r rt }}")))))
    tpl.render({"rt": rt})
    assert "world" in text_of(saved_part(tpl, "word/document.xml"))
    assert "hello" not in text_of(saved_part(tpl, "word/document.xml"))


# ---------------- InlineImage getters ----------------

def test_inline_image_getters():
    from docxtplrs import InlineImage, Mm, Length

    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    source = io.BytesIO(make_png(8, 6))
    im = InlineImage(
        tpl,
        source,
        width=Mm(15),
        height=Length(12345),
        anchor="https://example.com",
        title="the title",
        descr="the descr",
    )
    assert im.tpl is tpl
    assert im.image_descriptor is source
    assert isinstance(im.width, Length)
    assert im.width.emu == Mm(15).emu
    assert im.height.emu == 12345
    assert im.anchor == "https://example.com"
    assert im.title == "the title"
    assert im.descr == "the descr"
    # the image still renders through the template
    tpl2 = DocxTemplate(io.BytesIO(make_docx(tp("{{ im }}"))))
    im2 = InlineImage(tpl2, io.BytesIO(make_png(8, 6)))
    assert im2.width is None and im2.height is None
    assert im2.anchor is None and im2.title is None and im2.descr is None
    tpl2.render({"im": im2})
    out = io.BytesIO()
    tpl2.save(out)
    assert "word/media/image1.png" in docx_names(out.getvalue())


# ---------------- post_processing with a file-like object ----------------

class _RwFile:
    """Minimal read/write file-like double over a bytes buffer."""

    def __init__(self, data):
        self.data = data

    def read(self):
        return self.data

    def write(self, b):
        self.data = bytes(b)


def test_post_processing_filelike():
    blob = make_docx(tp("x"), extra_files={"word/embeddings/obj.bin": b"OLD"})
    tpl = DocxTemplate(io.BytesIO(blob))
    out = io.BytesIO()
    tpl.save(out)
    fobj = _RwFile(out.getvalue())
    tpl.zipname_to_replace = {"word/embeddings/obj.bin": b"NEW"}
    tpl.post_processing(fobj)
    import zipfile

    with zipfile.ZipFile(io.BytesIO(fobj.data)) as z:
        assert z.read("word/embeddings/obj.bin") == b"NEW"


def test_post_processing_bytesio():
    blob = make_docx(tp("x"), extra_files={"word/embeddings/obj.bin": b"OLD"})
    tpl = DocxTemplate(io.BytesIO(blob))
    out = io.BytesIO()
    tpl.save(out)
    buf = io.BytesIO(out.getvalue())
    buf.seek(0)
    tpl.zipname_to_replace = {"word/embeddings/obj.bin": b"NEW"}
    tpl.post_processing(buf)
    # the rewritten document is appended after the consumed source bytes
    rewritten = buf.getvalue()[len(out.getvalue()):]
    import zipfile

    with zipfile.ZipFile(io.BytesIO(rewritten)) as z:
        assert z.read("word/embeddings/obj.bin") == b"NEW"


# ---------------- current_rendering_part / docx_ids_index ----------------

def test_current_rendering_part_read_write():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    assert tpl.current_rendering_part is None
    tpl.current_rendering_part = "word/header1.xml"
    assert tpl.current_rendering_part == "word/header1.xml"
    tpl.current_rendering_part = None
    assert tpl.current_rendering_part is None


def test_docx_ids_index_after_render():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{ x }}"))))
    tpl.render({"x": "v"})
    assert isinstance(tpl.docx_ids_index, int)
    assert tpl.docx_ids_index >= 1000


# ---------------- Comments.get ----------------

def test_comments_get():
    from helpers import p, run

    tpl = DocxTemplate(io.BytesIO(make_docx(p(run("hello")))))
    c = tpl.comments.add_comment(text="note", author="A", initials="AI")
    got = tpl.comments.get(c.comment_id)
    assert got is not None
    assert got.text == "note" and got.author == "A" and got.initials == "AI"
    assert tpl.comments.get(999) is None
    marker = object()
    assert tpl.comments.get(999, marker) is marker


# ---------------- Hyperlink.url / Hyperlink.runs ----------------

def _hyperlink_tpl():
    body = (
        '<w:p><w:hyperlink r:id="rId50" w:anchor="sec1">'
        '<w:r><w:t>link</w:t></w:r><w:r><w:t>2</w:t></w:r></w:hyperlink>'
        '<w:r><w:t>plain</w:t></w:r></w:p>'
    )
    return DocxTemplate(io.BytesIO(make_docx(
        body,
        extra_doc_rels=[(
            "rId50",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            "https://example.com",
            "External",
        )],
    )))


def test_hyperlink_url_and_runs():
    tpl = _hyperlink_tpl()
    para = tpl.paragraphs[0]
    assert len(para.hyperlinks) == 1
    h = para.hyperlinks[0]
    assert h.address == "https://example.com"
    assert h.fragment == "sec1"
    assert h.url == "https://example.com#sec1"
    # paragraph.runs only sees direct runs, hyperlink.runs the nested ones
    assert [r.text for r in para.runs] == ["plain"]
    rs = h.runs
    assert [r.text for r in rs] == ["link", "2"]
    # the runs are live proxies
    rs[0].text = "LINK"
    assert h.text == "LINK2"
    rs[0].bold = True
    assert rs[0].bold is True
    rs[0].font.color.rgb = "FF0000"
    assert str(rs[0].font.color.rgb) == "FF0000"
    assert [x for x in rs[0].iter_inner_content()]  # non-empty
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert "LINK" in text_of(xml)


def test_hyperlink_url_without_fragment():
    body = (
        '<w:p><w:hyperlink w:anchor="only"><w:r><w:t>i</w:t></w:r></w:hyperlink></w:p>'
    )
    tpl = DocxTemplate(io.BytesIO(make_docx(body)))
    h = tpl.paragraphs[0].hyperlinks[0]
    assert h.address == ""
    assert h.url == "#only"


# ---------------- RGBColor / ColorFormat ----------------

def test_rgbcolor_basics():
    from docxtplrs import RGBColor

    c = RGBColor(0x12, 0x34, 0x56)
    assert str(c) == "123456"
    assert repr(c) == "RGBColor(0x12, 0x34, 0x56)"
    assert c == RGBColor.from_string("123456")
    assert c == (0x12, 0x34, 0x56)
    assert c != (0, 0, 0)
    assert c[0] == 0x12 and c[1] == 0x34 and c[2] == 0x56 and c[-1] == 0x56
    assert list(c) == [0x12, 0x34, 0x56]
    assert len(c) == 3
    assert isinstance(hash(c), int)
    with pytest.raises(Exception):
        RGBColor.from_string("nope")


def test_color_format_rgb_type_theme():
    from helpers import p, run
    from docxtplrs import RGBColor

    tpl = DocxTemplate(io.BytesIO(make_docx(p(run("x")))))
    r = tpl.paragraphs[0].runs[0]
    col = r.font.color
    assert col.type is None and col.rgb is None and col.theme_color is None

    col.rgb = "FF0000"
    assert col.type == 1 and str(col.rgb) == "FF0000" and col.theme_color is None

    col.theme_color = 5  # MSO_THEME_COLOR.ACCENT_1
    assert col.type == 2 and col.theme_color == 5
    # python-docx retains w:val when a theme color is assigned
    assert str(col.rgb) == "FF0000"
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    assert 'w:themeColor="accent1"' in xml and 'w:val="FF0000"' in xml

    # assigning rgb replaces the whole color element (theme dropped)
    col.rgb = RGBColor(0x00, 0xFF, 0x00)
    assert col.type == 1 and col.theme_color is None and str(col.rgb) == "00FF00"

    col.theme_color = 6
    col.theme_color = None
    assert col.type is None and col.rgb is None and col.theme_color is None

    with pytest.raises(ValueError):
        col.theme_color = 99


# ---------------- InlineShape setters / type ----------------

def test_inline_shape_setters(tmp_path):
    from docxtplrs import Mm

    png = tmp_path / "p.png"
    png.write_bytes(make_png(10, 10))
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{p sub }}"))))
    sd = tpl.new_subdoc()
    sd.add_picture(str(png), width=Mm(10))
    tpl.render({"sub": sd})
    sh = tpl.inline_shapes[0]
    assert sh.type == 3
    sh.width = Mm(20)
    assert sh.width.emu == Mm(20).emu
    sh.height = Mm(5)
    assert sh.height.emu == Mm(5).emu
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    assert f'cx="{Mm(20).emu}"' in xml and f'cy="{Mm(5).emu}"' in xml
    # both wp:extent and the picture transform extent are updated
    assert xml.count(f'cx="{Mm(20).emu}"') >= 2


# ---------------- Styles.default / get_by_id / get_style_id ----------------

_STYLES = (
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style>'
    '<w:style w:type="character" w:default="1" w:styleId="DefaultChar">'
    '<w:name w:val="Default Paragraph Font"/></w:style>'
)


def _styles_tpl():
    return DocxTemplate(io.BytesIO(make_docx(tp("x"), styles=_STYLES)))


def test_styles_default():
    st = _styles_tpl().styles
    assert st.default(1).style_id == "Normal"
    assert st.default(2).style_id == "DefaultChar"
    assert st.default(3) is None


def test_styles_get_by_id():
    st = _styles_tpl().styles
    assert st.get_by_id("H1", 1).style_id == "H1"
    # type mismatch / unknown id / None all fall back to the default style
    assert st.get_by_id("H1", 2).style_id == "DefaultChar"
    assert st.get_by_id("Nope", 1).style_id == "Normal"
    assert st.get_by_id(None, 1).style_id == "Normal"


def test_styles_get_style_id():
    st = _styles_tpl().styles
    assert st.get_style_id("heading 1", 1) == "H1"
    assert st.get_style_id("Normal", 1) is None  # default style of the type
    assert st.get_style_id(None, 1) is None
    h1 = st["heading 1"]
    assert st.get_style_id(h1, 1) == "H1"
    normal = st["Normal"]
    assert st.get_style_id(normal, 1) is None
    with pytest.raises(ValueError):
        st.get_style_id("heading 1", 2)
    with pytest.raises(ValueError):
        st.get_style_id("No Such Style", 1)


# ---------------- Header/footer full block container ----------------

def test_hdrftr_full_container():
    from docxtplrs import Mm

    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    h = tpl.sections[0].header
    assert h.paragraphs == [] and h.tables == []

    p = h.add_paragraph("title")
    assert p.text == "title"
    p.alignment = 1  # WD_ALIGN_PARAGRAPH.CENTER
    assert p.alignment == 1
    r = p.add_run(" more")
    r.bold = True
    r.font.color.rgb = "FF0000"
    assert r.bold is True
    assert str(r.font.color.rgb) == "FF0000"
    assert p.text == "title more"

    p2 = h.add_paragraph("second", style="Normal")
    assert p2.style == "Normal"
    p2.text = "second!"
    assert [q.text for q in h.paragraphs] == ["title more", "second!"]
    assert len(p.runs) == 2

    t = h.add_table(2, 2, Mm(50))
    t.cell(0, 0).text = "A"
    t.cell(1, 1).text = "B"
    assert [c.text for c in t.rows[0].cells] == ["A", ""]
    assert t.cell(1, 1).text == "B"
    row = t.add_row()
    assert len(t.rows) == 3 and len(row.cells) == 2
    assert t.cell(0, 0).paragraphs[0].text == "A"
    t.cell(0, 0).add_paragraph("extra")
    assert t.cell(0, 0).text == "Aextra"
    assert len(h.tables) == 1

    kinds = [type(b).__name__ for b in h.iter_inner_content()]
    assert kinds == ["PartParagraph", "PartParagraph", "PartTable"]

    tpl.render({})
    out = io.BytesIO()
    tpl.save(out)
    hdr = next(n for n in docx_names(out.getvalue()) if "header" in n)
    xml = read_docx_part(out.getvalue(), hdr)
    assert "title more" in text_of(xml) and "Aextra" in text_of(xml)
    assert "<w:tbl>" in xml and 'w:val="center"' in xml


def test_hdrftr_paragraph_clear_and_runs():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    f = tpl.sections[0].footer
    p = f.add_paragraph("abc")
    p.clear()
    assert p.text == ""
    p.add_run("xyz")
    assert p.text == "xyz"
    p.runs[0].text = "XYZ"
    assert p.text == "XYZ"


# ---------------- Comment content editing ----------------

def test_comment_content_editing():
    from helpers import p, run
    from docxtplrs import Mm

    tpl = DocxTemplate(io.BytesIO(make_docx(p(run("hello")))))
    c = tpl.comments.add_comment(text="note", author="A", initials="AI")
    assert [pp.text for pp in c.paragraphs] == ["note"]

    np = c.add_paragraph("more")
    r = np.add_run("!")
    r.italic = True
    assert r.italic is True

    t = c.add_table(1, 2, Mm(40))
    t.cell(0, 1).text = "cell"
    assert len(c.tables) == 1
    assert c.text == "notemore!cell"

    kinds = [type(b).__name__ for b in c.iter_inner_content()]
    assert kinds == ["PartParagraph", "PartParagraph", "PartTable"]

    tpl.render({})
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/comments.xml")
    assert "more" in text_of(xml) and "cell" in text_of(xml)
    assert "<w:i/>" in xml


# ---------------- Styles.latent_styles ----------------

def test_latent_styles():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    ls = tpl.styles.latent_styles
    assert len(ls) == 0
    assert ls.default_to_hidden is False

    ls.default_to_hidden = True
    ls.default_to_quick_style = True
    ls.default_priority = 99
    ls.load_count = 276

    item = ls.add_latent_style("Heading 1")
    assert item.name == "Heading 1"
    assert item.hidden is None and item.priority is None
    item.hidden = True
    item.quick_style = False
    item.priority = 10
    assert item.hidden is True and item.quick_style is False and item.priority == 10

    assert ls["Heading 1"].hidden is True
    assert len(ls) == 1
    assert [s.name for s in ls] == ["Heading 1"]
    assert ls.default_to_hidden is True
    assert ls.default_priority == 99 and ls.load_count == 276

    item.locked = True
    item.locked = None
    assert item.locked is None

    tpl.render({})
    xml = saved_part(tpl, "word/styles.xml")
    assert 'w:defSemiHidden="1"' in xml
    assert 'w:lsdException' in xml and 'w:name="heading 1"' in xml
    assert 'w:uiPriority="10"' in xml

    item.delete()
    assert len(ls) == 0
    with pytest.raises(KeyError):
        ls["Heading 1"]


# ---------------- OxmlElement / parse_xml / qn ----------------

def test_oxml_element_detached():
    from docxtplrs import OxmlElement

    el = OxmlElement("w:zoom")
    el.set("w:percent", "120")
    assert el.tag == "w:zoom" and el.get("w:percent") == "120"
    assert el.xml == '<w:zoom w:percent="120"/>'

    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    tpl.settings.element.append(el)  # deep-copies the detached element
    assert tpl.settings.element.find("w:zoom").get("w:percent") == "120"
    # mutating the detached original afterwards does not affect the part
    el.set("w:percent", "150")
    assert tpl.settings.element.find("w:zoom").get("w:percent") == "120"
    tpl.render({})
    assert 'w:percent="120"' in saved_part(tpl, "word/settings.xml")


def test_parse_xml_detached_tree():
    from docxtplrs import parse_xml

    frag = parse_xml(f'<w:foo {WNS}><w:bar w:val="1"/></w:foo>')
    assert frag.tag == "w:foo"
    bar = frag.find("w:bar")
    assert bar.get("w:val") == "1"
    frag.remove(bar)
    assert frag.find("w:bar") is None
    frag.append(f'<w:baz {WNS} w:val="2"/>')
    assert frag.find("w:baz").get("w:val") == "2"
    other = parse_xml(f'<w:other {WNS}/>')
    with pytest.raises(ValueError):
        other.remove(bar)  # different tree

    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    tpl.settings.element.append(frag)
    tpl.render({})
    assert "w:baz" in saved_part(tpl, "word/settings.xml")


def test_qn():
    from docxtplrs import qn

    assert qn("w:zoom") == "w:zoom"
    assert qn("r:id") == "r:id"
    with pytest.raises(ValueError):
        qn("zoom")
    with pytest.raises(ValueError):
        qn("xx:zoom")


# ---------------- enums module ----------------

def test_enums_module():
    from helpers import p, run
    from docxtplrs import enums

    assert enums.WD_ALIGN_PARAGRAPH.CENTER == 1
    assert enums.MSO_THEME_COLOR.ACCENT_1 == 5
    assert enums.MSO_COLOR_TYPE.AUTO == 101
    assert enums.WD_INLINE_SHAPE.PICTURE == 3
    assert enums.WD_BREAK_TYPE is enums.WD_BREAK
    assert enums.WD_STYLE_TYPE.PARAGRAPH == 1

    tpl = DocxTemplate(io.BytesIO(make_docx(p(run("x")))))
    para = tpl.paragraphs[0]
    para.alignment = enums.WD_ALIGN_PARAGRAPH.CENTER
    assert para.alignment == 1


# ---------------- Composer input forms ----------------

def test_composer_accepts_path_and_filelike(tmp_path):
    from docxtplrs import Composer

    master = tmp_path / "m.docx"
    master.write_bytes(make_docx(tp("master")))
    other = make_docx(tp("appended"))
    c = Composer(str(master))
    c.append(io.BytesIO(other))
    c.append(other)  # bytes still work
    out = tmp_path / "out.docx"
    c.save(str(out))
    xml = read_docx_part(out.read_bytes(), "word/document.xml")
    assert "master" in text_of(xml)
    assert text_of(xml).count("appended") == 2


# ---------------- XmlElement navigation / nsmap / xpath ----------------

def test_xmlelement_getparent_and_siblings():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("hello"))))
    body = tpl.element.find("w:body")
    p = body.find("w:p")
    assert p.getparent().tag == "w:body"
    assert body.getparent().tag == "w:document"
    assert tpl.element.getparent() is None
    p.addprevious(f'<w:p {WNS}><w:r><w:t>before</w:t></w:r></w:p>')
    p.addnext(f'<w:p {WNS}><w:r><w:t>after</w:t></w:r></w:p>')
    assert [q.text for q in body.findall("w:p")] == ["before", "hello", "after"]
    tpl.render({})
    xml = saved_part(tpl, "word/document.xml")
    text = text_of(xml)
    assert text.index("before") < text.index("hello") < text.index("after")
    with pytest.raises(ValueError):
        tpl.element.addnext(f'<w:p {WNS}/>')


def test_xmlelement_nsmap():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    ns = tpl.element.nsmap
    assert ns["w"].endswith("wordprocessingml/2006/main")
    assert "r" in ns


def test_xmlelement_xpath_descendant_and_predicates():
    body_xml = (
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr>'
        '<w:tr><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    )
    tpl = DocxTemplate(io.BytesIO(make_docx(body_xml + tp("tail"))))
    doc = tpl.element
    assert len(doc.xpath(".//w:tr")) == 2
    first = doc.xpath(".//w:tr[1]")
    assert len(first) == 1 and first[0].text == "a"
    assert doc.xpath(".//w:tr[2]")[0].text == "b"
    assert doc.xpath(".//w:tr[3]") == []
    assert [t.text for t in doc.xpath(".//w:t")] == ["a", "b", "tail"]
    direct = doc.xpath("./w:body/w:p")
    assert len(direct) == 1 and direct[0].text == "tail"
    assert len(doc.xpath("//w:tc")) == 2
    starred = doc.xpath(".//w:tc/*")
    assert len(starred) == 2 and all(e.tag == "w:p" for e in starred)
    assert doc.xpath(".//w:nope") == []
    # getparent composes with xpath results
    assert first[0].getparent().tag == "w:tbl"


def test_xmlelement_xpath_attr_predicates():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("x"))))
    el = tpl.settings.element
    el.append(f'<w:zoom {WNS} w:percent="120"/>')
    found = el.xpath(".//w:zoom[@w:percent='120']")
    assert len(found) == 1
    assert found[0].get("w:percent") == "120"
    assert len(el.xpath(".//w:zoom[@w:percent]")) == 1
    assert el.xpath(".//w:zoom[@w:percent='99']") == []


def test_xmlelement_xpath_detached():
    from docxtplrs import parse_xml

    frag = parse_xml(f'<w:foo {WNS}><w:bar/><w:baz><w:bar w:v="1"/></w:baz></w:foo>')
    assert len(frag.xpath(".//w:bar")) == 2
    assert frag.xpath(".//w:bar")[0].getparent().tag == "w:foo"
    assert frag.xpath("./w:baz/w:bar[@w:v='1']")[0].get("w:v") == "1"
