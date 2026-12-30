"""Tests for the custom document properties mapping (docProps/custom.xml),
the docxcompose CustomProperties equivalent:

DocxTemplate.custom_properties and Document.custom_properties expose a
mapping (getitem/setitem/delitem/contains/len/iter/get/keys/values/items)
with typed round-trips (str/bool/int/float/datetime); docProps/custom.xml
is created on first write when missing.
"""

import datetime
import io
import os
import sys
import zipfile

import pytest

sys.path.insert(0, os.path.dirname(__file__))
from helpers import make_docx, tp, read_docx_part, docx_names

from docxtplrs import DocxTemplate


def tpl_of(body=tp("x"), **kw):
    return DocxTemplate(io.BytesIO(make_docx(body, **kw)))


def saved_bytes(tpl):
    out = io.BytesIO()
    tpl.save(out)
    return out.getvalue()


# ---------------- basic mapping protocol ----------------

def test_empty_by_default():
    tpl = tpl_of()
    cp = tpl.custom_properties
    assert len(cp) == 0
    assert list(cp) == []
    assert "missing" not in cp
    assert cp.get("missing") is None
    assert cp.get("missing", 42) == 42
    with pytest.raises(KeyError):
        cp["missing"]
    with pytest.raises(KeyError):
        del cp["missing"]


def test_write_creates_part():
    tpl = tpl_of()
    assert "docProps/custom.xml" not in docx_names(saved_bytes(tpl_of()))
    tpl.custom_properties["author_dept"] = "R&D"
    blob = saved_bytes(tpl)
    names = docx_names(blob)
    assert "docProps/custom.xml" in names
    # content type override + package relationship are created too
    ct = read_docx_part(blob, "[Content_Types].xml")
    assert "custom-properties+xml" in ct
    rels = read_docx_part(blob, "_rels/.rels")
    assert "relationships/custom-properties" in rels
    assert "docProps/custom.xml" in rels
    xml = read_docx_part(blob, "docProps/custom.xml")
    assert '<property' in xml and 'name="author_dept"' in xml
    assert "<vt:lpwstr>R&amp;D</vt:lpwstr>" in xml  # value xml-escaped


def test_set_overwrite_delete():
    tpl = tpl_of()
    cp = tpl.custom_properties
    cp["k"] = "v1"
    assert cp["k"] == "v1"
    cp["k"] = "v2"  # overwrite in place: no duplicate property
    assert cp["k"] == "v2"
    assert len(cp) == 1
    assert list(cp.keys()) == ["k"]
    del cp["k"]
    assert "k" not in cp
    assert len(cp) == 0


def test_iteration_and_views():
    tpl = tpl_of()
    cp = tpl.custom_properties
    cp["a"] = "1"
    cp["b"] = "2"
    assert list(iter(cp)) == ["a", "b"]
    assert list(cp.keys()) == ["a", "b"]
    assert list(cp.values()) == ["1", "2"]
    assert list(cp.items()) == [("a", "1"), ("b", "2")]
    assert dict(cp.items()) == {"a": "1", "b": "2"}


# ---------------- typed round-trips ----------------

def test_typed_roundtrip_same_instance():
    tpl = tpl_of()
    cp = tpl.custom_properties
    cp["s"] = "hello"
    cp["b_t"] = True
    cp["b_f"] = False
    cp["i"] = 42
    cp["i_neg"] = -7
    cp["f"] = 3.5
    cp["dt"] = datetime.datetime(2024, 1, 2, 3, 4, 5)
    assert cp["s"] == "hello" and isinstance(cp["s"], str)
    assert cp["b_t"] is True and cp["b_f"] is False
    assert cp["i"] == 42 and isinstance(cp["i"], int)
    assert cp["i_neg"] == -7
    assert cp["f"] == 3.5 and isinstance(cp["f"], float)
    assert cp["dt"] == datetime.datetime(2024, 1, 2, 3, 4, 5)
    assert isinstance(cp["dt"], datetime.datetime)
    # bool stays bool, not int
    assert type(cp["b_t"]) is bool and type(cp["i"]) is int


def test_typed_roundtrip_through_save():
    tpl = tpl_of()
    cp = tpl.custom_properties
    cp["s"] = "hello"
    cp["b"] = True
    cp["i"] = 42
    cp["f"] = 2.25
    cp["dt"] = datetime.datetime(2030, 12, 31, 23, 59, 58)
    tpl.render({})  # properties survive a render
    blob = saved_bytes(tpl)
    xml = read_docx_part(blob, "docProps/custom.xml")
    assert "<vt:lpwstr>hello</vt:lpwstr>" in xml
    assert "<vt:bool>true</vt:bool>" in xml
    assert "<vt:i4>42</vt:i4>" in xml
    assert "<vt:r8>2.25</vt:r8>" in xml
    assert "<vt:filetime>2030-12-31T23:59:58Z</vt:filetime>" in xml
    # reload from bytes: values read back with their types
    tpl2 = DocxTemplate(io.BytesIO(blob))
    cp2 = tpl2.custom_properties
    assert cp2["s"] == "hello"
    assert cp2["b"] is True
    assert cp2["i"] == 42
    assert cp2["f"] == 2.25
    assert cp2["dt"] == datetime.datetime(2030, 12, 31, 23, 59, 58)
    assert len(cp2) == 5


def test_pids_increment():
    tpl = tpl_of()
    cp = tpl.custom_properties
    cp["one"] = "1"
    cp["two"] = "2"
    xml = read_docx_part(saved_bytes(tpl), "docProps/custom.xml")
    assert 'pid="2"' in xml and 'pid="3"' in xml


def test_int_out_of_range_raises():
    tpl = tpl_of()
    with pytest.raises(ValueError):
        tpl.custom_properties["big"] = 2**40


def test_unsupported_type_raises():
    tpl = tpl_of()
    with pytest.raises(ValueError):
        tpl.custom_properties["bad"] = [1, 2]


# ---------------- reading pre-existing custom.xml ----------------

CUSTOM_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Title2"><vt:lpwstr>doc</vt:lpwstr></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Count"><vt:i4>7</vt:i4></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="Ratio"><vt:r8>0.5</vt:r8></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="5" name="Flag"><vt:bool>false</vt:bool></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="6" name="When"><vt:filetime>2020-05-06T07:08:09Z</vt:filetime></property>
</Properties>"""


def make_docx_with_custom():
    blob = make_docx(tp("x"))
    src = io.BytesIO(blob)
    out = io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    b'<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>',
                )
            elif item.filename == "_rels/.rels":
                data = data.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>',
                )
            zout.writestr(item, data)
        zout.writestr("docProps/custom.xml", CUSTOM_XML)
    return out.getvalue()


def test_read_existing_typed_values():
    tpl = DocxTemplate(io.BytesIO(make_docx_with_custom()))
    cp = tpl.custom_properties
    assert cp["Title2"] == "doc"
    assert cp["Count"] == 7
    assert cp["Ratio"] == 0.5
    assert cp["Flag"] is False
    assert cp["When"] == datetime.datetime(2020, 5, 6, 7, 8, 9)
    assert len(cp) == 5
    # writing to an existing part does not duplicate it
    cp["Extra"] = "x"
    blob = saved_bytes(tpl)
    names = [n for n in docx_names(blob) if n == "docProps/custom.xml"]
    assert len(names) == 1
    xml = read_docx_part(blob, "docProps/custom.xml")
    assert 'name="Extra"' in xml
    # the new property got the next pid
    assert 'pid="7"' in xml


# ---------------- Document facade ----------------

def test_document_facade_custom_properties():
    tpl = tpl_of()
    doc = tpl.get_docx()
    doc.custom_properties["via_doc"] = "yes"
    assert tpl.custom_properties["via_doc"] == "yes"
    # and through the docx property / __getattr__ delegation
    assert tpl.docx.custom_properties["via_doc"] == "yes"


# ---------------- DOCPROPERTY cached-value refresh ----------------


def _field_doc():
    simple = (
        '<w:p><w:fldSimple w:instr=" DOCPROPERTY dept \\* MERGEFORMAT">'
        '<w:r><w:t>OLD</w:t></w:r></w:fldSimple></w:p>'
    )
    complex_ = (
        '<w:p>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> DOCPROPERTY dept \\* MERGEFORMAT </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>OLD1</w:t></w:r><w:r><w:t>OLD2</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p>'
    )
    return simple + complex_


def test_set_property_refreshes_cached_field_values():
    tpl = tpl_of(_field_doc())
    tpl.custom_properties["dept"] = "R&D"
    xml = read_docx_part(saved_bytes(tpl), "word/document.xml")
    assert "R&amp;D" in xml
    assert "OLD" not in xml
    # the field machinery is preserved (not dissolved)
    assert "w:fldSimple" in xml and "fldChar" in xml
    # the second cached run no longer carries a stale remainder
    assert "OLD1" not in xml and "OLD2" not in xml


def test_refresh_also_covers_headers_and_noop_for_unknown_names():
    tpl = tpl_of(_field_doc(), headers={"header1.xml": _field_doc()})
    tpl.custom_properties["dept"] = "HQ"
    xml = read_docx_part(saved_bytes(tpl), "word/header1.xml")
    assert "HQ" in xml and "OLD" not in xml
    # a property with no fields anywhere is a no-op
    tpl.custom_properties["other"] = "x"
    xml = read_docx_part(saved_bytes(tpl), "word/document.xml")
    assert "HQ" in xml and ">x<" not in xml


# ---------------- w:sdt content-control sync ----------------


def _sdt_doc(multiline=True):
    ml = ' w:multiLine="1"' if multiline else ""
    return (
        '<w:sdt><w:sdtPr><w:alias w:val="dept"/><w:showingPlcHdr/>'
        f'<w:text{ml}/></w:sdtPr><w:sdtContent><w:p>'
        '<w:r><w:rPr><w:b/></w:rPr><w:t>placeholder</w:t></w:r>'
        '<w:r><w:t>second</w:t></w:r>'
        '</w:p></w:sdtContent></w:sdt>'
    )


def test_sdt_multiline_sync():
    tpl = tpl_of(_sdt_doc(multiline=True))
    tpl.custom_properties["dept"] = "  A\nB  "
    xml = read_docx_part(saved_bytes(tpl), "word/document.xml")
    # placeholder marker and placeholder formatting removed, value set
    assert "showingPlcHdr" not in xml
    assert ">A</w:t>" in xml and ">B</w:t>" in xml
    assert "<w:br/>" in xml
    assert "placeholder" not in xml and "second" not in xml


def test_sdt_single_line_sync():
    tpl = tpl_of(_sdt_doc(multiline=False))
    tpl.custom_properties["dept"] = "A\nB"
    xml = read_docx_part(saved_bytes(tpl), "word/document.xml")
    assert ">A B</w:t>" in xml
    assert "<w:br/>" not in xml


def test_sdt_alias_mismatch_untouched():
    tpl = tpl_of(_sdt_doc())
    tpl.custom_properties["other"] = "X"
    xml = read_docx_part(saved_bytes(tpl), "word/document.xml")
    assert "placeholder" in xml and "second" in xml
