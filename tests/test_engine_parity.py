"""Tests for jinja2 parity features: custom filters, loader, __html__,
python str methods, format specs, TemplateError, object semantics."""

import io
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(__file__))
from helpers import make_docx, read_docx_part, text_of, tp

from docxtplrs import DocxTemplate, TemplateError


def render_xml(body, context, autoescape=False, tpl=None, **kw):
    tpl = tpl or DocxTemplate(io.BytesIO(make_docx(body, **kw)))
    tpl.render(context, autoescape=autoescape)
    out = io.BytesIO()
    tpl.save(out)
    return read_docx_part(out.getvalue(), "word/document.xml")


def test_custom_filter():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{ v|shout }}"))))
    tpl.register_filter("shout", lambda v: str(v).upper() + "!")
    xml = render_xml(None, {"v": "hey"}, tpl=tpl)
    assert "HEY!" in text_of(xml)


def test_custom_filter_with_args():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{ v|rep(3, '-') }}"))))
    tpl.register_filter("rep", lambda v, n, sep: sep.join([str(v)] * n))
    xml = render_xml(None, {"v": "ab"}, tpl=tpl)
    assert "ab-ab-ab" in text_of(xml)


def test_custom_test():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{% if v is even %}E{% endif %}"))))
    tpl.register_test("even", lambda v: v % 2 == 0)
    xml = render_xml(None, {"v": 4}, tpl=tpl)
    assert "E" in text_of(xml)


def test_custom_function_and_global():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{ add(2, 3) }}-{{ company }}"))))
    tpl.register_function("add", lambda a, b: a + b)
    tpl.register_global("company", "ACME")
    xml = render_xml(None, {}, tpl=tpl)
    assert "5-ACME" in text_of(xml)


class FakeJinjaEnv:
    """duck-typed jinja2.Environment stand-in"""

    def __init__(self):
        self.autoescape = True
        self.filters = {"double": lambda v: str(v) * 2}
        self.globals = {"gvar": "G"}
        self.tests = {}


def test_jinja_env_duck_typing():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{{ v|double }} {{ gvar }} {{ esc }}"))))
    tpl.render({"v": "x", "esc": "a<b"}, jinja_env=FakeJinjaEnv())
    out = io.BytesIO()
    tpl.save(out)
    xml = read_docx_part(out.getvalue(), "word/document.xml")
    t = text_of(xml)
    assert "xx G" in t
    assert "a&lt;b" in xml  # autoescape picked up from env


def test_template_loader_include():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{% include 'footer_tpl' %}"))))
    tpl.set_template_loader(lambda name: "included {{ v }}" if name == "footer_tpl" else None)
    xml = render_xml(None, {"v": "V"}, tpl=tpl)
    assert "included V" in text_of(xml)


def test_template_loader_import():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{% import 'macros' as m %}{{ m.hello('Bob') }}"))))
    tpl.set_template_loader(
        lambda name: "{% macro hello(n) %}Hi {{ n }}!{% endmacro %}" if name == "macros" else None
    )
    xml = render_xml(None, {}, tpl=tpl)
    assert "Hi Bob!" in text_of(xml)


def test_html_protocol():
    class SafeXml:
        def __html__(self):
            return "<b>raw</b>"

        def __str__(self):
            return "str-version"

    xml = render_xml(tp("{{ o }}"), {"o": SafeXml()})
    assert "<b>raw</b>" in xml


def test_str_methods():
    body = tp("{{ s.capitalize() }}|{{ s.title() }}|{{ s.swapcase() }}|{{ 'a,b'.split(',')[1] }}|{{ '-'.join(lst) }}")
    t = text_of(render_xml(body, {"s": "hello world", "lst": ["a", "b"]}))
    assert "Hello world|Hello World|HELLO WORLD|b|a-b" in t


def test_str_methods_extended():
    body = tp(
        "{{ 'a=b=c'.partition('=')[0] }}|{{ 'a=b=c'.rpartition('=')[2] }}"
        "|{{ 'l1\\nl2'.splitlines()|length }}|{{ 'Ab'.casefold() }}"
        "|{{ '42'.zfill(5) }}|{{ 'x'.center(5) }}|{{ s.isdigit() }}"
    )
    t = text_of(render_xml(body, {"s": "123"}))
    assert "a|c|2|ab|00042|  x  |true" in t


def test_format_method():
    body = tp("{{ '{} and {0}'.format('A', 'B') }}|{{ '{:.2f}'.format(pi) }}|{{ '{:>8}'.format(42) }}|{{ '{:,}'.format(n) }}")
    t = text_of(render_xml(body, {"pi": 3.14159, "n": 1234567}))
    assert "A and A|3.14|      42|1,234,567" in t


def test_format_spec_variants():
    body = tp("{{ '{:+}'.format(5) }}|{{ '{:#x}'.format(255) }}|{{ '{:08.3f}'.format(3.14159) }}|{{ '{:.1%}'.format(0.25) }}|{{ '{:e}'.format(12345.0) }}")
    t = text_of(render_xml(body, {}))
    assert "+5|0xff|0003.142|25.0%|1.234500e+04" in t


def test_template_error_raised():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{% badtag %}"))))
    with pytest.raises(TemplateError):
        tpl.render({})


def test_undefined_length_is_zero():
    t = text_of(render_xml(tp("{{ missing|length }}"), {}))
    assert "0" in t


def test_big_int():
    big = 2**100
    t = text_of(render_xml(tp("{{ n + 1 }}"), {"n": big}))
    assert str(big + 1) in t


def test_object_truthiness():
    class Empty:
        def __len__(self):
            return 0

    t = text_of(render_xml(tp("{% if o %}T{% else %}F{% endif %}"), {"o": Empty()}))
    assert "F" in t


def test_object_comparison():
    class Money:
        def __init__(self, v):
            self.v = v

        def __eq__(self, other):
            return isinstance(other, Money) and self.v == other.v

        def __lt__(self, other):
            return self.v < other.v

    t = text_of(
        render_xml(
            tp("{% if a == b %}EQ{% endif %}{% if a < c %}LT{% endif %}"),
            {"a": Money(5), "b": Money(5), "c": Money(10)},
        )
    )
    assert "EQ" in t and "LT" in t


def test_dict_order_preserved():
    body = tp("{% for k in d %}{{ k }}{% endfor %}")
    t = text_of(render_xml(body, {"d": {"zebra": 1, "apple": 2, "mango": 3}}))
    assert "zebraapplemango" in t


def test_dict_methods():
    body = tp("{{ d.get('x', 'dflt') }}-{{ d.get('a') }}-{{ d.items()|length }}")
    t = text_of(render_xml(body, {"d": {"a": 1}}))
    assert "dflt-1-1" in t


# ---------------- jinja2 filter signature parity ----------------


def test_replace_count():
    t = text_of(render_xml(tp("{{ 'aaaaargh'|replace('a', 'b', 2) }}"), {}))
    assert t == "bbaaargh"
    t = text_of(render_xml(tp("{{ 'aaa'|replace('a','b',count=2) }}"), {}))
    assert t == "bba"
    t = text_of(render_xml(tp("{{ 'aaa'|replace('a','b',0) }}"), {}))
    assert t == "aaa"


def test_int_parity():
    body = tp(
        "{{ '42.23'|int }}|{{ 'x'|int }}|{{ 'x'|int(7) }}|{{ 'ff'|int(0,16) }}"
        "|{{ 'ff'|int(base=16) }}|{{ '0x10'|int(0,0) }}|{{ '1_000'|int }}"
        "|{{ '1e3'|int }}|{{ '010'|int(0,0) }}|{{ 'nan'|int(5) }}"
        "|{{ -42.99|int }}|{{ true|int }}|{{ none|int }}"
    )
    t = text_of(render_xml(body, {}))
    assert t == "42|0|7|255|255|16|1000|1000|10|5|-42|1|0"


def test_float_parity():
    body = tp(
        "{{ '2.5'|float }}|{{ 'x'|float }}|{{ 'x'|float(9) }}"
        "|{{ 'x'|float(default=9.5) }}|{{ '1_000.5'|float }}"
        "|{{ true|float }}|{{ 42|float }}|{{ none|float(1.5) }}"
    )
    t = text_of(render_xml(body, {}))
    assert t == "2.5|0.0|9|9.5|1000.5|1.0|42.0|1.5"


def test_round_parity():
    body = tp(
        "{{ 42.55|round }}|{{ 2.5|round }}|{{ 3.5|round }}|{{ 2.675|round(2) }}"
        "|{{ 42.55|round(1,'floor') }}|{{ 42.51|round(0,'ceil') }}"
        "|{{ 1234.5|round(-2) }}|{{ 42|round }}|{{ 42|round(0,'ceil') }}"
    )
    t = text_of(render_xml(body, {}))
    assert t == "43.0|2.0|4.0|2.67|42.5|43.0|1200.0|42|42.0"


def test_round_invalid_method():
    with pytest.raises(TemplateError):
        render_xml(tp("{{ 1.0|round(0,'bad') }}"), {})


# ---------------- rich python types: decimal / datetime ----------------


def test_decimal_arithmetic():
    from decimal import Decimal

    body = tp("{{ price * rate }}|{{ price + 1 }}|{{ price }}")
    t = text_of(render_xml(body, {"price": Decimal("10.5"), "rate": Decimal("2")}))
    assert t == "21.0|11.5|10.5"


def test_fraction_arithmetic():
    from fractions import Fraction

    t = text_of(render_xml(tp("{{ f * 2 }}"), {"f": Fraction(3, 4)}))
    assert t == "1.5"


def test_datetime_helpers():
    from datetime import date, datetime

    ctx = {"start": date(2024, 1, 1), "end": date(2024, 1, 10), "dt": datetime(2024, 1, 1, 12, 0)}
    assert text_of(render_xml(tp("{{ days_between(end, start) }}"), ctx)) == "9"
    assert text_of(render_xml(tp("{{ add_days(start, 3).strftime('%Y-%m-%d') }}"), ctx)) == "2024-01-04"
    assert text_of(render_xml(tp("{{ add_timedelta(dt, hours=2).strftime('%H:%M') }}"), ctx)) == "14:00"
    # ordering comparisons already work through PyWrapper.rich_compare
    assert text_of(render_xml(tp("{% if start < end %}LT{% endif %}"), ctx)) == "LT"


# ---------------- fuel limit ----------------


def test_fuel_limit():
    tpl = DocxTemplate(io.BytesIO(make_docx(tp("{% for i in range(1000) %}x{% endfor %}"))))
    tpl.fuel_limit = 50
    assert tpl.fuel_limit == 50
    with pytest.raises(TemplateError) as exc:
        tpl.render({})
    assert "fuel" in str(exc.value).lower()
    # raising the limit lets the same template through
    tpl.fuel_limit = None
    assert tpl.fuel_limit is None
    tpl.render({})
    out = io.BytesIO()
    tpl.save(out)
    assert "x" in read_docx_part(out.getvalue(), "word/document.xml")
