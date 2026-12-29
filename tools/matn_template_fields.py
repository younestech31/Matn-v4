#!/usr/bin/env python3
"""تحويل نسخ من القوالب الرسمية الـ17: رموز ``${name}`` ← حقول ``DOCPROPERTY``، وحذف علامات
التحكم ``${block}``/``${/block}``/``${titre}``/``${clause}`` مع إبقاء موضع البنود.

يُشغَّل **مرة واحدة**، ولا يعمل إلا على نسخ: يرفض الكتابة في
``assets/templates/matn`` (القوالب الرسمية لا تُعدَّل — قاعدة 4 في برومبت «مَتْن»).

ثلاث مراحل، ولكل واحدة مخرَج يمكن فحصه قبل التالي:

  1. ``--selfcheck``  يحصي الرموز في كل قالب ويطبع ما سيتغيّر، دون كتابة أي ملف.
  2. ``--dry-run``    يبني الحقول في الذاكرة ويقارن نص المستند قبل/بعد، دون كتابة.
  3. بلا خيار          يكتب ``<out>/<name>.docx`` + ``report.json`` + ``report.md``.

دمج الـruns المقسّمة يستعمل ``normalize_template`` من ``contract-engine`` (وهو ما طلبه البرومبت):

    python3 tools/matn_template_fields.py \
        --engine-path ../Matn/contract-engine \
        --source                     templates-official/ \
        --out                        templates-matn/ \
        --dry-run

بدون ``--engine-path`` يرفض السكربت العمل (لا يكتب ولا يخمّن): الدمج هو الجزء الذي أنجزه
المحرك المرجعي، وإعادة كتابته هنا تعني نسخة ثانية منه تتباعد عنه.

ملاحظات تنفيذية:
  * حقل ``DATE`` غير مستعمل إطلاقًا: تحديثه يغيّر تاريخ العقد. تاريخ العقد يجب أن يكون قيمة
    ``DOCPROPERTY`` (مثل ``date_acte``) تُملأ مرة واحدة.
  * نص بديل الحقل قبل أول تحديث هو ``«name»`` (بين علامتي تنصيص زاويتين) حتى يرى المستخدم
    ما يجب ملؤه، ثم يغلبه ``references.updateFields``.
  * ``${block}`` يصبح فقرة فارغة عليها إشارة مرجعية باسم ``bunud`` ليجدها من يُدرج بندًا من
    Quick Parts، و``${/block}``/``${titre}``/``${clause}`` تُحذف وحدها.
  * أي ``[...]`` (صيغة الرموز التفاعلية في المحرك المرجعي) **لا** تُحوَّل؛ تُذكر في التقرير فقط.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DOCX_NS = {
    "w": W,
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "custom": "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}

TEXT_PARTS = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$")
TOKEN = re.compile(r"\$\{([^{}\n]{1,80})\}")
BRACKET = re.compile(r"\[([^\[\]\n]{1,60})\]")
CONTROL = {"block", "/block", "titre", "clause", "else", "/if", "/each", "/each"}
BLOCK_NAME = "bunud"

#: القوالب الرسمية: لا تُكتب أبدًا.
OFFICIAL = re.compile(r"assets[/\\]templates[/\\]matn([/\\]|$)")


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


# --------------------------------------------------------------------------------------
# تخطيط الرموز (منطق خالص، يُختبر بلا XML)
# --------------------------------------------------------------------------------------


@dataclass
class Segment:
    kind: str  # "text" | "field" | "control"
    value: str


def plan(text: str) -> list[Segment]:
    """يقسّم نصًا إلى مقاطع: نص حرفي، حقول، علامات تحكم."""
    out: list[Segment] = []
    at = 0
    for m in TOKEN.finditer(text):
        if m.start() > at:
            out.append(Segment("text", text[at : m.start()]))
        inner = m.group(1).strip()
        out.append(Segment("control" if inner in CONTROL else "field", inner))
        at = m.end()
    if at < len(text):
        out.append(Segment("text", text[at:]))
    return out


def placeholder(name: str) -> str:
    return f"«{name}»"


def expected_text(text: str) -> str:
    """نص الفقرة كما يجب أن يظهر بعد التحويل: الحقل يعرض ``«name»``، والتحكم يُحذف."""
    return "".join(s.value if s.kind == "text" else (placeholder(s.value) if s.kind == "field" else "") for s in plan(text))


def fields_in(text: str) -> list[str]:
    return [s.value for s in plan(text) if s.kind == "field"]


def controls_in(text: str) -> list[str]:
    return [s.value for s in plan(text) if s.kind == "control"]


# --------------------------------------------------------------------------------------
# قراءة/كتابة الحزمة
# --------------------------------------------------------------------------------------


def text_parts(z: zipfile.ZipFile) -> list[str]:
    return [n for n in z.namelist() if TEXT_PARTS.match(n)]


def part_paragraphs(data: bytes) -> list[str]:
    """فقرات الجزء كنصوص مسطّحة، بلا وسوم (للمقارنة والفحص)."""
    root = ET.fromstring(data)
    out = []
    for p in root.iter(w("p")):
        out.append("".join(t.text or "" for t in p.iter(w("t"))))
    return out


def plain_text_docx(source: str | Path | io.BytesIO) -> list[str]:
    with zipfile.ZipFile(source) as z:
        out: list[str] = []
        for n in text_parts(z):
            out.extend(part_paragraphs(z.read(n)))
        return out


def document_text(source: str | Path | io.BytesIO) -> str:
    return "\n".join(plain_text_docx(source))


# --------------------------------------------------------------------------------------
# الجراحة على XML: تحتاج lxml (كما المحرك المرجعي) حفاظًا على بادئات mc:Ignorable
# --------------------------------------------------------------------------------------


def _lxml():
    try:
        from lxml import etree  # noqa: PLC0415
    except ImportError:  # pragma: no cover - بيئة المستخدم
        sys.exit(
            "هذا السكربت يحتاج lxml (الاعتماد نفسه الذي يستعمله contract-engine):\n"
            "    python3 -m pip install lxml\n"
            "بدونه لا يمكن إعادة كتابة document.xml بأمان (ElementTree يعيد تسمية البادئات\n"
            "ويكسر mc:Ignorable فيرفض Word الملف)."
        )
    return etree


def field_runs(etree, name: str, rpr, rtl_hint: bool):
    """خمسة runs: begin · instrText · separate · نتيجة مؤقتة · end."""

    def run(*children):
        r = etree.Element(w("r"))
        if rpr is not None:
            r.append(etree.fromstring(etree.tostring(rpr)))
        for c in children:
            r.append(c)
        return r

    def fld(kind):
        e = etree.Element(w("fldChar"))
        e.set(w("fldCharType"), kind)
        return e

    instr = etree.Element(w("instrText"))
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f' DOCPROPERTY "{name}" '
    shown = etree.Element(w("t"))
    shown.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    shown.text = placeholder(name)
    return [run(fld("begin")), run(instr), run(fld("separate")), run(shown), run(fld("end"))]


def text_run(etree, text: str, rpr):
    r = etree.Element(w("r"))
    if rpr is not None:
        r.append(etree.fromstring(etree.tostring(rpr)))
    t = etree.Element(w("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def transform_paragraph(etree, p, stats: dict) -> None:
    """يستبدل، داخل فقرة، كل run يحمل رموزًا بمقاطع نصية/حقول."""
    for run in list(p.iter(w("r"))):
        ts = [t for t in run.findall(w("t"))]
        if not ts:
            continue
        joined = "".join(t.text or "" for t in ts)
        if "${" not in joined:
            continue
        segments = plan(joined)
        if all(s.kind == "text" for s in segments):
            continue
        rpr = run.find(w("rPr"))
        parent = run.getparent()
        index = list(parent).index(run)
        parent.remove(run)
        made = []
        for s in segments:
            if s.kind == "text":
                if s.value:
                    made.append(text_run(etree, s.value, rpr))
            elif s.kind == "field":
                made.extend(field_runs(etree, s.value, rpr, False))
                stats["fields"] += 1
                stats["names"].add(s.value)
            else:
                stats["controls"] += 1
                stats["control_names"].add(s.value)
                if s.value == "block":
                    # موضع البند: إشارة مرجعية على الفقرة نفسها.
                    start = etree.Element(w("bookmarkStart"))
                    start.set(w("id"), "9001")
                    start.set(w("name"), BLOCK_NAME)
                    end = etree.Element(w("bookmarkEnd"))
                    end.set(w("id"), "9001")
                    parent.insert(index, start)
                    index += 1
                    made.append(("END_BOOKMARK", end))
        for offset, item in enumerate(made):
            if isinstance(item, tuple):
                parent.insert(index + offset, item[1])
            else:
                parent.insert(index + offset, item)


def transform_part(etree, data: bytes, stats: dict) -> bytes:
    root = etree.fromstring(data)
    for p in root.iter(w("p")):
        transform_paragraph(etree, p, stats)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def transform_package(engine_normalize, raw: bytes, stats: dict) -> bytes:
    """normalize_template أولًا (يدمج الـruns)، ثم الجراحة، مع نسخ بقية الأجزاء حرفيًا."""
    normalised = raw
    if engine_normalize is not None:
        normalised, _findings = engine_normalize(raw)
    etree = _lxml()
    zin = zipfile.ZipFile(io.BytesIO(normalised))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if TEXT_PARTS.match(item.filename):
                data = transform_part(etree, data, stats)
            zout.writestr(item, data)
    return out.getvalue()


# --------------------------------------------------------------------------------------
# المحرك المرجعي
# --------------------------------------------------------------------------------------


def load_normalize(engine_path: Path):
    """``normalize_template`` من contract-engine (``core/ce/docx_engine.py``)."""
    core = engine_path / "core"
    if not (core / "ce" / "docx_engine.py").is_file():
        sys.exit(f"--engine-path: لم أجد {core / 'ce' / 'docx_engine.py'}")
    sys.path.insert(0, str(core))
    try:
        from ce.docx_engine import normalize_template  # noqa: PLC0415
    except Exception as error:  # pragma: no cover - بيئة المستخدم
        sys.exit(
            "فشل استيراد normalize_template من contract-engine.\n"
            f"  {type(error).__name__}: {error}\n"
            "المحرك يحتاج اعتمادياته (requirements.txt) قبل أن يُستورد."
        )
    return normalize_template


# --------------------------------------------------------------------------------------
# المراحل
# --------------------------------------------------------------------------------------


def templates(source: Path) -> list[Path]:
    files = sorted(p for p in source.rglob("*.docx") if not p.name.startswith("~$"))
    if not files:
        sys.exit(f"لا ملفات .docx في {source}")
    return files


def selfcheck(source: Path) -> int:
    rows = []
    total_fields = total_controls = 0
    for path in templates(source):
        text = document_text(path)
        fields = fields_in(text)
        controls = controls_in(text)
        brackets = BRACKET.findall(re.sub(r"\$\{[^{}\n]*\}", "", text))
        total_fields += len(fields)
        total_controls += len(controls)
        repeated = sorted({n for n in fields if fields.count(n) > 1})
        rows.append(
            {
                "template": path.name,
                "fields": len(fields),
                "distinct": len(set(fields)),
                "repeated": repeated,
                "controls": sorted(set(controls)),
                "brackets_left": sorted(set(brackets)),
            }
        )
    print(f"{'template':26} {'fields':>6} {'distinct':>8} {'controls':>8}  repeated")
    for r in rows:
        print(f"{r['template']:26} {r['fields']:6} {r['distinct']:8} {len(r['controls']):8}  {r['repeated']}")
    print(f"\nالمجموع: {total_fields} حقلًا، {total_controls} علامة تحكم، في {len(rows)} قالبًا")
    brackets = sorted({b for r in rows for b in r["brackets_left"]})
    if brackets:
        print(f"رموز [..] لم تُحوَّل (تُترك للمحرر): {brackets[:12]}{' …' if len(brackets) > 12 else ''}")
    return 0


def convert(source: Path, out: Path, normalize, dry_run: bool) -> int:
    if OFFICIAL.search(str(out)):
        sys.exit("أوقفني: هذا مجلد القوالب الرسمية. اعمل على نسخ (قاعدة 4).")
    report = []
    failures = 0
    for path in templates(source):
        raw = path.read_bytes()
        before = plain_text_docx(io.BytesIO(raw))
        stats = {"fields": 0, "controls": 0, "names": set(), "control_names": set()}
        after_bytes = transform_package(normalize, raw, stats)
        after = plain_text_docx(io.BytesIO(after_bytes))
        # المقارنة: نص متوقَّع من "قبل" (برموزه) يساوي نص "بعد" (بحقوله).
        want = [expected_text(p) for p in before]
        got = [p for p in after]
        same = want == got
        if not same:
            failures += 1
            for i, (a, b) in enumerate(zip(want, got)):
                if a != b:
                    report.append({"template": path.name, "text_mismatch": {"paragraph": i, "want": a[:120], "got": b[:120]}})
                    break
        entry = {
            "template": path.name,
            "fields": stats["fields"],
            "names": sorted(stats["names"]),
            "controls": stats["controls"],
            "control_names": sorted(stats["control_names"]),
            "text_equal": same,
        }
        report.append(entry)
        if not dry_run:
            out.mkdir(parents=True, exist_ok=True)
            (out / path.name).write_bytes(after_bytes)
    (Path.cwd() / "matn-template-report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf8")
    lines = ["# تقرير تحويل القوالب", "", "| القالب | حقول | أسماء | تحكم | النص متطابق |", "|---|---|---|---|---|"]
    for e in report:
        if "fields" in e:
            lines.append(f"| {e['template']} | {e['fields']} | {len(e['names'])} | {len(e['control_names'])} | {'نعم' if e['text_equal'] else '**لا**'} |")
    lines += ["", f"إخفاقات: {failures}"]
    (Path.cwd() / "matn-template-report.md").write_text("\n".join(lines) + "\n", encoding="utf8")
    print("\n".join(lines))
    return 1 if failures else 0


def main(argv: Iterable[str]) -> int:
    ap = argparse.ArgumentParser(description="تحويل رموز القوالب إلى حقول DOCPROPERTY (على نسخ فقط).")
    ap.add_argument("--source", type=Path, required=True, help="مجلد نسخ القوالب")
    ap.add_argument("--out", type=Path, help="مجلد الناتج (لا يجوز أن يكون مجلد القوالب الرسمية)")
    ap.add_argument("--engine-path", type=Path, help="مسار مستودع contract-engine (لـnormalize_template)")
    ap.add_argument("--selfcheck", action="store_true", help="إحصاء فقط، دون XML أو كتابة")
    ap.add_argument("--dry-run", action="store_true", help="تحويل في الذاكرة ومقارنة النص، دون كتابة ملفات")
    args = ap.parse_args(list(argv))

    if args.selfcheck:
        return selfcheck(args.source)

    if args.engine_path is None:
        sys.exit(
            "أوقفني: بدون --engine-path لا يوجد normalize_template، والرموز في القوالب الرسمية\n"
            "مقسّمة عبر runs. ادمج أولًا، أو مرّر --engine-path إلى مستودع contract-engine."
        )
    if not args.dry_run and args.out is None:
        sys.exit("--out مطلوب (إلا مع --dry-run/--selfcheck)")
    if OFFICIAL.search(str(args.source)):
        print("تنبيه: المصدر هو مجلد القوالب الرسمية؛ لن يُكتب فيه، والناتج يذهب إلى --out.", file=sys.stderr)

    return convert(args.source, args.out or Path("."), load_normalize(args.engine_path), args.dry_run)


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
