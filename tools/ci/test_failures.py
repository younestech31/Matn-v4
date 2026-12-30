#!/usr/bin/env python3
"""يقرأ ``tests.log`` (خرج ``cargo test --no-fail-fast``) ويحوّل كل اختبار فاشل إلى:

  * **annotation** على الـcheck run — تُقرأ من ``api.github.com``، لأن ملفات الـartifacts
    وسجلات المهام تُخدَّم من نطاق blob لا يصله كل بيئة.
  * سطر في **step summary** (ملخّص المهمة).
  * ملف ``test-failures.json`` يمكن تنزيله مع الـartifacts أو قراءته في السجل.

لا يفشل أبدًا: أي خطأ في القراءة يُطبع ويُنهي بصفر، كي لا يحجب تقريره عن الخطوات التالية.

الاستعمال::

    python tools/ci/test_failures.py tests.log [more.log ...]
"""

from __future__ import annotations

import json
import os
import re
import sys

#: سطر يبدأ قسمًا لاختبار فاشل: ``---- tests::a::b stdout ----``
SECTION = re.compile(r"^---- (?P<name>.+?) stdout ----\s*$")
#: سطر libtest لكل اختبار فشل.
FAILED = re.compile(r"^test (?P<name>\S+) \.\.\. FAILED\s*$")
#: سطر cargo الذي يسمّي الحزمة الفاشلة.
CRATE = re.compile(r"error: test failed, to rerun pass `-p (?P<crate>[A-Za-z0-9_-]+)`")
#: أول سطر في قسم الفشل يقول عادةً ما جرى.
INTERESTING = re.compile(r"panicked at|assertion|^  left:|^ right:|^thread |^error")

MAX_LINES = 12
MAX_CHARS = 2500


def escape(text: str) -> str:
    """هروب رسائل أوامر GitHub: يُقرأ النص كما هو في الـannotation."""
    return text.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")


def escape_title(text: str) -> str:
    """في خصائص الأمر يُهرب أيضًا ``:`` و``,`` وإلا قُطع العنوان عند أول ``::``."""
    return escape(text).replace(":", "%3A").replace(",", "%2C")


def read(paths: list[str]) -> tuple[dict[str, list[str]], list[str], list[str]]:
    sections: dict[str, list[str]] = {}
    order: list[str] = []
    crates: list[str] = []
    current: str | None = None
    for path in paths:
        try:
            with open(path, encoding="utf8", errors="replace") as f:
                lines = f.read().splitlines()
        except OSError as e:
            print(f"cannot read {path}: {e}")
            continue
        for line in lines:
            m = SECTION.match(line)
            if m:
                current = m.group("name")
                sections.setdefault(current, [])
                if current not in order:
                    order.append(current)
                continue
            if current and (line.startswith("failures:") or line.startswith("test result:")):
                current = None
            elif current:
                sections[current].append(line)
                continue
            m = FAILED.match(line)
            if m and m.group("name") not in order:
                order.append(m.group("name"))
                sections.setdefault(m.group("name"), [])
                continue
            m = CRATE.search(line)
            if m and m.group("crate") not in crates:
                crates.append(m.group("crate"))
    return sections, order, crates


def digest(lines: list[str]) -> list[str]:
    """نصّ الفشل كما ينفعه قارئه: سطر الـpanic وما يليه (رسالة assert أو رسالة unwrap)."""
    picked = [ln.rstrip() for ln in lines if ln.strip()]
    for i, line in enumerate(picked):
        if line.startswith("thread ") or INTERESTING.search(line):
            return picked[i : i + MAX_LINES]
    return picked[:MAX_LINES]


def main(argv: list[str]) -> int:
    # stdout على ويندوز cp1252: حرف واحد خارجها يُسقط الطباعة فيضيع ما بقي من الاختبارات.
    try:
        sys.stdout.reconfigure(encoding="utf8", errors="replace")
    except (AttributeError, ValueError):
        pass
    if not argv:
        print("usage: test_failures.py tests.log [...]")
        return 0
    sections, order, crates = read(argv)
    report = []
    for name in order:
        body = "\n".join(digest(sections.get(name, [])))
        if len(body) > MAX_CHARS:
            body = body[:MAX_CHARS] + "\n…"
        report.append({"test": name, "detail": body})
        print(f"::error title={escape_title(name)}::{escape(body or 'failed (no output in the log)')}")
    for crate in crates:
        print(f"::error title=failing crate::{escape(crate)}")
    print(f"failing tests: {len(order)}; failing crates: {', '.join(crates) or '(none named)'}")

    with open("test-failures.json", "w", encoding="utf8") as f:
        json.dump({"tests": report, "crates": crates, "logs": argv}, f, ensure_ascii=False, indent=2)

    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary and order:
        with open(summary, "a", encoding="utf8") as f:
            f.write("### اختبارات فاشلة\n\n| الاختبار | أول سطور الفشل |\n|---|---|\n")
            for entry in report:
                first = entry["detail"].splitlines()[:3]
                cell = "<br>".join(ln.replace("|", "\\|") for ln in first) or "—"
                f.write(f"| `{entry['test']}` | {cell} |\n")
            if crates:
                f.write(f"\n**الحزم الفاشلة:** {', '.join(f'`{c}`' for c in crates)}\n")
    return 0


if __name__ == "__main__":
    # لا يفشل هذا السكربت أبدًا: فشله يُخفي تقريره بدل أن ينشره.
    try:
        code = main(sys.argv[1:])
    except Exception as error:  # noqa: BLE001 - the report must never hide itself
        import traceback

        print(f"::warning title=test_failures.py::{escape(str(error))}")
        traceback.print_exc(file=sys.stderr)
        code = 0
    raise SystemExit(code)
