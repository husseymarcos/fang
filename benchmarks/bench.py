#!/usr/bin/env python3
"""Reproducible end-to-end benchmarks and CLI smoke checks for fang.

Fixtures are generated programmatically (no binary test files in git).
Standard library only; requires Python 3.8+ and a built fang binary.

Bench:
    blood build --release --lto thin --opt 3 -o fang
    python3 benchmarks/bench.py bench --binary ./fang
    python3 benchmarks/bench.py bench --binary ./fang --samples 5 --warmup 1 --keep

Smoke (edge-case CLI behaviour: overflow flags, limits, encodings, bad input):
    python3 benchmarks/bench.py smoke --binary ./fang
"""

import argparse
import io
import json
import os
import platform
import random
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile
import zlib
from xml.sax.saxutils import escape

WORDS = (
    "alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo "
    "lima mango nectar onyx pixel quartz river solar tundra umbra vector"
).split()


def sentence(rng, n=9):
    return " ".join(rng.choice(WORDS) for _ in range(n)).capitalize() + "."


def build_pdf_bytes(objs):
    """objs: list[bytes] object bodies; returns a minimal valid PDF."""
    out = bytearray(b"%PDF-1.4\n")
    offs = [0]
    for i, body in enumerate(objs, start=1):
        offs.append(len(out))
        out += f"{i} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(out)
    out += f"xref\n0 {len(offs)}\n0000000000 65535 f \n".encode()
    for off in offs[1:]:
        out += f"{off:010d} 00000 n \n".encode()
    out += (
        f"trailer\n<< /Size {len(offs)} /Root 1 0 R >>\n"
        f"startxref\n{xref}\n%%EOF\n"
    ).encode()
    return bytes(out)


def make_pdf(path, pages=30, rng=None):
    rng = rng or random.Random(42)
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>"]
    kids = " ".join(f"{3 + i} 0 R" for i in range(pages))
    objs.append(
        f"<< /Type /Pages /Count {pages} /MediaBox [0 0 612 792] "
        f"/Kids [{kids}] >>".encode()
    )
    font_id = 3 + pages
    for p in range(pages):
        content_id = font_id + 1 + p
        objs.append(
            f"<< /Type /Page /Parent 2 0 R "
            f"/Resources << /Font << /F1 {font_id} 0 R >> >> "
            f"/Contents {content_id} 0 R >>".encode()
        )
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    for p in range(pages):
        lines = [f"Lecture notes page {p + 1}"]
        lines += [sentence(rng, 11) for _ in range(11)]
        text = "BT /F1 12 Tf 50 750 Td "
        for j, line in enumerate(lines):
            if j:
                text += "0 -16 Td "
            text += f"({line}) Tj "
        text += "ET"
        raw = zlib.compress(text.encode())
        objs.append(
            f"<< /Length {len(raw)} /Filter /FlateDecode >>\nstream\n".encode()
            + raw
            + b"\nendstream"
        )
    with open(path, "wb") as f:
        f.write(build_pdf_bytes(objs))


def zip_write(path, entries):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries:
            z.writestr(name, data)


def make_pptx(path, slides=60, rng=None):
    rng = rng or random.Random(7)
    entries = []
    for i in range(1, slides + 1):
        runs = "".join(
            f"<a:p><a:r><a:t>{escape(sentence(rng, 8))}</a:t></a:r></a:p>"
            for _ in range(4)
        )
        xml = f"<p:sld><p:cSld><p:sp><p:txBody>{runs}</p:txBody></p:sp></p:cSld></p:sld>"
        entries.append((f"ppt/slides/slide{i}.xml", xml))
    zip_write(path, entries)


def make_docx(path, paras=200, rng=None):
    rng = rng or random.Random(11)
    body = "".join(
        f"<w:p><w:r><w:t>{escape(sentence(rng, 12))}</w:t></w:r></w:p>"
        for _ in range(paras)
    )
    xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        "<w:document><w:body>" + body + "</w:body></w:document>"
    )
    zip_write(path, [("word/document.xml", xml)])


def make_xlsx(path, rows=20_000):
    strings = ["SKU", "Name", "Price"]
    strings += [f"SKU-{i:04d}" for i in range(1_000)]
    strings += [f"Product {i}" for i in range(100)]
    sst = "".join(f"<si><t>{escape(s)}</t></si>" for s in strings)
    shared = f'<sst count="{rows + 1}" uniqueCount="{len(strings)}">{sst}</sst>'

    def cell(ref, idx=None, val=None):
        if idx is not None:
            return f'<c r="{ref}" t="s"><v>{idx}</v></c>'
        return f'<c r="{ref}"><v>{val}</v></c>'

    parts = ["<worksheet><sheetData>"]
    parts.append(
        "<row>"
        + cell("A1", idx=0)
        + cell("B1", idx=1)
        + cell("C1", idx=2)
        + "</row>"
    )
    for i in range(rows):
        r = i + 2
        parts.append(
            "<row>"
            + cell(f"A{r}", idx=3 + (i % 1_000))
            + cell(f"B{r}", idx=1_003 + (i % 100))
            + cell(f"C{r}", val=f"{(i * 37) % 10_000 / 100:.2f}")
            + "</row>"
        )
    parts.append("</sheetData></worksheet>")
    workbook = (
        '<workbook><sheets><sheet name="Prices" sheetId="1" r:id="rId1"/>'
        "</sheets></workbook>"
    )
    rels = (
        "<Relationships><Relationship Id=\"rId1\" Type=\"worksheet\" "
        'Target="worksheets/sheet1.xml"/></Relationships>'
    )
    zip_write(
        path,
        [
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", rels),
            ("xl/sharedStrings.xml", shared),
            ("xl/worksheets/sheet1.xml", "".join(parts)),
        ],
    )


def make_csv(path, rows=100_000, rng=None):
    rng = rng or random.Random(3)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write("SKU,Name,Price\n")
        for i in range(rows):
            if i % 10 == 0:
                name = f'"Widget, {i % 100}"'
            else:
                name = f"Widget {i % 100}"
            f.write(f"SKU-{i % 1000:04d},{name},{(i * 37) % 10000 / 100:.2f}\n")


def generate_fixtures(workdir):
    fixtures = {
        "lecture.pdf": (make_pdf, {}),
        "deck.pptx": (make_pptx, {}),
        "report.docx": (make_docx, {}),
        "prices.xlsx": (make_xlsx, {}),
        "big.csv": (make_csv, {}),
    }
    paths = {}
    for name, (maker, kw) in fixtures.items():
        path = os.path.join(workdir, name)
        maker(path, **kw)
        paths[name] = path
    return paths


# (fixture file, extra CLI args)
WORKLOADS = [
    ("lecture.pdf", ["--json"]),
    ("deck.pptx", ["--json"]),
    ("report.docx", []),
    ("prices.xlsx", ["--csv"]),
    ("big.csv", []),
]


def time_runs(binary, args, warmup, samples):
    times = []
    out_len = 0
    for i in range(warmup + samples):
        start = time.perf_counter()
        proc = subprocess.run(
            [binary] + args, stdout=subprocess.PIPE, stderr=subprocess.PIPE
        )
        times.append(time.perf_counter() - start)
        if proc.returncode != 0:
            raise RuntimeError(
                f"fang exited {proc.returncode} for {args}: "
                f"{proc.stderr.decode(errors='replace')[:300]}"
            )
        out_len = len(proc.stdout)
    return times[warmup:], out_len


def cmd_bench(args):
    binary = os.path.abspath(args.binary)
    if not os.path.isfile(binary):
        print(f"error: fang binary not found: {binary}", file=sys.stderr)
        return 2
    cleanup = None
    if args.workdir:
        os.makedirs(args.workdir, exist_ok=True)
        workdir = args.workdir
    else:
        cleanup = tempfile.TemporaryDirectory(prefix="fang-bench-")
        workdir = cleanup.name
    try:
        paths = generate_fixtures(workdir)
        rows = []
        for name, extra in WORKLOADS:
            argv = [paths[name]] + extra
            samples, out_len = time_runs(binary, argv, args.warmup, args.samples)
            rows.append(
                {
                    "workload": name + (" " + " ".join(extra) if extra else ""),
                    "input_bytes": os.path.getsize(paths[name]),
                    "output_bytes": out_len,
                    "median_ms": round(statistics.median(samples) * 1000, 2),
                    "min_ms": round(min(samples) * 1000, 2),
                    "samples_ms": [round(s * 1000, 2) for s in samples],
                }
            )
            print(
                f"{rows[-1]['workload']:<28} in {rows[-1]['input_bytes'] // 1024:>6} KiB "
                f"out {out_len // 1024:>7} KiB  median {rows[-1]['median_ms']:>8.1f} ms  "
                f"min {rows[-1]['min_ms']:>8.1f} ms"
            )
        if args.json_out:
            payload = {
                "binary": binary,
                "platform": platform.platform(),
                "machine": platform.machine(),
                "samples": args.samples,
                "warmup": args.warmup,
                "results": rows,
            }
            with open(args.json_out, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=2)
                f.write("\n")
            print(f"wrote {args.json_out}")
        return 0
    finally:
        if cleanup is not None and not args.keep:
            cleanup.cleanup()
        elif args.keep or args.workdir:
            print(f"fixtures kept in {workdir}")


def zip_bytes(entries):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries:
            z.writestr(name, data)
    return buf.getvalue()


class Smoke:
    def __init__(self, binary, workdir):
        self.binary = binary
        self.workdir = workdir
        self.failures = []

    def write(self, name, data):
        path = os.path.join(self.workdir, name)
        with open(path, "wb") as f:
            f.write(data)
        return path

    def run(self, argv, inp=None):
        return subprocess.run(
            [self.binary] + argv,
            input=inp,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=30,
        )

    def check(self, name, argv, inp, want_rc, want_out=None, want_err=None):
        try:
            proc = self.run(argv, inp)
        except subprocess.TimeoutExpired:
            self.failures.append(f"{name}: timed out")
            print(f"FAIL {name}: timed out")
            return
        problems = []
        if proc.returncode != want_rc:
            problems.append(f"rc={proc.returncode} want {want_rc}")
        if b"blood trap" in proc.stderr or b"integer_overflow" in proc.stderr:
            problems.append("runtime trap in stderr")
        if want_out is not None and want_out not in proc.stdout:
            problems.append(f"stdout {proc.stdout[:120]!r} missing {want_out[:60]!r}")
        if want_err is not None and want_err not in proc.stderr:
            problems.append(f"stderr {proc.stderr[:160]!r} missing {want_err[:60]!r}")
        if problems:
            self.failures.append(f"{name}: {'; '.join(problems)}")
            print(f"FAIL {name}: {'; '.join(problems)}")
        else:
            print(f"ok   {name}")


def cmd_smoke(args):
    binary = os.path.abspath(args.binary)
    if not os.path.isfile(binary):
        print(f"error: fang binary not found: {binary}", file=sys.stderr)
        return 2
    tmp = tempfile.TemporaryDirectory(prefix="fang-smoke-")
    s = Smoke(binary, tmp.name)
    tiny_csv = s.write("tiny.csv", b"a,b\n1,2\n")

    # CLI numbers: overflow is a usage error, u64 max is accepted.
    s.check("max-bytes overflow", [tiny_csv, "--max-bytes", "99999999999999999999999999"],
            None, 2, None, b"invalid --max-bytes")
    s.check("max-bytes u64 max", [tiny_csv, "--max-bytes", "18446744073709551615"],
            None, 0, b"| a | b |")
    s.check("no args", [], None, 2, None, b"usage:")
    s.check("unknown flag", [tiny_csv, "--bogus"], None, 2, None, b"usage:")
    s.check("missing flag value", [tiny_csv, "--max-bytes"], None, 2, None, b"usage:")
    s.check("missing file", [os.path.join(tmp.name, "nope.pdf")],
            None, 1, None, b"could not read")
    s.check("unwritable output", [tiny_csv, "-o", os.path.join(tmp.name, "no-dir", "out.txt")],
            None, 1, None, b"could not write")

    # Byte budgets apply to CSV/TXT too; empty input at limit 0 is fine.
    s.check("csv over max-bytes", ["-", "--format", "csv", "--max-bytes", "1"],
            b"a,b\n1,2\n", 1, None, b"byte limit")
    s.check("txt over max-bytes 0", ["-", "--format", "txt", "--max-bytes", "0"],
            b"x", 1, None, b"byte limit")
    s.check("empty txt at max-bytes 0", ["-", "--format", "txt", "--max-bytes", "0"],
            b"", 0, b"")

    # Encodings over stdin.
    s.check("utf16le text", ["-", "--format", "txt"],
            "Hello World".encode("utf-16"), 0, b"Hello World")
    s.check("utf16be csv", ["-", "--format", "csv"],
            b"\xfe\xff" + "a,b\n1,2\n".encode("utf-16-be"), 0, b"| 1 | 2 |")
    s.check("cp1252 text", ["-", "--format", "txt"],
            "Caf\xe9 \x93hi\x94".encode("latin-1"), 0, "Café".encode("utf-8"))

    # Empty and corrupt files: clean errors, never traps.
    s.check("empty file", [s.write("empty.txt", b"")], None, 0, b"")
    s.check("garbage pdf", [s.write("junk.pdf", b"%PDF-1.7\nnot a pdf {{{")],
            None, 1, None, b"fang:")
    s.check("truncated zip xlsx", [s.write("trunc.xlsx", b"PK\x03\x04garbagegarbage")],
            None, 1, None, b"fang:")

    # XLSX shared-string index with 26 digits: empty cell, no trap.
    sheet = (
        '<worksheet><sheetData><row><c t="s"><v>99999999999999999999999999</v></c>'
        '<c t="s"><v>0</v></c></row></sheetData></worksheet>'
    )
    xlsx = s.write("ovf.xlsx", zip_bytes([
        ("xl/sharedStrings.xml", "<sst><si><t>real</t></si></sst>"),
        ("xl/worksheets/sheet1.xml", sheet),
    ]))
    s.check("xlsx shared index overflow", [xlsx, "--csv"], None, 0, b",real\n")

    # PPTX entry with an overflowing slide number is ignored.
    pptx = s.write("ovf.pptx", zip_bytes([
        ("ppt/slides/slide99999999999999999999999.xml", "<p:sld><a:t>Hi</a:t></p:sld>"),
    ]))
    s.check("pptx slide number overflow", [pptx], None, 1, None, b"no readable slides")

    # Oversized PPTX aggregate reports the size limit, not a corrupt archive.
    big_slide = "<p:sld><a:t>" + "a" * 4_000 + "</a:t></p:sld>"
    big = s.write("big.pptx", zip_bytes(
        [(f"ppt/slides/slide{i + 1}.xml", big_slide) for i in range(8)]
    ))
    s.check("pptx aggregate over limit", [big, "--max-bytes", "4096"],
            None, 1, None, b"exceeds the size limit")

    # Unknown XML entities pass through literally; nothing is fetched.
    docx_xml = (
        '<?xml version="1.0"?>'
        '<!DOCTYPE w:document [<!ENTITY xxe SYSTEM "file:///etc/hostname">]>'
        "<w:document><w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p>"
        "</w:body></w:document>"
    )
    docx = s.write("xxe.docx", zip_bytes([("word/document.xml", docx_xml)]))
    s.check("docx unknown entity", [docx], None, 0, b"&xxe;")

    tmp.cleanup()
    if s.failures:
        print(f"\nsmoke: {len(s.failures)} failure(s)")
        return 1
    print("\nsmoke: all checks passed")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    sub = parser.add_subparsers(dest="command")

    bench = sub.add_parser("bench", help="time fang on generated fixtures")
    bench.add_argument("--binary", default="./fang")
    bench.add_argument("--samples", type=int, default=9)
    bench.add_argument("--warmup", type=int, default=3)
    bench.add_argument("--workdir", default=None, help="fixture directory (kept)")
    bench.add_argument("--keep", action="store_true", help="keep temp fixtures")
    bench.add_argument("--json-out", default=None)
    bench.set_defaults(func=cmd_bench)

    smoke = sub.add_parser("smoke", help="CLI edge-case checks")
    smoke.add_argument("--binary", default="./fang")
    smoke.set_defaults(func=cmd_smoke)

    args = parser.parse_args(argv)
    if not hasattr(args, "func"):
        parser.print_help()
        return 2
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
