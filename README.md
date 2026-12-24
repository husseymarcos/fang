<p align="center">
  <img src="brand/logo.png" alt="Fang: a tilted white document mascot with black bat ears and vampire fangs on red" width="160" />
</p>

<h1 align="center">Fang</h1>

<p align="center">
  <strong>Bite clean text, Markdown, JSON and CSV out of PDF, Word, PowerPoint and Excel files, fast.</strong><br/>
  Written in <a href="https://blood-lang.org">Blood</a>
</p>

```sh
fang lecture.pdf                                # clean Markdown to stdout
fang lecture.pdf --json                         # [{"page":1,"text":"..."}]
fang deck.pptx --max-slides 250 --json          # slide-numbered segments with strict limits
fang prices.xlsx --csv                          # normalized CSV, ready to pipe into inkvein
fang - --format pdf < notes.pdf                 # read standard input
```

Fang detects the file type from magic bytes and filename, decodes UTF-8 and Windows-1252, and
enforces decompressed byte and page/slide budgets by default so untrusted uploads cannot blow up
memory. No Python, no Poppler, no Node, no WebAssembly—one ~610 KB native binary.

## Install

**From source** (requires [Blood](https://blood-lang.org) 0.0.19):

```sh
git clone https://github.com/husseymarcos/fang && cd fang
blood build --release -o ~/.local/bin/fang
```

## Options

| Option | What it does |
|---|---|
| `-o OUT` | Write output to a file instead of standard output |
| `--json` | Emit `[{"page": 1, "text": "..."}]` JSON segments |
| `--csv` | Emit normalized CSV (best for XLSX and CSV) |
| `--format FMT` | Override auto-detection: `pdf`, `docx`, `pptx`, `xlsx`, `csv`, `txt` |
| `--max-bytes N` | Decompressed byte budget (default: `52428800`, 50 MiB) |
| `--max-slides N` | Maximum PPTX slides allowed (default: `250`) |
| `--max-pages N` | Maximum PDF pages allowed (default: `1000`) |
| `--raw` | Keep original whitespace instead of collapsing runs |

Use `-` as the file to read standard input.

## As a library

```sh
blood pkg add github:husseymarcos/fang@v0.1.0
```

```blood
let doc = fang.extract(bytes, fang.Options {
    filename: "lecture.pdf"
    max_bytes: 10_485_760
})?
let md = fang.render_markdown(doc)
let json = fang.render_json(doc)
```

## Speed

Whole command, from reading the file to printing JSON segments, on a Linux x86_64 server:

| Fixture | Ruby (`pdf-reader` / `rubyzip` + `nokogiri`) | Fang |
|---|---|---|
| Lecture PDF (long_lecture.pdf) | 1,078 ms | **3.3 ms** |
| Lecture deck (20-slide PPTX) | 798 ms | **3.1 ms** |

Median of 10 runs for Fang and 5 runs for Ruby (`bundle exec`). Most of the difference is zero
interpreter startup and native ZIP/XML/PDF parsing in a 610 KB binary.

## Limits

- PDF extraction reads the text layer (no OCR for scanned images) and currently covers single-byte
  and standard text streams; complex `ToUnicode` CMap / CIDFont PDFs are not fully decoded yet.
- XLSX reads the first worksheet (`sheet1.xml`), shared strings, inline strings and numeric values;
  formulas are not evaluated.
- Blood is in early pre-alpha, so expect this to need updates as the language changes.

## License

[MIT](LICENSE)
