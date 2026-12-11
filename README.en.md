# Bilingual Word Layout

[中文](README.md) · [Download a release](https://github.com/KNT006/bilingual-word-layout/releases/latest) · [Maintainer handoff (中文)](PROJECT_MEMORY.md) · [MIT license](LICENSE)

Turn Markdown or structured JSON into an editable Word document using your project's DOCX or DOTX template. Preserve CJK and Latin font choices, custom paragraph styles, section margins and page fields. Write equations in LaTeX and edit them in Word. The command-line tools also help diagnose gaps before figures and unexpected changes in text color. Processing runs locally.

## Try it

Use Python 3.10 or later. Extract the release ZIP or clone the repository, open a terminal in its root, and run:

```shell
python -m pip install ".[pandoc]"
word-layout doctor
word-layout build --input examples/quickstart.md --output example.docx --profile en
```

Open `example.docx` in Word and select either equation. For an existing system installation of Pandoc, a plain `python -m pip install .` is sufficient. The base install also handles JSON documents without math and all read-only audits. Try `word-layout build --input examples/plain.json --output plain.docx`. If you install into a virtual environment, activate it before using the console command.

Markdown supports headings, bold and italic text, single-level lists, local figures with captions, plain pipe tables, inline math and display math. The first and only top-level heading becomes the title when it opens the file. Unsupported elements such as external Markdown links, footnotes, code blocks and rich table cells produce an error naming the element. Use `--style-map styles.json` to assign custom paragraph styles to roles such as `body`, `heading1` or `caption`.

You can also use `python -m bilingual_word_layout` in place of `word-layout`. The release contains this project's MIT-licensed source. Optional renderers, fonts and dependencies are distributed separately under their own licenses.

## Use a project template

```shell
word-layout build --input paper.md --template templates/journal.dotx --output manuscript.docx
```

Alternatively, pass `--project-dir path/to/project` to look in the project and its `templates/`, `template/` or `模板/` directories. Select a template explicitly when multiple candidates are present. For a prefilled cover or report, put `{{CONTENT}}` in its own body paragraph in a working copy. JSON input can map individual roles to custom template style names. The generator uses a separate output document and refuses an existing destination unless you pass `--force`.

With no template, the `zh` and `en` profiles use A4 and US Letter respectively. Both start with black text and empty headers and footers. The English profile uses 12-point body text, double spacing and a half-inch first-line indent. Use the institution's template for a submission that must satisfy its full requirements.

## Diagnose an existing document

| Question | Command |
| --- | --- |
| What could move this figure or paragraph onto another page? | `word-layout layout paper.docx --json` |
| Which font and color does a paragraph style specify? | `word-layout styles paper.docx --style-id Normal --json` |
| How do I change a heading's color in a copy? | `word-layout styles paper.docx --style-id Heading1 --color 000000 --output headings.docx` |
| Did this header, footer or decorative bullet come from the template? | `word-layout decorations paper.docx --template blank.docx` |
| Which sentences warrant closer editorial review? | `word-layout review paper.docx --json` |
| How can I inspect the rendered pages? | `word-layout render paper.docx --out-dir preview` |

For PDF and PNG rendering, install LibreOffice Writer and `python -m pip install ".[render]"`. On Windows with desktop Word, the source distribution also provides `./scripts/render_word.ps1 -InputDocx paper.docx -OutDir preview`. Page breaks and font availability can vary between rendering engines. Check the application used by the recipient when exact pagination matters.

## Use as a Codex skill

Place the extracted `bilingual-word-layout` directory in `~/.codex/skills` (or the `skills` directory under `CODEX_HOME`). The file `bilingual-word-layout/SKILL.md` should be one level below that directory. Install the dependencies in the Python environment used for this skill. In a new chat, ask:

> Use $bilingual-word-layout to put this bilingual manuscript into the project's blank template. Preserve the page fields, keep equations editable, and check figure pagination.

The single-purpose scripts in `scripts/` still run directly. Use `word-layout --help` or a subcommand's `--help` to inspect its arguments. The original template-editing approach is credited to [AI-Word-Skill](https://github.com/sgsss998/AI-Word-Skill). For test instructions and issue reports, see [Contributing](CONTRIBUTING.md).
