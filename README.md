# Agent Skills

A collection of skills in the [Agent Skills](https://agentskills.io) format.

## Installation

The skills are agent-agnostic and work with any client that supports the format. Most agents
discover them in `.agents/skills`, so a single skill can be installed without cloning the
repository:

```bash
mkdir -p .agents/skills \
  && curl -sL https://github.com/Chi-teck/agent-skills/archive/1.x.tar.gz \
  | tar -xz -C .agents/skills --strip-components=2 agent-skills-1.x/skills/<skill-name>
```

Replace `<skill-name>` with the skill you want. If your agent reads skills from another location,
point `-C` at that directory instead.

## Skills

### [`ct-pdf`](skills/ct-pdf)

Render a PDF locally with headless Chrome — from a local HTML file, or from a description, in which
case the document is written first. `--preview` rasterises the finished PDF to one PNG per page, so
the result can be checked as it will actually print; page size, margins, breaks and repeating table
headers come from `@page` and print CSS, and both the rules for those and a base stylesheet to start
from ship with the skill.

*Requires Bash, google-chrome-stable and poppler-utils.*

### [`ct-xlsx`](skills/ct-xlsx)

Read, create and update Excel workbooks (`.xlsx`, `.xlsm`) and CSV with openpyxl. Sniffs semicolon
delimiters, decodes legacy encodings on request (`--encoding cp1251`), and turns decimal commas into
real numbers. ISO dates by default; `$`, `€`, `₽` and raw Excel formats per column.

*Requires Bash and Python 3.11+ with the `venv` module. Run `scripts/setup.sh` once after
installing — it needs network access to fetch the pinned openpyxl.*

## License

[MIT](LICENSE)
