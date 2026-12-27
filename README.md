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
the result can be checked as it will actually print. A page template, a stylesheet and the PT fonts
ship with the skill, so page size, margins, breaks and repeating table headers are already settled.

*Requires Bash, google-chrome-stable and poppler-utils.*

### [`ct-xlsx`](skills/ct-xlsx)

Read, create and update Excel workbooks (`.xlsx`, `.xlsm`) and read CSV with openpyxl. There is no
bundled script: the agent writes a short one for each task. The skill tells it how to get real dates
and numbers, keep leading zeros, and update the totals, filters, rules and charts when rows move. If
openpyxl is missing, it stops with an error instead of looking for a workaround.

*Requires Python 3 with openpyxl 3.1.*

## License

[MIT](LICENSE)
