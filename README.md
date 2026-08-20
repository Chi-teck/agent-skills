# Agent Skills

A collection of public skills in the [Agent Skills](https://agentskills.io/home) format.

## Installation

The skills are agent-agnostic and work with any client that supports the format. Most
agents discover them in `.agents/skills`, so a single skill can be installed without
cloning the repository:

```bash
mkdir -p .agents/skills && curl -sL https://github.com/Chi-teck/agent-skills/archive/1.x.tar.gz \
  | tar -xz -C .agents/skills --strip-components=2 agent-skills-1.x/skills/<skill-name>
```

Replace `<skill-name>` with the skill you want. If your agent reads skills from another
location, point `-C` at that directory instead — see the
[client showcase](https://agentskills.io/clients) for the supported agents.

## Skills

| Skill | What it does | Dependencies |
|---|---|---|
| [`ct-xlsx`](skills/ct-xlsx) | Read, create and update Excel workbooks (`.xlsx`, `.xlsm`) and CSV with openpyxl. Handles 1C / Russian Excel exports (cp1251, semicolons, decimal commas) and defaults to Russian office formatting. | Bash, Python 3.11+ |

## License

[MIT](LICENSE)
