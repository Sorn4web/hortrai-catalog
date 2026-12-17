# หอไตรการพิมพ์ Workspace Rule

This Antigravity workspace manages billing documents and the live GitHub Pages price catalog for **หอไตรการพิมพ์**.

- Always load and follow the global `hortrai-billing` skill at `/Users/sorn/.agents/skills/hortrai-billing/SKILL.md`.
- Source billing folder on this Mac: `/Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร`.
- After creating or editing any delivery note (`ใบส่งของ`) or billing note (`ใบวางบิล`), run:
  ```bash
  python3 scripts/sync_catalog.py --push
  ```
  so the Gemini skill catalog, offline HTML, and live GitHub Pages site (`https://sorn4web.github.io/hortrai-catalog/`) stay up to date automatically.
