# m365-files-mcp

MCP for **Word / Excel / PowerPoint / PDF / VBA** + **Microsoft Graph** (OneDrive/SharePoint).

Skill: `~/.cursor/skills/m365-files/` · Config: `~/.cursor/mcp.json`

**Current: v3.0 (Phase 3)**

## This machine (already wired)

| Setting | Value |
|---------|--------|
| Entra app | `m365-files-mcp` |
| Client ID | `38d48da6-b71b-4b40-b83b-cbfa770d6e02` |
| Tenant | `b1c4d121-da81-4bbf-bd3d-2e3e7cac9716` (Aon Intelligence) |
| Auth mode | **delegated** (device code) |

**Reload MCP:** Cursor → Settings → MCP → refresh/restart `m365-files` (or restart Cursor).

**Login once:**

```bash
cd ~/Projects/m365-files-mcp && npm run login
```

Or in Agent chat after MCP reload: call `graph_login` and complete the device code in the browser.

App-only is **not** enabled (needs client secret + admin consent for application permissions). Stay on delegated unless your admin provides a secret.

## Tools

Phase 1–2 plus Phase 3:

- `office_read_pptx` / `office_create_pptx`
- `office_add_chart` (chart intent → `_charts` sheet)
- `graph_upload`

## Develop

```bash
npm install && npm run fixtures && npm test && npm run login
```
