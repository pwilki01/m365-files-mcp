# m365-files-mcp

MCP server for **Word / Excel / PowerPoint / PDF / VBA** and **Microsoft Graph** (OneDrive / SharePoint).

## Features

- Read and write Office documents locally (docx, xlsx, pptx, pdf)
- Extract and analyze VBA macros
- Microsoft Graph: search, list folders, read/upload files, Excel workbook ranges
- Auth: delegated device-code login (default) or app-only client credentials

## Requirements

- Node.js 18+
- An Entra ID (Azure AD) app registration with Microsoft Graph permissions

## Setup

### 1. Entra app registration

1. In [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations** → **New registration**
2. Name it (e.g. `m365-files-mcp`)
3. Supported account types: single tenant or multitenant, as needed
4. Redirect URI: leave blank for device-code flow (public client)
5. Under **Authentication**, enable **Allow public client flows**
6. Under **API permissions**, add delegated Microsoft Graph permissions, for example:
   - `User.Read`
   - `Files.Read` / `Files.Read.All`
   - `Files.ReadWrite` / `Files.ReadWrite.All`
   - `Sites.Read.All`
   - Optional extras via `M365_EXTRA_SCOPES`, for example `Mail.Read` and `Chat.Read`
7. Grant admin consent if your tenant requires it
8. Copy the **Application (client) ID**

For app-only auth, create a client secret and grant **application** permissions instead; set `M365_AUTH_MODE=app-only` and `M365_TENANT_ID` to your directory GUID.

### 2. Configure Cursor MCP

Add to `~/.cursor/mcp.json` (do not commit this file):

```json
{
  "mcpServers": {
    "m365-files": {
      "command": "node",
      "args": ["/absolute/path/to/m365-files-mcp/dist/src/index.js"],
      "env": {
        "M365_CLIENT_ID": "your-application-client-id",
        "M365_TENANT_ID": "common"
      }
    }
  }
}
```

Optional env vars:

| Variable | Purpose |
|----------|---------|
| `M365_CLIENT_SECRET` | App-only client secret |
| `M365_AUTH_MODE` | `delegated` (default) or `app-only` |
| `M365_FILES_CONFIG_DIR` | Where token cache is stored (default: `~/.config/m365-files-mcp`) |
| `M365_EXTRA_SCOPES` | Extra delegated Graph scopes, space or comma separated (for example `Mail.Read Chat.Read`). Sign in again after changing this. |

Tokens are cached under `~/.config/m365-files-mcp/` (outside this repo). The directory is mode `0700` and `token-cache.json` is mode `0600`. `microsoft_graph` sends the access token only to `https://graph.microsoft.com`. `M365_EXTRA_SCOPES` is opt-in: the default login still requests only the file scopes above.

### Write confirmation

Any tool that **creates, edits, uploads, or deletes** requires `confirm: true` after you explicitly approve. Without it, the tool returns an error and the agent must ask you first.

Applies to: local `office_create_*` / `office_write_*` / `office_fill_*` / `office_add_chart`, `graph_upload`, `graph_excel_update_range`, `graph_excel_create_session` when `persistChanges=true`, and `microsoft_graph` / `microsoft_graph_batch` for POST/PUT/PATCH/DELETE.

### 3. Build and login

```bash
npm install
npm run build
npm run login
```

Or call `graph_login` from the MCP client and complete the device-code prompt in the browser.

## Develop

```bash
npm install
npm run fixtures
npm test
```

## License

MIT
