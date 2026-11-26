# SheetAI

An Excel add-in with a chat panel (similar to Claude for Excel). Pick a provider, paste an API key, pick a model, and start working.

**Supported providers** (all pay-as-you-go):
OpenRouter, OpenAI, Anthropic (Claude), Google Gemini, DeepSeek, xAI (Grok), Mistral, Groq, Qwen, Kimi (Moonshot). There is also **Custom** for any other OpenAI-compatible endpoint, for example a local Ollama at `http://localhost:11434/v1`.

> Easiest option: **OpenRouter**. One key gives access to almost every model (Claude, GPT, Gemini, DeepSeek, Llama, and more). Its model list only shows models that support tool calling.

Click the **model chip** in the header to search and switch models, and to set **Effort** (Default / Low / Medium / High) for reasoning models. If a model does not support effort, the request is sent again without it. The **⚙ button** opens API settings (provider, base URL, API key).

## Tools the AI can use

| Group | Tools |
|---|---|
| Workbook & sheets | `create_workbook`, `get_workbook_info`, `list_sheets`, `create_sheet`, `delete_sheet`*, `rename_sheet`, `copy_sheet` |
| Read & write | `read_cell`, `read_range`, `write_cell`, `write_range`, `write_formula`, `clear_range`, `insert_rows_columns`, `delete_rows_columns`*, `sort_range`, `find_text` |
| Formatting | `format_font`, `format_fill`, `format_border`, `format_alignment`, `format_number`, `format_size`, `freeze_panes` |
| Objects | `create_table`, `create_chart`, `create_pivot_table` |
| Scripts (optional) | `execute_office_js`* |

\* Asks for approval first with **Allow / Deny** buttons in the panel.

The **Undo** button restores cell contents changed by `write_*`, `clear_range` and `sort_range`. Formatting is not undone. After a sheet or rows/columns are deleted, inserted or renamed, the undo history is cleared because cell positions have shifted.

`create_pivot_table` groups and totals data (for example per funding source and unit) with a native Excel PivotTable. The AI only reads the header row, so the data itself never goes to the model, which keeps token use low.

`create_workbook` opens an empty workbook in a new window, but the AI keeps working in the workbook where the panel is open.

**Office.js scripts (off by default).** Turn on *Let the AI run Office.js scripts* in **⚙ API settings** to let the AI write and run its own Office.js code, like Claude for Excel does. One script can do what would take many tool calls (bulk formatting, conditional formatting, loops), which saves steps and tokens. Every script is shown in the panel and runs only after you click **Allow**. **Always allow** skips the question for the rest of the current chat only; it resets on **New chat** or when the panel is reopened, and is never saved. Scripts that run this way still appear in the chat with a *Show code* link and an **Ask again** button. Scripts run with the same access as the add-in, including your stored API key, so only approve code you understand. Undo does not cover script changes.

## Develop (on your own computer)

This is only for working on SheetAI itself. People who just want to use it should get the installer described in the next section.

```powershell
npm install
```

```powershell
npm start
```

`npm start` registers the add-in with Excel, installs a localhost HTTPS certificate (Windows asks to confirm once), then runs the server at `https://localhost:3000`. Keep that terminal window open.

Open any Excel file (if Excel is already open, close it and open it again), click **Home → SheetAI**, open **⚙ API settings** to enter the provider and API key, then pick a model from the model chip.

To stop: press **Ctrl+C** in that terminal. To remove the add-in from Excel:

```powershell
npm stop
```

**Excel on the web:** run `npm run dev-server`, then in Excel on the web open **Home → Add-ins → More Add-ins → Upload My Add-in** and choose `manifest.xml`.

## Share with other people

Other people should not need Node, a terminal or `npm start`. SheetAI is only static files (HTML, JS and icons) and talks to the AI provider straight from Excel, so it can be hosted on GitHub Pages from this repo's root.

1. Enable GitHub Pages: repo **Settings → Pages → Source "Deploy from a branch" → Branch `main`, folder `/ (root)` → Save**. Wait 1–3 minutes.
2. Check that `https://<user>.github.io/<repo>/taskpane.html` opens in a browser (use the repo name exactly as it appears in the URL).
3. Build the installer for that address (no trailing slash):

   ```powershell
   npm run build -- https://<user>.github.io/<repo>
   ```

4. Share `dist/install` (zip it, or attach it to a GitHub Release). Users unzip it, double-click **install.cmd** and restart Excel. **uninstall.cmd** removes it again. No admin rights are needed.

Updates: commit and `git push`. GitHub Pages updates automatically, and users get the new version the next time they open the panel. Rebuild and reshare the installer only if `manifest.xml` changes (for example icons changed; also bump the `?v=` number in icon URLs).

- **Excel on the web or Mac:** users choose `manifest.xml` under **Home → Add-ins → More Add-ins → Upload My Add-in**.
- **Organisations on Microsoft 365:** an admin can push SheetAI to everyone in **Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps** with the same `manifest.xml`. Then nobody needs the installer.
- `install.cmd` uses Office's per-user add-in registration. Some company PCs block it by policy; in that case use the admin route above.

## Notes

- The API key is stored in the add-in panel's local storage (localStorage) on this computer and is only sent to the provider you choose.
- Use a model that supports **tool / function calling**. Models without it can only chat and cannot read or change cells.
- Undo only covers cells the AI changed while the panel is open. Ctrl+Z in Excel does not undo changes made by the add-in.
- Check the manifest: `npm run validate`.
