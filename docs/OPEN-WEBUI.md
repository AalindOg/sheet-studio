# Live generation in Sheet Studio

The add-in sends only the text entered in its prompt box. It does not attach a workbook, read cells for the model, or give the model access to tools. Model output is untrusted; the task pane validates it before applying supported operations to Excel. Use non-sensitive prompts: a provider may log requests, and an Open WebUI base model may run remotely.

## 1. Choose a text-only Open WebUI model

If you only want the Excel add-in, use the ID of a plain chat model your Open WebUI account already has access to. Studio sends the system prompt from [`open-webui/prompt.txt`](../open-webui/prompt.txt) on every request.

To use the same prompt directly in the Open WebUI chat interface:

1. Open **Workspace → Models → + New Model** with your existing account. Choose a text chat base model and name the new model **Sheet Studio** (for example, ID `sheet-studio`). Keep its visibility private.
2. Copy the **entire contents** of `open-webui/prompt.txt` into **System Prompt**. Save. Start a new chat, pick **Sheet Studio**, and ask for a simple sales dashboard. The reply should be OpenUI Lang, starting with `root = Dashboard(...)`.
3. For the Studio server, prefer the plain base model's ID so the system prompt is not injected twice. If you instead route Studio through a custom model, use a dedicated text-only preset with its **System Prompt** empty. Don't attach knowledge, files, skills, tools, filters or actions; turn off built-in tools, web search, memory, code interpreter, machine access and file uploads for that preset. Keep streaming enabled and use a plain chat connection, not a Function/Pipe, pipeline, agent, or arena router. Do not route through an instance with global filters or other middleware that can add tools, files or private context. Studio can control what it sends, not what a provider is configured to do with it.

Do not change global permissions, endpoint restrictions or authentication on the existing Open WebUI instance for this integration. Use an API key from an account **already permitted** to use API keys and the selected model. Where allowed, **Settings → Profile → API Keys → Show → Create new secret key** is the key UI; do not regenerate a key already used by another client. If the account cannot access the exact `/api/chat/completions` route with an approved key, leave Open WebUI generation off and use the explicit local Ollama option or built-in examples. An unauthenticated `401` from Open WebUI is expected.

## 2. Start an owner-only Studio instance

Use Node.js 22+ (and a Node release supported by the project's Vite version). Build the task pane with `npm ci` and `npm run build`. Run Studio on loopback behind HTTPS if loading it in Excel. `APP_ORIGIN` is the exact HTTPS origin reachable from Excel, not the Node bind address or the provider URL. For a localhost TLS proxy, Excel must trust its certificate and run on the same machine as the proxy. Use a separate private host or private network for live use; never point the public demo at this process.

Save the following in a new owner-only file outside the repo (mode `0600` on Unix):

```dotenv
HOST=127.0.0.1
PORT=4173
APP_ORIGIN=https://studio.example.com
STUDIO_MODE=private
STUDIO_PROVIDER=open-webui
STUDIO_KEY=
OPEN_WEBUI_BASE_URL=http://127.0.0.1:8877
OPEN_WEBUI_MODEL=
OPEN_WEBUI_API_KEY=
```

- Fill `STUDIO_KEY` with a **new, separate** owner key (`openssl rand -hex 32` generates one; copy it directly into your private file). Never reuse the Open WebUI key. Only the Studio key goes in Excel's **Studio access key** field.
- Fill `OPEN_WEBUI_MODEL` with the exact model ID and `OPEN_WEBUI_API_KEY` with the approved provider key. The base URL is an origin, not a path: Studio always calls `/api/chat/completions`. It allows HTTP to loopback only; configure HTTPS for a remote Open WebUI origin.
- Never put either key in Vite variables, `dist/`, the manifest, URLs, or logs. The TLS reverse proxy should pass the `x-studio-key` header, not log it, and disable buffering/compression for `/api/generate`. Do not add `X-Frame-Options: DENY` or `SAMEORIGIN` at the proxy; Excel on the web frames the task pane.

```bash
node --env-file=/absolute/path/to/studio-private.env server.mjs
curl -fsS http://127.0.0.1:4173/api/status
```

`"enabled":true` means Studio was configured, **not** that the upstream key/model is valid. To test the actual connection, download `/manifest.xml` from your configured origin, then in Excel for the web use **Home → Add-ins → More Settings → Upload My Add-in** if your account supports sideloading. Open **Home → OpenUI → Open Studio**, enter the Studio key, and submit a small non-sensitive prompt. For desktop Excel, use [Microsoft's desktop sideload instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing). For offline manifest generation use `node manifest.mjs https://studio.example.com > manifest.xml`. Without `APP_ORIGIN` the HTTP manifest route intentionally returns `503` instead of guessing from proxy/client headers.

For an Ollama model *behind* Open WebUI, `OPEN_WEBUI_OLLAMA=1` passes the Ollama-specific non-thinking option through Open WebUI. Leave it unset for OpenAI-compatible connections. Small models may still emit invalid syntax; the sheet renderer reports the error instead of executing unknown output.

## Explicit local Ollama option

In the private file, replace `STUDIO_PROVIDER=open-webui` with the following and remove the `OPEN_WEBUI_*` settings. Keep the separate `STUDIO_KEY` and private origin. Use an existing, locally installed model, not a cloud-backed model alias. No Open WebUI key is needed or sent for this option.

```dotenv
STUDIO_PROVIDER=ollama
OLLAMA_BASE_URL=http://127.0.0.1:11434
OLLAMA_MODEL=qwen3.5:0.8b
```

Studio connects only to a loopback Ollama origin, at `/api/chat`. The small model above can return invalid OpenUI Lang; successful streaming does not guarantee a valid worksheet. There is no automatic provider fallback or canned live response.

## Public demo and API behavior

Start a **separate** demo process with `STUDIO_MODE=preview` and its own `APP_ORIGIN`; omit all credentials and provider settings. Preview mode denies generation even if provider settings leak into its environment. It can still serve the task pane, which contains examples and a paste-your-own OpenUI Lang flow. Without an explicitly configured provider and owner key, generation is off by default.

- `GET /api/status` reports the provider type, mode and whether live generation is configured. It does not contact the provider or return its model ID, URL, or secrets.
- `POST /api/generate` accepts only `application/json` with `{"prompt":"..."}` and **one** owner header: `x-studio-key` or a bearer authorization header. `401` means Studio did not accept the owner key; `503` means live generation is off; `429` means one generation is already active. Malformed requests and oversized prompts are rejected before contacting the provider.
- Limits: one request in flight per Studio process, 24 KiB request body, 4 KiB prompt, 2,048 requested generation tokens, 32 KiB model text, and a 120-second end-to-end deadline (10 seconds to upload the prompt). The server also bounds upstream framing and cancels the provider request on disconnect. A provider error before streaming is a generic `502` or `504`; after streaming starts, a failed stream closes without adding any error text to the model output. In Excel, previously completed writes may remain on the new worksheet.
