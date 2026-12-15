# Communications Assistant Outlook Add-in

An Outlook Add-in powered by the **Gemini Interactions API (`gemini-4-hydrogen`)** that analyzes incoming emails and helps you draft and refine replies **directly in place**.

## Features

- **Pinnable ("Sticky") Task Pane:** Configured with `<SupportsPinning>true</SupportsPinning>` on both `MessageReadCommandSurface` and `MessageComposeCommandSurface` and wired to `Office.EventType.ItemChanged`. Pin the task pane once in Read mode and once in Compose mode and it stays open and refreshes automatically as you move between emails and drafts. *(Note: Outlook maintains Read and Compose pin states independently by design.)*
- **In-Place Editing in Compose Mode:** When replying, forwarding, or composing a new email, the add-in updates the active draft body (`item.body.setAsync`) and subject (`item.subject.setAsync`) directly in place — preserving quoted email threads below Outlook's reply divider and never opening duplicate draft windows. Includes a persistent **Undo** button to restore the previous body and subject.
- **Read Mode Triage & Quick Reply:** Analyzes Sentiment, Urgency, and Intention in a single structured-output Gemini Interactions API call (`response_format`), with one-click **Quick Reply** and **Reply All** buttons.
- **Conversational Chat Assistant:** Multi-turn chat using native Gemini JSON Schema function calling (`setDraftBody`, `setSubject`) to answer questions about the email or iteratively refine the draft.
- **Flexible Backend Support:** Works directly with the standard Gemini Interactions API (`https://generativelanguage.googleapis.com/v1/interactions` via `x-goog-api-key`), a backend proxy (`proxy_gen_endpoint`, recommended for production), or a custom backend service (`customendpoint_url`).

## Running Locally

### Prerequisites

- **Node.js 24+** and **npm**
- Local trusted HTTPS certificates (`mkcert` or `npx office-addin-dev-certs install`)

### Steps

1. **Install dependencies:**
   ```bash
   cd Outlook/CommsAssist
   npm install
   ```

2. **Configure Gemini (or your proxy/server):**
   - Option A: Open the **Settings** dialog (`⚙`) inside the task pane and enter your Gemini API key (stored locally in `localStorage` for development) or proxy URL.
   - Option B: Edit `src/outlook/resources/config.json` before building (do not commit secrets).

3. **Generate local HTTPS certificates:**
   ```bash
   npm run certs
   # or: npm run certs:office
   ```

4. **Lint, test, and build:**
   ```bash
   npm run build
   npm test
   ```
   The cross-platform build script (`scripts/build.mjs`) inlines `pane.css` and `pane.js` into `dist/public/pane.html` and copies `manifest.xml`, `server.xml`, icons, and `config/config.json` into `dist/`.

5. **Start the local HTTPS server:**
   ```bash
   npm start
   ```
   Serves `dist/public` at `https://localhost:3000`.

6. **Sideload the add-in in Outlook:**
   - **Outlook on the web / New Outlook:** Go to **Apps → Manage your apps → Add-ins → Add a custom add-in → Add from file…** and select `dist/manifest.xml` (or `src/outlook/resources/manifest.xml`).
   - **Classic Outlook Desktop:** Go to **Get Add-ins → My add-ins → Add a custom add-in → Add from file…** and select `dist/manifest.xml`.

7. **Pin the task pane:**
   - Open an email → open **Communications Assistant** → click the **Pin** icon in the top-right corner of the task pane.
   - Start a reply or new email → open **Communications Assistant** → click the **Pin** icon so it stays present for future drafts and replies as well.

![Outlook sample](Images/Chatbot1.png)

![Outlook sample](Images/Chatbot3.png)

![Draft Reply sample](Images/emailDraft.jpeg)

## Deploying to Production

1. **Use a Server-Side Proxy:** Do not embed a production Gemini API key in client-side `config.json`. Set `proxy_gen_endpoint` in `config.json` to a backend endpoint that authenticates users and forwards `/v1/interactions` requests with your server-side `x-goog-api-key`.
2. **Host Static Assets:** Deploy `dist/public` to an HTTPS host (or deploy the included Docker image to Cloud Run).
3. **Update Manifest URLs:** Replace all `https://localhost:3000/` URLs in `manifest.xml` with your production HTTPS URL.
4. **Deploy Manifest:** Upload the updated manifest in the Microsoft 365 admin center (or sideload individually).

### Cloud Run Deployment

```bash
docker build . -t outlookserver
docker run --rm -it -p 8080:3000 outlookserver
curl -sf http://localhost:8080/pane.html | grep -q "Communications Assistant" && echo "OK"
```

```bash
gcloud run deploy outlookserver \
  --source . \
  --region us-central1 \
  --platform managed \
  --description "Outlook Server for Comms Assist" \
  --allow-unauthenticated \
  --execution-environment gen2 \
  --ingress all \
  --port 3000
```

## Note

This project is a sample integration intended as a reference implementation. Review security, authentication, and backend proxy configuration before production rollout.
