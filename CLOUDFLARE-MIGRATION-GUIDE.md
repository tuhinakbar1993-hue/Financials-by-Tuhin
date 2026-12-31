# Financials with Tuhin — Cloudflare Worker migration

This update keeps the existing React/Vite frontend and the existing Express API route implementations. It adds a Cloudflare Worker entry point and changes Gemini key access from `process.env` to the Cloudflare Secret binding.

## Files changed or added

- `server.ts` — keeps all seven existing `/api/*` route implementations; exports an Express app instead of starting a standalone Node server.
- `worker.ts` — Cloudflare Worker entry point using Cloudflare's Express/Node HTTP adapter.
- `wrangler.jsonc` — configures the Worker, Node.js compatibility, and Vite `dist` static assets.
- `cloudflare-env.d.ts` — TypeScript declarations for Cloudflare runtime imports.
- `package.json` — updates local development and deployment commands.
- `.gitignore` — ignores local `.dev.vars` secrets.
- `.dev.vars.example` — example only; never put a real key in this file.

## Before deploying

1. Create a backup branch in GitHub.
2. In `wrangler.jsonc`, change `financials-by-tuhin` to the exact existing Worker name shown in your Cloudflare dashboard. Do not guess this name.
3. In Cloudflare Workers Builds, use:
   - Build command: `npm run build`
   - Deploy command: `npx wrangler deploy`
   - Root directory: the repository root (the folder containing `package.json`).
4. Deploy the updated Worker.
5. In Cloudflare Dashboard, open the Worker → Settings → Variables and Secrets → Add → Secret.
6. Set the secret name to `GEMINI_API_KEY` and paste the real key as its value.
7. Save and redeploy if Cloudflare asks you to.

## Local testing (optional)

Copy `.dev.vars.example` to `.dev.vars`, put your own Gemini key in `.dev.vars`, then run:

```bash
npm run dev
```

Never commit `.dev.vars` or a real API key to GitHub.

## Important

The browser continues to call the existing same-origin `/api/...` endpoints. Static files are served from `dist`; `/api/*` requests are routed through the Worker and Express backend.

The application source and existing seven API route bodies were preserved, but this archive has not been deployed to your Cloudflare account or tested against your live Gemini key. Complete a backup and test deployment before relying on it in production. Add suitable access control and rate limiting before exposing expensive AI endpoints publicly.
