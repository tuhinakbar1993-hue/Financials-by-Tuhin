import { env as cloudflareEnv } from 'cloudflare:workers';
import { httpServerHandler } from 'cloudflare:node';
import { createApp } from './server';

// Keep the existing Express API routes and read the Gemini key from a
// Cloudflare Worker Secret. The key is never sent to the browser.
const app = createApp(cloudflareEnv as unknown as { GEMINI_API_KEY?: string });

// Cloudflare's Node.js compatibility adapter exposes Express through Workers.
app.listen(3000);

export default httpServerHandler({ port: 3000 });
