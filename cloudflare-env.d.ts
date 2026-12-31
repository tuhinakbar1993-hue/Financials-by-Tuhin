declare module 'cloudflare:workers' {
  export const env: {
    GEMINI_API_KEY?: string;
  };
}

declare module 'cloudflare:node' {
  export function httpServerHandler(options: { port: number }): any;
}
