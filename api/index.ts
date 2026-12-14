import type { IncomingMessage, ServerResponse } from 'node:http';
import app from '../src/server/app.ts';

export default function handler(
  req: IncomingMessage & { url?: string; query?: Record<string, string | string[]> },
  res: ServerResponse
) {
  if (req.url && req.url.startsWith('/api/index')) {
    const parsedUrl = new URL(req.url, 'http://localhost');
    const route = parsedUrl.searchParams.get('__route');
    if (route !== null) {
      parsedUrl.searchParams.delete('__route');
      const remaining = parsedUrl.searchParams.toString();
      req.url = `/api/${route}${remaining ? `?${remaining}` : ''}`;
    }
  }
  return app(req as unknown as Parameters<typeof app>[0], res as unknown as Parameters<typeof app>[1]);
}
