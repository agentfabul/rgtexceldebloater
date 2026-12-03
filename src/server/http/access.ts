import { createHash, timingSafeEqual } from 'node:crypto';
import type { RequestHandler } from 'express';

/**
 * Access guard for the desktop app's local server.
 *
 * Binding to 127.0.0.1 keeps the network out, but not other programs on the PC or a web
 * page using DNS rebinding. So the server only answers:
 *  - requests whose Host is 127.0.0.1 / localhost (defeats DNS rebinding), and
 *  - that carry the per-launch session cookie. The desktop window gets it by opening
 *    `/?token=<secret>` once; the secret is random per launch and known only to the app.
 */
export const SESSION_COOKIE = 'debloater_session';
const LOCAL_HOSTNAMES = new Set(['127.0.0.1', 'localhost']);

export function hostnameOf(hostHeader: string | undefined): string {
  if (!hostHeader) return '';
  const v6 = /^\[([^\]]+)\](?::\d+)?$/.exec(hostHeader);
  if (v6) return (v6[1] ?? '').toLowerCase();
  return (hostHeader.split(':')[0] ?? '').toLowerCase();
}

export function readCookie(header: string | undefined, name: string): string | undefined {
  for (const part of (header ?? '').split(';')) {
    const eq = part.indexOf('=');
    if (eq > 0 && part.slice(0, eq).trim() === name) {
      try {
        return decodeURIComponent(part.slice(eq + 1).trim());
      } catch {
        return undefined;
      }
    }
  }
  return undefined;
}

/** Constant-time comparison of two secrets of any length. */
function sameSecret(a: string, b: string): boolean {
  const digest = (s: string) => createHash('sha256').update(s).digest();
  return timingSafeEqual(digest(a), digest(b));
}

export function localAccessGuard(token: string): RequestHandler {
  if (token.length < 32) throw new Error('The access token must be at least 32 characters.');
  return (req, res, next) => {
    if (!LOCAL_HOSTNAMES.has(hostnameOf(req.headers.host))) {
      res.status(403).type('text/plain').send('Forbidden');
      return;
    }
    const supplied = req.query.token;
    if (req.method === 'GET' && req.path === '/' && typeof supplied === 'string') {
      if (!sameSecret(supplied, token)) {
        res.status(403).type('text/plain').send('Forbidden');
        return;
      }
      // Session cookie (no expiry): gone when the app quits; the next launch gets a new secret.
      res.cookie(SESSION_COOKIE, token, { httpOnly: true, sameSite: 'strict', path: '/' });
      res.redirect(303, '/'); // drops the secret from the address
      return;
    }
    const cookie = readCookie(req.headers.cookie, SESSION_COOKIE);
    if (cookie !== undefined && sameSecret(cookie, token)) {
      next();
      return;
    }
    res.status(403).type('text/plain').send('Open Excel Debloater from its desktop shortcut.');
  };
}
