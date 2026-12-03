import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import request from 'supertest';
import { afterEach, describe, expect, it } from 'vitest';
import { loadConfig } from '../../src/server/config.js';
import { createApp } from '../../src/server/http/app.js';
import { hostnameOf, readCookie, SESSION_COOKIE } from '../../src/server/http/access.js';
import { startServer } from '../../src/server/start.js';
import { createHarness, type Harness } from './harness.js';

const TOKEN = 'a'.repeat(64);

describe('desktop access guard', () => {
  let h: Harness;
  afterEach(async () => {
    await h.cleanup();
  });

  async function desktopApp() {
    h = await createHarness();
    return createApp({
      service: h.service,
      maxUploadBytes: 1024 * 1024,
      jobTtlMs: 30 * 60_000,
      web: { staticDir: resolve('web'), scriptDir: resolve('dist/browser') },
      desktop: { accessToken: TOKEN },
    });
  }

  it('refuses every request without the session cookie', async () => {
    const app = await desktopApp();
    for (const path of ['/', '/api/config', '/api/rules', '/health', '/js/web/main.js']) {
      const res = await request(app).get(path).set('Host', '127.0.0.1:47615');
      expect(res.status, path).toBe(403);
    }
    expect((await request(app).post('/api/jobs').set('Host', '127.0.0.1')).status).toBe(403);
  });

  it('exchanges the launch secret for an HttpOnly, SameSite=Strict cookie and drops it from the URL', async () => {
    const app = await desktopApp();
    expect((await request(app).get(`/?token=${'b'.repeat(64)}`).set('Host', '127.0.0.1')).status).toBe(403);

    const login = await request(app).get(`/?token=${TOKEN}`).set('Host', '127.0.0.1:47615');
    expect(login.status).toBe(303);
    expect(login.headers.location).toBe('/');
    const setCookie = String(login.headers['set-cookie']);
    expect(setCookie).toContain(`${SESSION_COOKIE}=${TOKEN}`);
    expect(setCookie).toContain('HttpOnly');
    expect(setCookie).toContain('SameSite=Strict');
    expect(setCookie).not.toMatch(/Expires|Max-Age/i);

    const cookie = `${SESSION_COOKIE}=${TOKEN}`;
    expect((await request(app).get('/').set('Host', '127.0.0.1:47615').set('Cookie', cookie)).status).toBe(200);
    const config = await request(app).get('/api/config').set('Host', 'localhost:47615').set('Cookie', cookie);
    expect(config.body.desktop).toBe(true);
  });

  it('refuses foreign Host headers even with the cookie (DNS rebinding)', async () => {
    const app = await desktopApp();
    const res = await request(app).get('/api/config').set('Host', 'evil.example:47615').set('Cookie', `${SESSION_COOKIE}=${TOKEN}`);
    expect(res.status).toBe(403);
  });

  it('parses host names and cookies defensively', () => {
    expect(hostnameOf('127.0.0.1:3000')).toBe('127.0.0.1');
    expect(hostnameOf('LOCALHOST')).toBe('localhost');
    expect(hostnameOf('[::1]:3000')).toBe('::1');
    expect(hostnameOf(undefined)).toBe('');
    expect(readCookie('a=1; debloater_session=xyz; b=2', SESSION_COOKIE)).toBe('xyz');
    expect(readCookie('debloater_session=%E0%A4%A', SESSION_COOKIE)).toBeUndefined();
    expect(readCookie(undefined, SESSION_COOKIE)).toBeUndefined();
  });
});

describe('startServer', () => {
  const config = (port: number) =>
    loadConfig({ PORT: String(port), DATA_DIR: join(tmpdir(), `debloat-start-${process.pid}`) });

  async function busyPort(): Promise<{ port: number; close: () => void }> {
    const blocker = createServer();
    await new Promise<void>((r) => blocker.listen(0, '127.0.0.1', () => r()));
    const address = blocker.address();
    if (typeof address !== 'object' || address === null) throw new Error('no address');
    return { port: address.port, close: () => blocker.close() };
  }

  it('fails on a busy port unless told to fall back to a free one', async () => {
    const busy = await busyPort();
    try {
      await expect(startServer({ config: config(busy.port) })).rejects.toMatchObject({ code: 'EADDRINUSE' });
      const running = await startServer({ config: config(busy.port), fallbackToRandomPort: true });
      expect(running.port).not.toBe(busy.port);
      expect(running.url).toBe(`http://127.0.0.1:${running.port}`);
      const health = await fetch(`${running.url}/health`);
      expect(await health.json()).toEqual({ status: 'ok' });
      await running.stop();
    } finally {
      busy.close();
    }
  });
});

describe('data folder lock', () => {
  it('refuses a second server on the same data folder without touching its files', async () => {
    const dataDir = join(tmpdir(), `debloat-lock-${process.pid}-${Date.now()}`);
    const cfg = (port: number) => loadConfig({ PORT: String(port), DATA_DIR: dataDir });
    const first = await startServer({ config: cfg(1), fallbackToRandomPort: true });
    const { mkdirSync, existsSync, writeFileSync, rmSync } = await import('node:fs');
    const liveJob = join(dataDir, '0f8fad5b-d9cb-469f-a165-70867728950e');
    mkdirSync(liveJob);
    try {
      await expect(startServer({ config: cfg(1), fallbackToRandomPort: true })).rejects.toThrow(/already using/);
      expect(existsSync(liveJob)).toBe(true);
    } finally {
      await first.stop();
    }
    // A lock left by a process that is gone is taken over.
    writeFileSync(join(dataDir, 'server.lock'), '999999999');
    const second = await startServer({ config: cfg(1), fallbackToRandomPort: true });
    expect(existsSync(liveJob)).toBe(false); // now a true leftover, cleaned on startup
    await second.stop();
    expect(existsSync(join(dataDir, 'server.lock'))).toBe(false);
    rmSync(dataDir, { recursive: true, force: true });
  });
});
