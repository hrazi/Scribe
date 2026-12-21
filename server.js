import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { CryptoProvider, InteractionRequiredAuthError, PublicClientApplication } from '@azure/msal-node';
import { AppError, withWorkIQ } from './workiq.js';

const port = Number(process.env.PORT || 12798);
const origin = `http://localhost:${port}`;
const redirectUri = `${origin}/callback`;
const scopes = ['fdcc1f02-fc51-4226-8753-f668596af7f7/WorkIQAgent.Ask'];
const auth = {
  clientId: process.env.WORKIQ_CLIENT_ID || 'ba081686-5d24-4bc6-a0d6-d034ecffed87',
  authority: 'https://login.microsoftonline.com/organizations'
};
const sessions = new Map();
const cookieName = `transcript_${port}`;
const html = await readFile(new URL('./index.html', import.meta.url), 'utf8');

function sessionCookie(res, session) {
  const key = crypto.randomUUID();
  if (session) sessions.set(key, session);
  res.setHeader('Set-Cookie', `${cookieName}=${key}; HttpOnly; SameSite=Lax; Path=/; Max-Age=${session ? 28800 : 0}`);
}

setInterval(() => {
  for (const [key, session] of sessions) {
    if (session.expires < Date.now()) {
      session.live?.abort();
      sessions.delete(key);
    }
  }
}, 60000).unref();

async function login(res) {
  const { verifier, challenge } = await new CryptoProvider().generatePkceCodes();
  const state = crypto.randomUUID();
  const msal = new PublicClientApplication({ auth });
  const location = await msal.getAuthCodeUrl({
    redirectUri, scopes, state, codeChallenge: challenge, codeChallengeMethod: 'S256', prompt: 'select_account'
  });
  sessionCookie(res, { msal, verifier, state, expires: Date.now() + 600000 });
  res.writeHead(303, { location }).end();
}

async function callback(res, key, pending, params) {
  if (!pending?.state || params.get('state') !== pending.state || pending.expires <= Date.now())
    throw new AppError('Invalid or expired sign-in. Return to the app and try again.', 400);
  sessions.delete(key);
  const { msal, verifier } = pending;
  const code = params.get('code');
  if (!code) throw new AppError('Sign-in was not completed. Return to the app and try again.', 401);
  const result = await msal.acquireTokenByCode({ code, codeVerifier: verifier, redirectUri, scopes });
  if (!result?.account) throw new AppError('No Microsoft account was returned.', 401);
  sessionCookie(res, { msal, account: result.account, expires: Date.now() + 28800000 });
  res.writeHead(303, { location: '/' }).end();
}

async function body(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > 32768) throw new AppError('Request too large.', 413);
    chunks.push(chunk);
  }
  try { return JSON.parse(Buffer.concat(chunks).toString()); }
  catch (error) { throw new AppError('Invalid JSON.', 400, { cause: error }); }
}

function json(res, data, status = 200) {
  res.writeHead(status, { 'Content-Type': 'application/json' }).end(JSON.stringify(data));
}

async function api(req, res, path, session, key) {
  if (req.headers.origin !== origin || req.headers['content-type'] !== 'application/json')
    throw new AppError('Open this app from its local address.', 403);
  if (path === '/api/logout') {
    session?.live?.abort();
    sessions.delete(key);
    sessionCookie(res, null);
    return json(res, {});
  }
  if (!session?.account || session.expires <= Date.now()) throw new AppError('Sign in to WorkIQ first.', 401);
  const input = await body(req);
  const getToken = async () => {
    try {
      const result = await session.msal.acquireTokenSilent({ account: session.account, scopes });
      return result.accessToken;
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError)) throw error;
      throw new AppError('Sign in again to access WorkIQ.', 401);
    }
  };
  if (path === '/api/stop') {
    session.live?.abort();
    return json(res, {});
  }
  if (path === '/api/live') {
    if (session.live) throw new AppError('Stop the active stream first.', 409);
    if (input.confirmed !== true) throw new AppError('Confirm the live subscription first.', 400);
    const controller = new AbortController();
    session.live = controller;
    res.on('close', () => controller.abort());
    res.writeHead(200, { 'Content-Type': 'application/x-ndjson' });
    const send = event => res.write(JSON.stringify(event) + '\n');
    send({ type: 'status', message: 'Connecting to WorkIQ...' });
    try {
      await withWorkIQ(getToken, meetings => meetings.live(input.url, controller.signal, send));
    } catch (error) {
      if (!(controller.signal.aborted && error.name === 'AbortError')) throw error;
    } finally {
      delete session.live;
    }
    return res.end(JSON.stringify({ type: 'done', stopped: controller.signal.aborted }) + '\n');
  }
  const handlers = {
    '/api/calendar': meetings => meetings.calendar(input.start, input.end),
    '/api/archive': meetings => meetings.archive(input.url),
    '/api/download': meetings => meetings.download(input.meetingId, input.transcriptId)
  };
  if (!handlers[path]) throw new AppError('Not found.', 404);
  json(res, await withWorkIQ(getToken, handlers[path]));
}

const server = createServer(async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  res.setHeader('Referrer-Policy', 'no-referrer');
  res.setHeader('X-Content-Type-Options', 'nosniff');
  const nonce = crypto.randomUUID();
  res.setHeader('Content-Security-Policy', `default-src 'none'; script-src 'nonce-${nonce}'; style-src 'unsafe-inline'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'`);
  try {
    if (req.headers.host !== `localhost:${port}`) throw new AppError(`Use ${origin}`, 403);
    const { pathname, searchParams } = new URL(req.url, origin);
    const key = req.headers.cookie?.split('; ').find(c => c.startsWith(`${cookieName}=`))?.split('=')[1];
    const session = sessions.get(key);
    if (req.method === 'POST') return await api(req, res, pathname, session, key);
    if (req.method !== 'GET') throw new AppError('Unsupported method.', 405);
    if (pathname === '/') {
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' }).end(html.replaceAll('<script>', `<script nonce="${nonce}">`));
    } else if (pathname === '/api/session') {
      json(res, { name: session?.account && session.expires > Date.now() ? session.account.name || session.account.username : null });
    } else if (pathname === '/login') {
      if (session?.live) throw new AppError('Stop the active stream before signing in.', 409);
      sessions.delete(key);
      await login(res);
    } else if (pathname === '/callback') {
      await callback(res, key, session, searchParams);
    } else throw new AppError('Not found.', 404);
  } catch (error) {
    const message = error instanceof AppError ? error.message : 'Request failed. Check Microsoft sign-in and WorkIQ consent.';
    if (res.destroyed) {
      if (error instanceof AppError) console.warn(message);
    } else if (res.headersSent) {
      res.end(JSON.stringify({ type: 'error', message }) + '\n');
    } else json(res, { error: message }, error.status || 500);
  }
});

server.listen(port, '127.0.0.1', () => console.log(`Teams transcript reader: ${origin}`));
function shutdown() {
  for (const session of sessions.values()) session.live?.abort();
  server.close();
}
process.on('SIGTERM', shutdown);
process.on('SIGINT', shutdown);
