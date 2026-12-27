// Vercel runs this before it serves anything, so every file on the releases site needs the password.
// The password is RELEASES_PASSWORD in the Vercel project's environment variables. It is never in this repository.
import { next } from '@vercel/functions/middleware';
import { PRODUCTS } from './release/apps.mjs';
import { page } from './release/page.mjs';

export const config = { runtime: 'nodejs' };

const COOKIE = '__Host-releases';
const SIGNED_IN_FOR_MS = 7 * 24 * 60 * 60 * 1000;
const MIN_LENGTH = 12;
// The scripts that ask for the password have to be reachable without it. They hold nothing private.
const OPEN_PATHS = PRODUCTS.map(product => `/${product.script}`);

const encoder = new TextEncoder();

async function sign(password, text) {
  const key = await crypto.subtle.importKey('raw', encoder.encode(password), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const bytes = new Uint8Array(await crypto.subtle.sign('HMAC', key, encoder.encode(text)));
  return Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
}

/** Compares signatures of the two values, so the time it takes says nothing about the password. */
async function matches(password, given, expected) {
  return await sign(password, `compare ${given}`) === await sign(password, `compare ${expected}`);
}

function basicPassword(header) {
  try {
    const bytes = Uint8Array.from(atob(header.replace(/^Basic /i, '')), c => c.charCodeAt(0));
    const text = new TextDecoder().decode(bytes);
    return text.slice(text.indexOf(':') + 1);
  } catch {
    return '';
  }
}

async function isSignedIn(request, password) {
  const header = request.headers.get('authorization');
  if (header) {
    return matches(password, basicPassword(header), password);
  }
  const cookie = (request.headers.get('cookie') || '').split(/; */).find(c => c.startsWith(`${COOKIE}=`));
  const [expires, signature] = (cookie || '').slice(COOKIE.length + 1).split('.');
  return Number(expires) > Date.now() && !!signature && matches(password, signature, await sign(password, `signed in until ${expires}`));
}

const respond = (status, body, headers = {}) => new Response(body, {
  status,
  headers: { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store', 'X-Frame-Options': 'DENY', 'Referrer-Policy': 'same-origin', ...headers }
});

const redirectHome = cookie => respond(303, null, { Location: '/', 'Set-Cookie': `${COOKIE}=${cookie}; Path=/; Secure; HttpOnly; SameSite=Lax` });

const signInPage = wrong => page('Support Hub releases', `<h1>Support Hub releases</h1>
<form method="post" action="/sign-in">
<label for="password">Password</label>
<input id="password" name="password" type="password" autocomplete="current-password" required autofocus${wrong ? ' aria-invalid="true" aria-describedby="wrong"' : ''}>
${wrong ? '<p class="bad" id="wrong" role="alert">That password isn’t right. Try again.</p>' : ''}
<button class="button">Sign in</button>
</form>`);

export default async function middleware(request) {
  const { pathname } = new URL(request.url);
  if (OPEN_PATHS.includes(pathname)) {
    return next();
  }

  const password = process.env.RELEASES_PASSWORD || '';
  if (password.length < MIN_LENGTH) {
    return respond(503, page('Support Hub releases', `<h1>Not set up yet</h1>
<p>Add an environment variable called RELEASES_PASSWORD to the Vercel project, with a password of at least ${MIN_LENGTH} characters. Then redeploy.</p>`));
  }

  if (pathname === '/sign-in' && request.method === 'POST') {
    const given = new URLSearchParams(await request.text()).get('password') || '';
    if (!await matches(password, given, password)) {
      // Slows down guessing.
      await new Promise(resolve => setTimeout(resolve, 1000));
      return respond(401, signInPage(true));
    }
    const expires = Date.now() + SIGNED_IN_FOR_MS;
    return redirectHome(`${expires}.${await sign(password, `signed in until ${expires}`)}; Max-Age=${SIGNED_IN_FOR_MS / 1000}`);
  }
  if (pathname === '/sign-out') {
    return redirectHome('; Max-Age=0');
  }
  return await isSignedIn(request, password) ? next() : respond(401, signInPage(false));
}
