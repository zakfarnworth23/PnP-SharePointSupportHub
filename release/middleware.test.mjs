import assert from 'node:assert/strict';
import { beforeEach, test } from 'node:test';
import middleware from '../middleware.js';

const PASSWORD = 'a long pässword: yes';
const ask = (path, init) => middleware(new Request(`https://releases.test${path}`, init));
const allowed = response => response.headers.get('x-middleware-next') === '1';
const basic = password => ({ headers: { Authorization: `Basic ${Buffer.from(`releases:${password}`).toString('base64')}` } });
const signIn = password => ask('/sign-in', { method: 'POST', body: new URLSearchParams({ password }) });

beforeEach(() => { process.env.RELEASES_PASSWORD = PASSWORD; });

test('only the install scripts are open', async () => {
  assert(allowed(await ask('/install.ps1')));
  assert(allowed(await ask('/knowledge-base.ps1')));
  assert(allowed(await ask('/intranet-cards.ps1')));
  for (const path of ['/', '/index.html', '/latest.json', '/Update.ps1', '/a.zip', '/install.ps1/', '//install.ps1', '/INSTALL.ps1', '/knowledge-base.ps1/x', '/Knowledge-Base.cmd', '/x/../latest.json', '/sign-in']) {
    const response = await ask(path);
    assert.equal(response.status, 401, path);
    assert(!allowed(response), path);
  }
});

test('stays shut without a password, or with a short one', async () => {
  for (const password of [undefined, '', 'short']) {
    if (password === undefined) { delete process.env.RELEASES_PASSWORD; } else { process.env.RELEASES_PASSWORD = password; }
    assert.equal((await ask('/', basic(password || ''))).status, 503);
  }
});

test('PowerShell can send the password', async () => {
  assert(allowed(await ask('/latest.json', basic(PASSWORD))));
  for (const wrong of ['', 'wrong', `${PASSWORD} `]) { assert.equal((await ask('/latest.json', basic(wrong))).status, 401); }
  assert.equal((await ask('/latest.json', { headers: { Authorization: 'Basic %%%' } })).status, 401);
});

test('signing in lasts until it runs out or the password changes', async t => {
  assert.equal((await signIn('wrong')).status, 401);
  const response = await signIn(PASSWORD);
  assert.equal(response.status, 303);
  const cookie = response.headers.get('set-cookie').split(';')[0];
  const get = value => ask('/', { headers: { Cookie: `other=1; ${value}` } });
  assert(allowed(await get(cookie)));
  assert.equal((await get(cookie.replace(/=\d/, '=9'))).status, 401);
  assert.equal((await get(cookie.split('.')[0])).status, 401);
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() + 8 * 24 * 60 * 60 * 1000 });
  assert.equal((await get(cookie)).status, 401);
  t.mock.timers.reset();
  process.env.RELEASES_PASSWORD = 'another long password';
  assert.equal((await get(cookie)).status, 401);
});
