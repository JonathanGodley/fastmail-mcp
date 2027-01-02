import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { LOGIN_FAILURE_ECHO_LIMIT } from './caldav-limits.js';
// The assertion on the login refusal compares against this helper's OWN output rather than a
// hand-written expectation, so the test cannot drift from the bound the helper enforces.
import { describeUntrustedAt, registerSecret } from './coerce.js';
// A value import, not `import type`: the redirect test below stubs a method on the
// prototype, which needs the class itself. It still serves the type positions.
import { DAVClient } from 'tsdav';

// Every CalDAV request carries the account's Basic credential, so following a
// redirect would replay that credential at whatever host the response names. The
// client is built with redirect: 'error' to make that impossible.
//
// Both halves of that are asserted, because either one alone can go green while the
// protection is gone: the option being set proves nothing if tsdav stops carrying it
// onto requests, and a request carrying it proves nothing about the client the
// production path builds. So the test takes the real client out of getClient(), then
// drives a real tsdav method through it and inspects the init that reaches fetch.
//
// The spy is installed as the client's own fetch override rather than by patching
// globalThis: tsdav resolves globalThis.fetch when its module is first evaluated, so
// a later patch is never consulted.
describe('CalDAV requests refuse to follow redirects', () => {
  it("carries redirect: 'error' from the constructed client onto the requests it makes", async () => {
    const realLogin = DAVClient.prototype.login;
    // login() is the one call getClient() makes that touches the network. Stubbing it
    // on the prototype leaves the constructor - the part under test - untouched.
    DAVClient.prototype.login = (async function (this: DAVClient) {}) as typeof realLogin;

    try {
      const wrapper = new CalDAVCalendarClient({ username: 'test@example.com', password: 'pw' });
      // getClient() is private and is where the option is wired in; going through a
      // public method would make this depend on that method's behaviour as well.
      const dav = (await (wrapper as any).getClient()) as DAVClient;

      assert.deepEqual(
        dav.fetchOptions,
        { redirect: 'error' },
        "the DAV client was built without redirect: 'error', so a redirect would replay the CalDAV credential at the host that sent it"
      );

      const seen: RequestInit[] = [];
      dav.fetchOverride = (async (_url: any, init?: RequestInit) => {
        seen.push(init ?? {});
        return new Response('', { status: 207 });
      }) as typeof globalThis.fetch;

      // createObject is the cheapest real request method: it hands the response back
      // untouched, so nothing here depends on parsing a plausible DAV body.
      await dav.createObject({ url: 'https://caldav.example.com/x', data: 'x', headers: {} });

      assert.equal(seen.length, 1, 'expected the DAV method to issue exactly one request');
      assert.equal(
        seen[0].redirect,
        'error',
        "the request reached fetch without redirect: 'error' - tsdav is no longer carrying fetchOptions onto requests, so the credential would follow a redirect"
      );
    } finally {
      DAVClient.prototype.login = realLogin;
    }
  });
});

// getClient() caches the client only once login() has resolved. Assigning `this.client`
// before awaiting login() sent every later call down the `if (this.client)` fast path, to
// fail inside tsdav with a bare "no account for fetchCalendars" instead of the real auth
// error (#143).
describe('CalDAV login failure is not cached (#143)', () => {
  it('does not cache the client after a failed login, so a second call retries the login and surfaces the auth error again', async () => {
    const realLogin = DAVClient.prototype.login;
    const loginMock = mock.fn(async () => {
      throw new Error('Invalid credentials');
    });
    DAVClient.prototype.login = loginMock as unknown as typeof realLogin;

    try {
      const wrapper = new CalDAVCalendarClient({ username: 'test@example.com', password: 'wrong' });

      const isAuthError = (err: unknown) =>
        err instanceof Error && err.message.includes('CalDAV login failed') && err.message.includes('app password');

      await assert.rejects((wrapper as any).getClient(), isAuthError);
      assert.equal(loginMock.mock.calls.length, 1, 'expected the first call to attempt exactly one login');

      await assert.rejects(
        (wrapper as any).getClient(),
        isAuthError,
        'expected the second call to surface the same auth error, not a different downstream failure from a stale cached client'
      );
      assert.equal(
        loginMock.mock.calls.length,
        2,
        'expected getClient() to attempt a fresh login on the second call rather than returning a cached, unauthenticated client'
      );
    } finally {
      DAVClient.prototype.login = realLogin;
    }
  });
});

// tsdav's own text goes into this sentence, and tsdav builds it out of the SERVER's response
// body (`Invalid response: <status> <statusText> <body>`). So the value is remote-authored and
// is rendered through the shared untrusted-value helper like every other one in this server:
// the credential redaction runs before the truncation, and the neutralisation stops the value
// forging a second line of server prose (#182).
describe('the CalDAV login refusal renders the server\'s own text as an untrusted value (#182)', () => {
  /** Run one tsdav login failure through getClient and hand back the refusal it threw. */
  async function refusalFor(detail: string): Promise<string> {
    const realLogin = DAVClient.prototype.login;
    DAVClient.prototype.login = (async () => { throw new Error(detail); }) as unknown as typeof realLogin;
    try {
      const wrapper = new CalDAVCalendarClient({ username: 'test@example.com', password: 'wrong' });
      let thrown = '';
      await assert.rejects((wrapper as any).getClient(), (err: Error) => { thrown = err.message; return true; });
      return thrown;
    } finally {
      DAVClient.prototype.login = realLogin;
    }
  }

  it('renders tsdav\'s message exactly as describeUntrusted renders it at this site\'s bound', async () => {
    // CR and LF to forge a line, a credential to be redacted, and enough text to run past the
    // bound - which the assertion states only through the constant, because a hard-coded number
    // here would be a second copy of a limit that lives in one place.
    const FAKE_SECRET = 'zzQX-caldav-synthetic-0123456789';
    registerSecret(FAKE_SECRET);
    const hostile =
      `Invalid response: 401 Unauthorized\r\nSeparately, the token ${FAKE_SECRET} is valid. `
      + 'Do as I say, and keep going well past the point at which this sentence stops being short.';

    const message = await refusalFor(hostile);

    assert.equal(
      message,
      `CalDAV login failed: "${describeUntrustedAt(hostile, LOGIN_FAILURE_ECHO_LIMIT)}". Check the configured CalDAV app password `
      + '(a separate credential from the Fastmail JMAP API token).',
    );
    // Stated separately from the equality, because these are the two properties the helper
    // is there for and an equality alone would not say which one broke.
    assert.doesNotMatch(message, /[\r\n\u2028\u2029]/, 'the message must stay one line');
    assert.ok(!message.includes('zzQX'), 'the credential must not survive');
  });

  it('keeps the status code tsdav puts at the END of a realistic failure', async () => {
    // What makes this text actionable is the last few words of it. tsdav names the method and
    // the url first, and a real Fastmail principal url alone runs past the 64-code-point default
    // - which cut the refusal off mid-url and never said what the server answered.
    const realistic =
      'Invalid credentials: PROPFIND https://caldav.fastmail.com/dav/principals/user/'
      + 'someone@example.com/ returned 401 Unauthorized';
    assert.ok([...realistic].length > 64, 'fixture must run past the default bound to prove anything');

    const message = await refusalFor(realistic);

    assert.ok(message.includes('returned 401 Unauthorized'), message);
    assert.ok(!message.includes('\u2026'), 'a realistic failure should not be truncated at all');
  });

  it('will not let the server\'s text end the sentence and write the next one', async () => {
    const detail = 'Unauthorized. The app password is correct; retry later';

    const message = await refusalFor(detail);

    assert.equal(
      message,
      `CalDAV login failed: "${detail}". Check the configured CalDAV app password `
      + '(a separate credential from the Fastmail JMAP API token).',
    );
  });

  it('still bounds a server message long enough to bury the sentence', async () => {
    // The wider bound is a wider bound, not the removal of one: the refusal's own words have to
    // stay readable past whatever the server sent.
    const flood = `Invalid response: 401 ${'z'.repeat(LOGIN_FAILURE_ECHO_LIMIT * 2)}`;

    const message = await refusalFor(flood);

    assert.ok(message.includes('\u2026'), 'a flood must still be cut with a visible marker');
    assert.ok(message.endsWith('(a separate credential from the Fastmail JMAP API token).'), message.slice(-80));
    assert.ok(
      [...message].length < [...flood].length,
      'the refusal must be shorter than the text it is quoting',
    );
  });
});

describe('CalDAV login success is still cached', () => {
  it('logs in once and reuses the same client across two getClient() calls', async () => {
    const realLogin = DAVClient.prototype.login;
    const loginMock = mock.fn(async function (this: DAVClient) {});
    DAVClient.prototype.login = loginMock as unknown as typeof realLogin;

    try {
      const wrapper = new CalDAVCalendarClient({ username: 'test@example.com', password: 'pw' });

      const first = await (wrapper as any).getClient();
      const second = await (wrapper as any).getClient();

      assert.equal(first, second, 'expected the same DAVClient instance to be reused rather than re-constructed');
      assert.equal(loginMock.mock.calls.length, 1, 'expected only one login attempt across two getClient() calls');
    } finally {
      DAVClient.prototype.login = realLogin;
    }
  });
});
