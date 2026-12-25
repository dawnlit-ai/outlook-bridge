// Signing in, with Google's token service and the browser both faked. Nothing leaves this computer.
const test = require('node:test');
const assert = require('node:assert/strict');
const http = require('node:http');

const {OutlookError, parseGoogleClient} = require('../dist/index.js');
const {createGmailSignIn} = require('../dist/gmail/signIn.js');

const SCOPE = 'https://www.googleapis.com/auth/gmail.modify';
const visit = url => new Promise((resolve, reject) => http.get(url, {timeout: 5_000}, res => {
    let body = '';
    res.on('data', d => body += d).on('end', () => resolve({status: res.statusCode, body}));
}).on('error', reject).on('timeout', () => reject(new Error(`no answer to ${url}`))));

/** A sign-in whose browser comes back at once, as `email`, and the requests it made. */
function setup(t, {email = 'me@example.com', scope = `openid email ${SCOPE}`, records = [], browse, token} = {}) {
    const asked = [];
    const pages = [];
    const original = globalThis.fetch;
    let issued = 0;
    globalThis.fetch = async (url, init) => {
        assert.equal(String(url), 'https://oauth2.googleapis.com/token');
        const params = Object.fromEntries(init.body);
        asked.push(params);
        const answer = token?.(params) ?? {
            access_token: `access-${++issued}`, refresh_token: 'refresh', expires_in: 3600, scope,
            id_token: `x.${Buffer.from(JSON.stringify({email})).toString('base64url')}.y`,
        };
        return new Response(JSON.stringify(answer), {status: answer.error ? 400 : 200});
    };
    t.after(() => {
        globalThis.fetch = original;
    });
    const state = {client: {clientId: 'cid', clientSecret: 'shh'}, records};
    const google = createGmailSignIn({
        appName: 'Test <App>',
        client: () => state.client,
        store: {
            load: () => state.records,
            save: record => void (state.records = [...state.records.filter(r => r.email !== record.email), record]),
            remove: address => void (state.records = state.records.filter(r => r.email.toLowerCase() !== address.toLowerCase())),
        },
        open: async url => {
            pages.push(new URL(url));
            if (browse) return browse(new URL(url));
            const {searchParams: q} = new URL(url);
            pages.push(await visit(`${q.get('redirect_uri')}/?state=${q.get('state')}&code=the-code`));
        },
    });
    return {google, asked, pages, state};
}

test('signing in keeps the mailbox, and gives a token until Google refuses it', async t => {
    const {google, asked, pages, state} = setup(t);
    assert.equal(await google.signIn(), 'me@example.com');
    const [page, back] = pages;
    assert.equal(page.host, 'accounts.google.com');
    assert.deepEqual(page.searchParams.get('scope').split(' '), ['openid', 'email', SCOPE]);
    assert.match(back.body, /go back to Test &lt;App&gt;\./);
    assert.equal(asked[0].code, 'the-code');
    assert.notEqual(asked[0].code_verifier, page.searchParams.get('code_challenge'));
    assert.deepEqual(Object.keys(state.records[0]).sort(), ['clientId', 'email', 'id', 'refreshToken', 'scope']);

    assert.deepEqual(await google.access.accounts(), ['me@example.com']);
    assert.equal(await google.access.accessToken('ME@example.com'), 'access-1');
    assert.equal(asked.length, 1, 'the token in hand is used');
    assert.equal(await google.access.accessToken('me@example.com', 'access-1'), 'access-2');
    assert.equal(asked[1].grant_type, 'refresh_token');
    await google.signOut('Me@Example.com');
    assert.deepEqual([state.records, await google.access.accounts()], [[], []]);
    await assert.rejects(google.access.accessToken('me@example.com'), error => error.code === 'PERMISSION_DENIED' && /isn't signed in/.test(error.message));
});

test('the wrong mailbox, or one without permission, is refused and nothing is kept', async t => {
    const {google, state} = setup(t, {email: 'other@example.com'});
    await assert.rejects(google.signIn('me@example.com'), /signed in to other@example\.com, not me@example\.com/);
    assert.deepEqual(state.records, []);
    const narrow = setup(t, {scope: 'openid email'});
    await assert.rejects(narrow.google.signIn(), /leave the box for Gmail ticked/);
    assert.deepEqual(narrow.state.records, []);
});

test('only the browser that was sent can finish a sign-in, and it can be called off', async t => {
    const statuses = [];
    const {google, state} = setup(t, {
        browse: async url => {
            const back = url.searchParams.get('redirect_uri');
            statuses.push((await visit(`${back}/?state=someone-elses&code=x`)).status, (await visit(`${back}/favicon.ico`)).status);
            // Not a URL at all.
            statuses.push((await visit(`${back}//`)).status);
            google.cancelSignIn();
        },
    });
    await assert.rejects(google.signIn(), /cancelled/);
    assert.deepEqual([statuses, state.records], [[404, 404, 404], []]);
});

test('a sign-in Google says is over is forgotten; one it only could not answer for is kept', async t => {
    const record = {id: '1', refreshToken: 'r', clientId: 'cid', email: 'me@example.com', scope: SCOPE};
    const over = setup(t, {records: [record], token: () => ({error: 'invalid_grant'})});
    await assert.rejects(over.google.access.accessToken('me@example.com'), error => error.code === 'PERMISSION_DENIED' && /lapsed/.test(error.message));
    assert.deepEqual(over.state.records, []);
    const busy = setup(t, {records: [record], token: () => ({error: 'temporarily_unavailable'})});
    await assert.rejects(busy.google.access.accessToken('me@example.com'), /refused: temporarily_unavailable/);
    assert.deepEqual(busy.state.records, [record]);
});

test('whatever keeps a mailbox from being signed in to, or a token from coming, has a code', async t => {
    const record = {id: '1', refreshToken: 'r', clientId: 'cid', email: 'me@example.com', scope: SCOPE};
    const failure = async promise => {
        const error = await promise.then(() => assert.fail('it worked'), e => e);
        assert.ok(error instanceof OutlookError, String(error));
        return [error.code, error.status, error.reason].filter(part => part !== undefined);
    };
    const back = answer => url => visit(`${url.searchParams.get('redirect_uri')}/?state=${url.searchParams.get('state')}&${answer}`);

    const {google} = setup(t, {records: [record], token: () => ({error: 'invalid_client'})});
    assert.deepEqual(await failure(google.access.accessToken('me@example.com')), ['API_FAILED', 400, 'invalid_client']);
    globalThis.fetch = async () => {
        throw new TypeError('fetch failed', {cause: new Error('getaddrinfo ENOTFOUND oauth2.googleapis.com')});
    };
    assert.deepEqual(await failure(google.access.accessToken('me@example.com')), ['API_FAILED', 0, '']);
    await assert.rejects(google.access.accessToken('me@example.com'), /Can't reach Google's sign-in: getaddrinfo ENOTFOUND/);

    assert.deepEqual(await failure(setup(t, {email: 'other@example.com'}).google.signIn('me@example.com')), ['PERMISSION_DENIED']);
    assert.deepEqual(await failure(setup(t, {scope: 'openid email'}).google.signIn()), ['PERMISSION_DENIED']);
    assert.deepEqual(await failure(setup(t, {browse: back('error=access_denied')}).google.signIn()), ['PERMISSION_DENIED']);
    const waiting = setup(t, {browse: () => waiting.google.cancelSignIn()});
    assert.deepEqual(await failure(waiting.google.signIn()), ['ABORTED']);
});

test('a sign-in made through another client, or only for reading, has to be made again', async t => {
    const record = {id: '1', refreshToken: 'r', clientId: 'cid', email: 'me@example.com', scope: SCOPE};
    const {google, state} = setup(t, {
        records: [{...record, clientId: 'old'}, {
            ...record,
            email: 'b@example.com',
            scope: undefined
        }]
    });
    assert.deepEqual(await google.access.accounts(), []);
    state.client = null;
    await assert.rejects(google.signIn(), error => error.code === 'INVALID_REQUEST');
});

test('Google’s client file is read, and one that cannot be used says why', () => {
    assert.deepEqual(parseGoogleClient('\uFEFF{"installed":{"client_id":" id ","client_secret":"s"}}'), {
        clientId: 'id',
        clientSecret: 's'
    });
    assert.throws(() => parseGoogleClient('{"web":{"client_id":"id"}}'), /Desktop app/);
    assert.throws(() => parseGoogleClient('{}', 'x.json'), /^\w*Error: x\.json isn't a Google client's file/);
    assert.throws(() => parseGoogleClient('not json'), /isn't JSON/);
});
