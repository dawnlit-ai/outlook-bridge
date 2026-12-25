// What the package exports, and bridges with settings of their own. Nothing here touches Outlook.
const test = require('node:test');
const assert = require('node:assert/strict');

const index = require('../dist/index.js');
const {createBridge, createOperations} = require('../dist/bridge.js');
const {DEFAULT_CONFIG, getConfig, mergeOptions, withConfig} = require('../dist/runtime.js');
const {fakeBackend} = require('./support.js');

const OPERATIONS = [
    'getAccounts', 'listEmails', 'searchInbox', 'readEmail', 'readSelectedEmail', 'openEmail', 'locateEmail',
    'sendEmail', 'replyToEmail', 'listFolders', 'moveEmails', 'deleteEmails', 'listDrafts', 'sendDrafts',
    'deleteDrafts', 'saveEmailAttachments', 'listBounces', 'readBounceReport', 'listSignatures', 'readSignatureHtml',
    'listTemplates', 'saveTemplate',
];

test('the package exports the two ways in, and little else', () => {
    assert.deepEqual(Object.keys(index).sort(), [
        'OutlookError', 'createGmailBridge', 'createOutlookBridge', 'parseGoogleClient', 'removeTokenLine', 'replaceToken',
    ]);
});

/** What a Gmail bridge needs of its app, with no mailbox signed in to. */
const GMAIL_APP = {
    appName: 'A', client: () => null, open: () => undefined,
    store: {load: () => [], save: () => undefined, remove: () => undefined},
};

test('a bridge has every operation, whichever way it was made', () => {
    assert.deepEqual(Object.keys(createOperations(null)).sort(), [...OPERATIONS].sort());
    const gmail = index.createGmailBridge(GMAIL_APP);
    const bridges = [index.createOutlookBridge(), gmail, gmail.withOptions({timeoutMs: 1})];
    for (const bridge of bridges) {
        for (const name of OPERATIONS) assert.equal(typeof bridge[name], 'function', name);
    }
    for (const name of ['signIn', 'cancelSignIn', 'signOut']) {
        assert.equal(typeof gmail[name], 'function', name);
        assert.equal(typeof gmail.withOptions({timeoutMs: 1})[name], 'function', `${name}, with settings changed`);
    }
});

test('every backend implements the same methods', () => {
    const {windowsBackend} = require('../dist/windows/index.js');
    const {macBackend} = require('../dist/mac/index.js');
    const {gmailBackend} = require('../dist/gmail/index.js');
    const methods = backend => Object.keys(backend).sort();
    assert.deepEqual(methods(windowsBackend), methods(macBackend));
    assert.deepEqual(methods(windowsBackend), methods(gmailBackend({})));
    assert.deepEqual(methods(windowsBackend), methods(fakeBackend().backend), 'the fake the tests use included');
    for (const fn of [...Object.values(windowsBackend), ...Object.values(macBackend)]) {
        assert.equal(typeof fn, 'function');
    }
});

test('a bridge over no backend rejects every call', async () => {
    const bridge = createBridge(null, DEFAULT_CONFIG);
    for (const name of OPERATIONS) {
        const result = bridge[name]('someone@example.com', {});
        assert.ok(result instanceof Promise, `${name} returns a promise`);
        await assert.rejects(result, error => error.code === 'UNSUPPORTED_PLATFORM', name);
    }
});

test('a bad argument rejects rather than throwing synchronously', async () => {
    const {backend} = fakeBackend();
    const bridge = createBridge(backend, DEFAULT_CONFIG);
    const result = bridge.listEmails(42);
    assert.ok(result instanceof Promise);
    await assert.rejects(result, error => error.code === 'INVALID_REQUEST');
});

/** A bridge whose getAccounts answers with the settings it ran under. */
const probe = options => createBridge(fakeBackend({getAccounts: () => getConfig()}).backend, mergeOptions(DEFAULT_CONFIG, options));

test('withOptions derives a new bridge and leaves the original alone', async () => {
    const base = probe({timeoutMs: 1000});
    const {signal} = new AbortController();
    assert.deepEqual(await base.withOptions({signal}).getAccounts(), {
        timeoutMs: 1000,
        signal
    }, 'unnamed options carry over');
    assert.equal((await base.withOptions({timeoutMs: 5000}).getAccounts()).timeoutMs, 5000);
    assert.equal((await base.withOptions({timeoutMs: 0}).getAccounts()).timeoutMs, 0, '0 is no timeout at all');
    assert.equal((await base.withOptions({timeoutMs: -5}).getAccounts()).timeoutMs, 0, 'and a negative one is that too');
    assert.deepEqual(await base.getAccounts(), {timeoutMs: 1000, signal: undefined}, 'original untouched');
    assert.equal(getConfig().timeoutMs, undefined, 'and no other bridge sees them');
});

test('a call stops for its own signal and for the one its bridge had', async () => {
    for (const which of ['outer', 'inner']) {
        const controllers = {outer: new AbortController(), inner: new AbortController()};
        const bridge = probe({signal: controllers.outer.signal}).withOptions({signal: controllers.inner.signal});
        const {signal} = await bridge.getAccounts();
        assert.equal(signal.aborted, false);
        controllers[which].abort();
        assert.equal(signal.aborted, true, which);
    }
});

test('a bridge runs each call with its own settings in force', async () => {
    let seen;
    const {backend} = fakeBackend({
        getAccounts: () => {
            seen = getConfig().timeoutMs;
            return [];
        }
    });
    await createBridge(backend, {...DEFAULT_CONFIG, timeoutMs: 777}).getAccounts();
    assert.equal(seen, 777);
});

test('a scoped config survives awaits inside the scope, and never leaks between scopes', async () => {
    const run = ms => withConfig({...getConfig(), timeoutMs: ms}, async () => {
        await new Promise(resolve => setTimeout(resolve, 5));
        return getConfig().timeoutMs;
    });
    assert.deepEqual(await Promise.all([run(10), run(20), run(30)]), [10, 20, 30]);
    assert.equal(getConfig().timeoutMs, undefined);
});

test('settings of the wrong type are refused as INVALID_REQUEST, on either kind of bridge', () => {
    assert.throws(() => index.createOutlookBridge({timeoutMs: 'soon'}), error => error.code === 'INVALID_REQUEST');
    assert.throws(() => index.createGmailBridge({
        ...GMAIL_APP,
        timeoutMs: 'soon'
    }), error => error.code === 'INVALID_REQUEST');
});
