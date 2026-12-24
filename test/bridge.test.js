// What the package exports, and bridges with settings of their own.
//
// Nothing here touches Outlook: bridges are built over a recording fake
// backend, or over none at all for the unsupported-platform case.
const test = require('node:test');
const assert = require('node:assert/strict');

const index = require('../dist/index.js');
const {createBridge, createOperations} = require('../dist/bridge.js');
const {DEFAULT_CONFIG, getConfig, withConfig} = require('../dist/runtime.js');
const {fakeBackend} = require('./support.js');

const OPERATIONS = [
    'getAccounts', 'listEmails', 'searchInboxByFilter', 'readEmailBody', 'readSelectedEmail', 'openEmail', 'locateEmail',
    'sendEmail', 'replyToEmail', 'listInboxFolders', 'moveEmails', 'deleteEmails', 'listDrafts', 'sendDrafts',
    'deleteDrafts', 'saveEmailAttachments', 'listBounces', 'readBounceReport', 'listSignatures', 'readSignatureHtml',
    'readTemplateEmails', 'saveTemplateEmail',
];

test('the package exports the two ways in, and little else', () => {
    assert.deepEqual(Object.keys(index).sort(), [
        'OutlookError', 'composeTemplateBody', 'createGmailBridge', 'createGmailSignIn', 'createOutlookBridge',
        'findTokens', 'findUnfilledTokens', 'parseGoogleClient', 'removeTokenLine', 'replaceToken',
    ]);
});

test('a bridge has every operation, whichever way it was made', () => {
    assert.deepEqual(Object.keys(createOperations(null)).sort(), [...OPERATIONS].sort());
    const gmail = index.createGmailBridge({accounts: () => [], accessToken: () => ''});
    const bridges = [index.createOutlookBridge(), gmail, gmail.withOptions({timeoutMs: 1})];
    for (const bridge of bridges) {
        for (const name of OPERATIONS) assert.equal(typeof bridge[name], 'function', name);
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

test('a bridge takes settings of its own, and no other bridge sees them', () => {
    const bridge = index.createOutlookBridge({timeoutMs: 4321});
    assert.equal(bridge.options.timeoutMs, 4321);
    assert.equal(index.createOutlookBridge().options.timeoutMs, undefined);
    assert.equal(getConfig().timeoutMs, undefined);
});

test('withOptions derives a new bridge and leaves the original alone', () => {
    const base = index.createOutlookBridge({timeoutMs: 1000, maxBufferBytes: 2048});
    const derived = base.withOptions({timeoutMs: 5000});
    assert.equal(derived.options.timeoutMs, 5000);
    assert.equal(derived.options.maxBufferBytes, 2048, 'unnamed options carry over');
    assert.equal(base.options.timeoutMs, 1000, 'original untouched');
    assert.equal(base.withOptions({timeoutMs: null}).options.timeoutMs, undefined, 'null goes back to per-operation budgets');
    assert.equal(base.withOptions({timeoutMs: 0}).options.timeoutMs, 0, '0 is no timeout at all');
    assert.equal(base.withOptions({timeoutMs: -5}).options.timeoutMs, 0, 'and a negative one is that too');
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

test('settings of the wrong type are refused as INVALID_REQUEST', () => {
    assert.throws(() => index.createOutlookBridge({timeoutMs: 'soon'}), error => error.code === 'INVALID_REQUEST');
});
