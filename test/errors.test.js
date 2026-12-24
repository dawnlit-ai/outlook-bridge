// The error taxonomy, and the classifier that decides which error a failed run
// is. The codes are the package's API — the messages beside them are not — so
// the point of pinning them is that a reworded message can't change what a
// caller's `switch (error.code)` sees.
const test = require('node:test');
const assert = require('node:assert/strict');

const {
    classifyRunFailure,
    errorFromTaggedMessage,
    failureTag,
    hasCode,
    OutlookError,
} = require('../dist/errors.js');

test('an error is an OutlookError with its code, and carries what it was given', () => {
    const error = new OutlookError('NOT_FOUND', 'No such template.', {kind: 'template'});
    assert.ok(error instanceof OutlookError);
    assert.ok(error instanceof Error);
    assert.equal(error.name, 'OutlookError');
    assert.equal(error.code, 'NOT_FOUND');
    assert.equal(error.message, 'No such template.');
    assert.equal(error.kind, 'template');
});

test('hasCode tells this package\'s error with one code from every other error', () => {
    const error = new OutlookError('TIMEOUT', 'too long');
    assert.equal(hasCode(error, 'TIMEOUT'), true);
    assert.equal(hasCode(error, 'ABORTED'), false);
    assert.equal(hasCode(Object.assign(new Error('x'), {code: 'TIMEOUT'}), 'TIMEOUT'), false, 'node has codes of its own');
    assert.equal(hasCode(undefined, 'TIMEOUT'), false);
});

test('an error has a field only when there is something in it', () => {
    // Absent, not undefined: `'cause' in error` is how a caller asks.
    const bare = new OutlookError('SCRIPT_FAILED', 'boom', {script: 's', line: undefined, cause: undefined});
    assert.deepEqual(Object.keys(bare).sort(), ['code', 'name', 'script']);
    const root = new Error('root');
    const failed = new OutlookError('SCRIPT_FAILED', 'boom', {line: 4, cause: root});
    assert.equal(failed.cause, root);
    assert.equal(failed.line, 4);
    assert.ok(Object.keys(failed).includes('cause'), 'an own enumerable field, so a JSON dump of the error shows it');
});

test('a tagged script message becomes an error with that code, the tag removed', () => {
    const notFound = errorFromTaggedMessage(`${failureTag('NOT_FOUND', 'folder')}Folder 'Invoices' not found.`);
    assert.equal(notFound.code, 'NOT_FOUND');
    assert.equal(notFound.kind, 'folder');
    assert.equal(notFound.message, "Folder 'Invoices' not found.");

    const account = errorFromTaggedMessage(`${failureTag('ACCOUNT_NOT_FOUND')}Account 'o'brien@x.com' not found in this Outlook profile.`);
    assert.equal(account.code, 'ACCOUNT_NOT_FOUND');
    assert.equal(account.account, "o'brien@x.com");

    const invalid = errorFromTaggedMessage(`${failureTag('INVALID_REQUEST')}Mailbox can't send.`);
    assert.equal(invalid.code, 'INVALID_REQUEST');

    const refused = errorFromTaggedMessage(`${failureTag('PERMISSION_DENIED')}macOS is not letting Terminal read it.`);
    assert.equal(refused.code, 'PERMISSION_DENIED');
    assert.equal(refused.message, 'macOS is not letting Terminal read it.');

    assert.equal(errorFromTaggedMessage('Some COM error'), null);
});

test('classifyRunFailure turns a tagged failure into its code', () => {
    const error = classifyRunFailure({
        runner: 'powershell',
        script: 's',
        stderr: 'noise',
        message: `${failureTag('NOT_FOUND', 'email')}No email found for entry id 'x'.`,
        durationMs: 5,
        nodeError: Object.assign(new Error('Command failed'), {code: 1}),
    });
    assert.equal(error.code, 'NOT_FOUND');
    assert.equal(error.kind, 'email');
});

test('classifyRunFailure falls back to SCRIPT_FAILED, keeping the script and line', () => {
    const error = classifyRunFailure({
        runner: 'osascript',
        script: 'tell app',
        stderr: 'Microsoft Outlook got an error: -1728',
        durationMs: 5,
        line: 3,
    });
    assert.equal(error.code, 'SCRIPT_FAILED');
    assert.equal(error.runner, 'osascript');
    assert.equal(error.script, 'tell app');
    assert.equal(error.line, 3);
});

test('an aborted run is ABORTED even though it was killed like a timeout', () => {
    const controller = new AbortController();
    controller.abort();
    const error = classifyRunFailure({
        runner: 'powershell',
        script: 's',
        stderr: '',
        durationMs: 5,
        nodeError: Object.assign(new Error('aborted'), {killed: true}),
        timeoutMs: 1000,
        signal: controller.signal,
    });
    assert.equal(error.code, 'ABORTED');
});

test('a killed run with no abort is a TIMEOUT carrying its budget', () => {
    const error = classifyRunFailure({
        runner: 'powershell',
        script: 's',
        stderr: '',
        durationMs: 1000,
        nodeError: Object.assign(new Error('killed'), {killed: true}),
        timeoutMs: 1000,
    });
    assert.equal(error.code, 'TIMEOUT');
    assert.equal(error.timeoutMs, 1000);
});

test('an output overflow is OUTPUT_TOO_LARGE, not a timeout or a script failure', () => {
    const error = classifyRunFailure({
        runner: 'powershell',
        script: 's',
        stderr: '',
        durationMs: 10,
        nodeError: Object.assign(new RangeError('stdout maxBuffer length exceeded'), {
            code: 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER',
            killed: true
        }),
        timeoutMs: 1000,
        maxBufferBytes: 1024,
    });
    assert.equal(error.code, 'OUTPUT_TOO_LARGE');
    assert.match(error.message, /maxBufferBytes \(1024\)/);
});

test('a kill outranks a tagged message, which may be partial', () => {
    const error = classifyRunFailure({
        runner: 'powershell',
        script: 's',
        stderr: '',
        message: `${failureTag('ACCOUNT_NOT_FOUND')}Account 'x' not found`,
        durationMs: 1000,
        nodeError: Object.assign(new Error('killed'), {killed: true}),
        timeoutMs: 1000,
    });
    assert.equal(error.code, 'TIMEOUT');
});

test('an AbortError from node is recognised without the signal', () => {
    const error = classifyRunFailure({
        runner: 'osascript',
        script: 's',
        stderr: '',
        durationMs: 5,
        nodeError: Object.assign(new Error('The operation was aborted'), {name: 'AbortError'}),
    });
    assert.equal(error.code, 'ABORTED');
});
