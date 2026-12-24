// Shared test helpers. Not a test file itself (node --test runs *.test.js).
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

/** An email as a backend reads one, blank but for what is given. */
function rawEmail(fields = {}) {
    return {
        entryId: '1', storeId: '', folderPath: '', subject: '', senderName: '', senderEmail: '', receivedTime: '',
        attachmentNames: [], body: '', ...fields,
    };
}

/** Every method a backend implements, with a plausible empty answer. */
const BACKEND_DEFAULTS = {
    getAccounts: () => [],
    listEmails: () => [],
    searchInbox: () => [],
    readEmail: () => rawEmail(),
    readSelectedEmail: () => rawEmail(),
    openEmail: () => undefined,
    sendEmail: () => ({draftEntryId: ''}),
    replyToEmail: () => ({to: '', subject: '', repliedToSender: '', draftEntryId: ''}),
    listFolders: () => [],
    moveEmails: () => ({folderPath: '', folderCreated: false, movedEmails: [], failed: []}),
    deleteEmails: () => ({emails: [], failed: []}),
    listDrafts: () => [],
    sendDrafts: () => ({sent: 0, failed: []}),
    deleteDrafts: () => ({deleted: 0, failed: []}),
    saveEmailAttachments: request => request.fileNames.map(fileName => ({
        path: path.join(request.destDir, fileName),
        fileName,
        subject: '',
        senderName: '',
        senderEmail: '',
        receivedTime: '',
    })),
    listBounces: () => [],
    readSentRecipientGroups: () => [],
    listSignatures: () => [],
    readSignatureHtml: () => '',
    readTemplateEmails: () => ({folderFound: true, folderPath: '', templates: [], availableFolders: []}),
    saveTemplateEmail: () => ({folderPath: '', folderCreated: false}),
};

/**
 * A backend that records every request it receives. `overrides` replaces any
 * method's answer; `calls` lists `{ name, args }` in order.
 */
function fakeBackend(overrides = {}) {
    const calls = [];
    const backend = {};
    for (const [name, answer] of Object.entries({...BACKEND_DEFAULTS, ...overrides})) {
        backend[name] = async (...args) => {
            calls.push({name, args});
            return answer(...args);
        };
    }
    return {backend, calls, last: name => [...calls].reverse().find(call => call.name === name)};
}

/**
 * Run `operation` with a module's runner functions replaced, returning every
 * script body the operation handed them and the error it ended with, if any.
 * `responses` are returned in order, so a multi-pass operation can be driven
 * into its later passes.
 */
async function captureScripts(runModule, runnerNames, operation, responses = []) {
    const captured = [];
    const originals = runnerNames.map(name => [name, runModule[name]]);
    let call = 0;
    for (const name of runnerNames) {
        runModule[name] = async body => {
            captured.push(body);
            const response = responses[call++];
            return response === undefined ? (name.endsWith('Json') ? null : '') : response;
        };
    }
    let error;
    try {
        await operation();
    } catch (caught) {
        error = caught;
    } finally {
        for (const [name, original] of originals) runModule[name] = original;
    }
    return {scripts: captured, error};
}

/** Every directory `tempDir` made, removed when the test process exits. */
const scratchDirs = [];
process.on('exit', () => {
    for (const dir of scratchDirs) fs.rmSync(dir, {recursive: true, force: true});
});

/** A fresh, empty directory that cleans itself up when the test process exits. */
function tempDir(prefix = 'ob-test-') {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
    scratchDirs.push(dir);
    return dir;
}

/** A file that exists, for operations that check attachment paths. */
function tempFileWith(name, contents = 'x') {
    const file = path.join(tempDir(), name);
    fs.writeFileSync(file, contents);
    return file;
}

/** A Gmail bridge over accounts and tokens the test makes up, with no signing in. */
function gmailBridge(access, options) {
    const {createBridge} = require('../dist/bridge.js');
    const {DEFAULT_CONFIG, mergeOptions} = require('../dist/runtime.js');
    const {gmailBackend} = require('../dist/gmail/index.js');
    return createBridge(gmailBackend({
        accessToken: () => 'token',
        open: () => undefined, ...access
    }), mergeOptions(DEFAULT_CONFIG, options));
}

module.exports = {gmailBridge, fakeBackend, rawEmail, captureScripts, tempDir, tempFileWith};
