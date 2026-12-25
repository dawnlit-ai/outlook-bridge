// Argument checking and the file-name rules.
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');

const {
    count,
    emailRef,
    entryIdList,
    flag,
    parseRecipient,
    recipientList,
    requiredText
} = require('../dist/shared/args.js');
const {pickAttachments, safeFileName, uniqueSavePath} = require('../dist/shared/attachmentMatch.js');

const invalid = error => error.code === 'INVALID_REQUEST';

test('count: omitted takes the default, fractions round down, out-of-range clamps', () => {
    assert.equal(count(undefined, 'n', 5, 1, 10), 5);
    assert.equal(count(null, 'n', 5, 1, 10), 5);
    assert.equal(count(7.9, 'n', 5, 1, 10), 7);
    assert.equal(count(0, 'n', 5, 1, 10), 1);
    assert.equal(count(99, 'n', 5, 1, 10), 10);
});

test('count: anything that is not a finite number is refused', () => {
    for (const value of ['7', '7; evil', NaN, Infinity, {}, [3]]) {
        assert.throws(() => count(value, 'n', 5, 1, 10), invalid, String(value));
    }
});

test('flag and requiredText refuse the wrong type', () => {
    assert.equal(flag(undefined, 'f', true), true);
    assert.throws(() => flag('true', 'f', false), invalid);
    assert.equal(requiredText('  a@b.com ', 'account'), 'a@b.com');
    assert.throws(() => requiredText('   ', 'account'), invalid);
    assert.throws(() => requiredText(42, 'account'), invalid);
});

test('entryIdList trims, deduplicates and keeps order', () => {
    assert.deepEqual(entryIdList([' b', 'a', 'b ']), ['b', 'a']);
    assert.throws(() => entryIdList(['a', '']), invalid);
    assert.throws(() => entryIdList('a'), invalid);
});

test('emailRef takes an email or its two ids, dropping a blank store id', () => {
    assert.throws(() => emailRef('E1'), invalid);
    assert.deepEqual(emailRef({entryId: 'E1', storeId: '', subject: 'x'}), {entryId: 'E1'});
    assert.deepEqual(emailRef({entryId: 'E1', storeId: 'S1'}), {entryId: 'E1', storeId: 'S1'});
    assert.throws(() => emailRef({storeId: 'S1'}), invalid);
    assert.throws(() => emailRef(null), invalid);
});

test('recipientList splits on commas and semicolons outside quotes and angle brackets', () => {
    assert.deepEqual(
        recipientList('"Doe, Jo" <jo@x.com>; a@x.com,b@x.com ;; ', 'to'),
        ['"Doe, Jo" <jo@x.com>', 'a@x.com', 'b@x.com'],
    );
    assert.deepEqual(recipientList(['a@x.com', 'b@x.com; c@x.com'], 'to'), ['a@x.com', 'b@x.com', 'c@x.com']);
    assert.deepEqual(recipientList(undefined, 'to'), []);
    assert.throws(() => recipientList([42], 'to'), invalid);
});

test('parseRecipient separates a display name from its address', () => {
    assert.deepEqual(parseRecipient('"Doe, Jo" <jo@x.com>'), {name: 'Doe, Jo', address: 'jo@x.com'});
    assert.deepEqual(parseRecipient('Jo Doe <jo@x.com>'), {name: 'Jo Doe', address: 'jo@x.com'});
    assert.deepEqual(parseRecipient('jo@x.com'), {name: '', address: 'jo@x.com'});
});

const EMAIL = {senderEmail: 'jo@x.com', subject: 'Rates', receivedTime: '2026-08-01 09:30'};

test('pickAttachments: exact first, then ignoring case and whitespace', () => {
    const names = ['Invoice.pdf', 'invoice.pdf', 'Rate\u00A0 Sheet.xlsx'];
    assert.deepEqual(pickAttachments(names, ['invoice.pdf'], EMAIL), [1]);
    assert.deepEqual(pickAttachments(names, ['INVOICE.PDF'], EMAIL), [0]);
    assert.deepEqual(pickAttachments(names, [' rate sheet.xlsx ', 'Invoice.pdf'], EMAIL), [2, 0], 'in the order asked');
    assert.throws(() => pickAttachments(names, ['invoice.pdf', 'missing.pdf'], EMAIL), error =>
        error.code === 'NOT_FOUND' && error.kind === 'attachment' && /'missing\.pdf' not found.*jo@x\.com/.test(error.message));
});

test('pickAttachments: a name two attachments share is each of them in turn', () => {
    const names = ['HBL.pdf', 'logo.png', 'HBL.pdf', 'hbl.pdf'];
    assert.deepEqual(pickAttachments(names, names, EMAIL), [0, 1, 2, 3], 'an email\'s own names bring every attachment');
    assert.deepEqual(pickAttachments(names, ['HBL.pdf', 'HBL.pdf', 'HBL.pdf'], EMAIL), [0, 2, 3]);
    assert.deepEqual(pickAttachments(names, ['logo.png', 'logo.png'], EMAIL), [1, 1], 'asked for more often than there are, it is given again');
});

test('safeFileName keeps a hostile name inside its directory', () => {
    assert.equal(safeFileName('..\\..\\evil.exe'), '.._.._evil.exe');
    assert.equal(safeFileName('../../etc/passwd'), '.._.._etc_passwd');
    assert.equal(safeFileName('a:b*c?"d<e>f|g.txt'), 'a_b_c__d_e_f_g.txt');
    assert.equal(safeFileName('report.pdf. . '), 'report.pdf');
    assert.equal(safeFileName('CON.txt'), '_CON.txt');
    assert.equal(safeFileName('...'), 'attachment');
    assert.equal(safeFileName(`${'x'.repeat(300)}.pdf`), `${'x'.repeat(150)}.pdf`);
});

test('uniqueSavePath never reuses a taken name', () => {
    const taken = new Set([path.join('d', 'a.pdf'), path.join('d', 'a (1).pdf')]);
    assert.equal(uniqueSavePath('d', 'a.pdf', file => taken.has(file)), path.join('d', 'a (2).pdf'));
    assert.equal(uniqueSavePath('d', 'b.pdf', file => taken.has(file)), path.join('d', 'b.pdf'));
});
