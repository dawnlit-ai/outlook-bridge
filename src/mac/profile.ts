// Outlook's own profile database, read for the mailboxes AppleScript can't see.
//
// A Microsoft 365 mailbox added by the modern sync engine is none of `exchange accounts`,
// `imap accounts` and `pop accounts`, and `account of` its folders and messages is
// `missing value`, so there is nothing to match an address against. Its folders can still
// be reached: `mail folder id N` resolves against the application, and N is the folder's
// `Record_RecordID` here. So the addresses and folder ids are read from the database, for
// the scripts to fall back on.
//
// Read-only, and never fatal: any failure leaves the caller with what AppleScript saw.
// When macOS privacy control is what failed, `profileRefusal` says so.
import { execFile } from 'child_process';
import fs from 'fs';
import os from 'os';
import path from 'path';

const PROFILES_DIR = path.join(
    os.homedir(),
    'Library', 'Group Containers', 'UBF8T346G9.Office', 'Outlook', 'Outlook 15 Profiles',
);
const DEFAULT_PROFILE = 'Main Profile';

/**
 * `Folder_SpecialFolderType` by dictionary term. The numbers are Outlook's own, confirmed
 * against a profile's local "On My Computer" store. Outbox (2) is left out, as nothing
 * here files mail into one.
 */
const ROOT_SPECIAL_TYPES: Readonly<Record<string, number>> = {
    'inbox': 1,
    'sent items': 8,
    'deleted items': 9,
    'drafts': 10,
    'junk mail': 12,
    'root folder': 99,
};

export interface ProfileAccount {
    emailAccount: string;
    /** By root term, as in `ROOT_SPECIAL_TYPES`. */
    folderIds: Record<string, number>;
}

/** Column separator, which can't occur in a row. */
const SEP = '\x1f';

/**
 * `Record_AccountUID` holds the account's `Record_RecordID` in its low 32 bits, under a
 * table tag. UID 0 is the local "On My Computer" store, not an account.
 */
const ACCOUNTS_SQL = `
    SELECT a.Account_EmailAddress, f.Folder_SpecialFolderType, f.Record_RecordID
    FROM AccountsMail a
             JOIN Folders f ON (f.Record_AccountUID & 4294967295) = a.Record_RecordID
    WHERE f.Record_AccountUID <> 0
      AND a.Account_EmailAddress IS NOT NULL
      AND a.Account_EmailAddress <> ''
      AND f.Folder_SpecialFolderType IN (${Object.values(ROOT_SPECIAL_TYPES).join(', ')})
    ORDER BY a.Record_RecordID, f.Folder_SpecialFolderType`;

function profileDatabase(): string {
    let names: string[];
    try {
        names = fs.readdirSync(PROFILES_DIR);
    } catch {
        return '';
    }
    // Outlook records its default profile nowhere reachable, so with several it is the
    // one Outlook itself creates, or else the newest.
    const dbOf = (name: string) => path.join(PROFILES_DIR, name, 'Data', 'Outlook.sqlite');
    // Outlook rewrites these files while it runs, so one that exists may still not stat.
    // It sorts last, rather than fail an operation AppleScript could do by itself.
    const mtimeOf = (db: string) => {
        try {
            return fs.statSync(db).mtimeMs;
        } catch {
            return -Infinity;
        }
    };
    const candidates = names
        .map(dbOf)
        .filter(db => fs.existsSync(db))
        .sort((a, b) => mtimeOf(b) - mtimeOf(a));
    const preferred = dbOf(DEFAULT_PROFILE);
    if (candidates.includes(preferred)) return preferred;
    return candidates[0] ?? '';
}

/** '' if anything at all gets in the way. */
function query(database: string, sql: string): Promise<string> {
    return new Promise(resolve => {
        execFile(
            'sqlite3',
            ['-readonly', '-list', '-noheader', '-separator', SEP, database, sql],
            { timeout: 5000, maxBuffer: 1024 * 1024 },
            (error, stdout) => resolve(error ? '' : stdout),
        );
    });
}

let responsible: Promise<string> | null = null;

/**
 * The app whose file access macOS goes by: the outermost app bundle among this process's
 * ancestors, such as the terminal or editor it was started from. '' when it can't be
 * told.
 */
function responsibleApp(): Promise<string> {
    responsible ??= new Promise(resolve => {
        execFile('ps', ['-A', '-o', 'pid=,ppid=,comm='], {
            timeout: 5000,
            maxBuffer: 4 * 1024 * 1024
        }, (error, stdout) => {
            if (error) return resolve('');
            const processes = new Map<number, { ppid: number; command: string }>();
            for (const line of stdout.split('\n')) {
                const row = /^\s*(\d+)\s+(\d+)\s+(.*)$/.exec(line);
                if (row) processes.set(Number(row[1]), { ppid: Number(row[2]), command: row[3] ?? '' });
            }
            let app = '';
            const climbed = new Set<number>();
            for (let pid = process.pid; pid > 1 && !climbed.has(pid);) {
                climbed.add(pid);
                const entry = processes.get(pid);
                if (!entry) break;
                // The first bundle in a path is the outer one: a helper app sits inside its parent's.
                const bundle = /\/([^/]+)\.app(?:\/|$)/.exec(entry.command)?.[1];
                if (bundle) app = bundle;
                pid = entry.ppid;
            }
            resolve(app);
        });
    });
    return responsible;
}

/**
 * Why Outlook's profile can't be read, when macOS privacy control is the reason, naming
 * the app to grant access to; otherwise null. For a caller about to report "not found" of
 * a mailbox that may be in plain sight in Outlook.
 */
export async function profileRefusal(): Promise<string | null> {
    try {
        fs.readdirSync(PROFILES_DIR);
        return null;
    } catch (error) {
        const code = (error as NodeJS.ErrnoException).code;
        if (code !== 'EPERM' && code !== 'EACCES') return null;
    }
    const app = await responsibleApp();
    const who = app || 'the app this runs in (the terminal or editor it was started from, if it was)';
    const it = app || 'that app';
    // Plain ASCII, as it also travels in a script literal.
    return `macOS is not letting ${who} read Outlook's profile, the only place Outlook for Mac lists `
        + "a Microsoft 365 mailbox it syncs through Microsoft's cloud. "
        + `Turn on ${it} under System Settings > Privacy & Security > Full Disk Access, then quit ${it} and open it again.`;
}

/** An account whose row lacks a root simply has no id for it. */
export async function readProfileAccounts(): Promise<ProfileAccount[]> {
    try {
        return await readAccounts();
    } catch {
        // Never fatal: this only adds to what AppleScript found.
        return [];
    }
}

async function readAccounts(): Promise<ProfileAccount[]> {
    const database = profileDatabase();
    if (!database) return [];
    const termOf = new Map(Object.entries(ROOT_SPECIAL_TYPES).map(([term, type]) => [type, term]));
    const byAddress = new Map<string, ProfileAccount>();
    for (const line of (await query(database, ACCOUNTS_SQL)).split('\n')) {
        const [address, specialType, folderId] = line.split(SEP);
        const term = termOf.get(Number(specialType));
        if (!address || !term || !/^\d+$/.test(folderId ?? '')) continue;
        const account = byAddress.get(address.toLowerCase())
            ?? { emailAccount: address, folderIds: {} };
        account.folderIds[term] = Number(folderId);
        byAddress.set(address.toLowerCase(), account);
    }
    return [...byAddress.values()];
}
