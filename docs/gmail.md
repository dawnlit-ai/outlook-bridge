# Gmail

`createGmailBridge` gives a desktop app the same calls on a Gmail mailbox, through Google's API and with no Outlook.

## Signing in

```ts
import { createGmailBridge } from '@dawnlit/outlook-bridge';

const gmail = createGmailBridge({
    appName: 'My app',                // shown on the page the browser ends on
    client: () => client,             // your Google Cloud client, or null while there is none
    store,                            // keeps each mailbox's sign-in
    open: url => openInBrowser(url),  // shows Google's sign-in, and emails and drafts to look at
});
const account = await gmail.signIn(); // once for each mailbox
```

- **The client** is one of type *Desktop app*, from a Google Cloud project with the Gmail API turned on.
  `parseGoogleClient` reads the file Google gives for it.
- **The store** is yours to write, with `load`, `save` and `remove`. What it keeps opens the mailbox, so keep it secret.
- **`getAccounts`** lists the mailboxes signed in to. `signOut` forgets one, and `cancelSignIn` gives up a sign-in still
  waiting on the browser.

**If sign-ins end after 7 days**, look under *Google Auth Platform → Audience*: the project is *External* and in
*Testing*. *Internal* has no such limit, but only people in your own Google Workspace can sign in. Publishing an
*External* one takes Google's verification, because `gmail.modify`, which a sign-in asks for, is a restricted scope.

## What differs from Outlook

- **Labels are folders.** `INBOX/Carriers/CMA` is the folder `Inbox\Carriers\CMA`, and any other label sits beside the
  Inbox. Gmail's Sent, Drafts, Spam and Trash stand in for Outlook's. An email with two labels is listed once.
- **Ids stay the same** when an email is filed or a draft is edited. An email's `storeId` is its mailbox's address.
- **Windows are browser tabs.** An email to open, or a draft to review, opens in Gmail.
- **Signatures** are Gmail's, named by the address each signs for.
- **`readSelectedEmail`** fails with `NOT_IMPLEMENTED`, as a browser can't be asked which email it is showing.
- **`body` is made from the email's HTML**, as Outlook makes it. The plain-text version sent beside it can differ.
- **The first search can take minutes.** Gmail's own search matches whole words only, so the bridge reads every subject
  itself, at the 300 or so a minute Google allows. Narrow it with `daysBack` or `includeFolders`. The next search reads
  only what is new, as long as the process is still running.
- **A send with no clear answer isn't tried again.** It fails, saying the email may have gone, so look in Gmail first.
