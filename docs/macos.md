# Outlook for Mac

What to know before running the package on a Mac. An Exchange, IMAP or POP account in legacy Outlook needs none of it
but the first section.

## Legacy Outlook only

New Outlook implements only a slice of the AppleScript dictionary (accounts don't enumerate, the inbox reports no
messages), so every call fails with `ACCOUNT_NOT_FOUND` there rather than quietly doing the wrong thing.

## Microsoft 365 mailboxes

A Microsoft 365 mailbox that Outlook syncs through Microsoft's cloud isn't one Outlook's scripting can see. The package
reaches it in other ways, which take permissions and have limits.

### Reading: Full Disk Access

Such a mailbox is listed only in Outlook's profile, which macOS lets an app read once it has **Full Disk Access** — the
app running this package, or the terminal or editor it was started from. Without it, calls about the mailbox fail with
`PERMISSION_DENIED`, naming the app to turn on.

### Writing: as a draft

Outlook offers no way to set the mailbox such an email is sent from, so one can be filed as a draft (`as: 'draft'`) but
not sent or shown as it is composed. Its compose window opens for a moment, as only that names the mailbox it would be
sent from, and the draft is kept only when that is the right one.

- **A reply** to mail in the mailbox is from it.
- **A new email** is from Outlook's default mailbox. From any other it fails with `INVALID_REQUEST`, and the draft is
  deleted: it is then in the mailbox's Deleted Items, or *On My Computer*'s.
- **With `allowOtherSender`**, a new email is shown all the same, and `sendsFrom` names the mailbox it is from, for the
  person to change in the window.

### Filing: Accessibility access

Into such a mailbox's folders Outlook ignores a scripted move, so `moveEmails` files each email it ignored through
Outlook's own *Message → Move → Choose Folder…* instead.

- The app running this package needs **Accessibility** access (*Device Control and Data Access* on macOS 27) to use the
  menu. Without it, that email fails, naming the setting.
- Outlook comes to the front for a moment, and the app that was in front is put back.
- The email is opened, and so marked read.
- The dialog's search matches folder names only and doesn't say which match it would file into. So the dialog is used
  only when its search finds that one folder, and an email bound for a folder that shares a name with another (`Inbox`
  shares one with *On My Computer*'s) fails, naming the folders it found.
