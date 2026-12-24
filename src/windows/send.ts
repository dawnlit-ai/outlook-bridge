import { psString, runPowerShellJson, scriptInput } from './run';
import { accountScript, itemLookupScript, SENDER_SMTP_PS } from './scripts';
import { WORD_SECTION_ANCHOR } from '../shared/replyBody';
import { failureTag } from '../errors';
import { record, str } from './json';
import type { ReplyRequest, SendRequest } from '../backend';
import type { ComposeAs, ReplyEmailResult, SendEmailResult } from '../types';

/**
 * Set through reflection, as plain assignment (`$mail.SendUsingAccount = $account`)
 * silently does nothing in PowerShell, and the mail goes out from the default account.
 *
 * With no Account it would too, so that is refused: a mailbox added since Outlook started
 * has none until Outlook restarts.
 */
function sendUsingAccount(variable: string): string {
    return `if ($account -eq $null) {
    throw "${failureTag('INVALID_REQUEST')}Mailbox '$target' has no sending account in this Outlook session. If it was added to the profile after Outlook started, restart Outlook and try again."
}
[void]$${variable}.GetType().InvokeMember('SendUsingAccount', [Reflection.BindingFlags]::SetProperty, $null, $${variable}, @($account))`;
}

/** `Display()` never files the item, so a draft with no window has to be `Save()`d. */
function dispose(variable: string, as: ComposeAs): string {
    switch (as) {
        case 'send':
            return `$${variable}.Send()`;
        case 'window':
            return `$${variable}.Display()`;
        case 'draft':
            return `$${variable}.Save()`;
    }
}

/** Outlook takes recipients as one semicolon-separated line. */
function recipientLine(entries: readonly string[]): string {
    return psString(entries.join('; '));
}

/**
 * Only a filed draft reports an id, which `Save()` assigns: a sent item has left for the
 * Outbox, and a shown one is saved nowhere yet.
 */
export async function sendEmail(request: SendRequest): Promise<SendEmailResult> {
    const body = scriptInput('email-body', request.htmlBody);
    const attach = request.attachments
        .map(file => `[void]$mail.Attachments.Add(${psString(file)})`)
        .join('\n');
    const draftEntryId = request.as === 'draft' ? '[string]$mail.EntryID' : "''";
    try {
        const output = await runPowerShellJson(`${accountScript(request.account)}
$mail = $outlook.CreateItem(0)
${sendUsingAccount('mail')}
$mail.To = ${recipientLine(request.to)}
$mail.CC = ${recipientLine(request.cc)}
$mail.BCC = ${recipientLine(request.bcc)}
$mail.Subject = ${psString(request.subject)}
$mail.HTMLBody = [IO.File]::ReadAllText(${psString(body.path)}, [Text.Encoding]::UTF8)
${attach}
${dispose('mail', request.as)}
ConvertTo-Json -Compress @{ draftEntryId = ${draftEntryId} }
`, 'standard');
        return { draftEntryId: str(record(output).draftEntryId) };
    } finally {
        body.cleanup();
    }
}

export async function replyToEmail(request: ReplyRequest): Promise<ReplyEmailResult> {
    const insert = scriptInput('reply-insert', request.html);
    const draftEntryId = request.as === 'draft' ? '[string]$reply.EntryID' : "''";
    try {
        const output = await runPowerShellJson(`${accountScript(request.account)}
${itemLookupScript(request.email)}
$reply = $item.${request.replyAll ? 'ReplyAll' : 'Reply'}()
${sendUsingAccount('reply')}
$insertHtml = [IO.File]::ReadAllText(${psString(insert.path)}, [Text.Encoding]::UTF8)
$anchor = ${psString(WORD_SECTION_ANCHOR)}
# Read once: each read marshals the whole reply across COM, which can be hundreds of KB.
$html = [string]$reply.HTMLBody
$at = $html.IndexOf($anchor)
if ($at -ge 0) { $at += $anchor.Length } else {
    $bodyTag = [regex]::Match($html, '<body[^>]*>')
    $at = if ($bodyTag.Success) { $bodyTag.Index + $bodyTag.Length } else { 0 }
}
$reply.HTMLBody = $html.Insert($at, $insertHtml)
$to = [string]$reply.To
$subject = [string]$reply.Subject
${SENDER_SMTP_PS}
${dispose('reply', request.as)}
ConvertTo-Json -Compress @{ to = $to; subject = $subject; repliedToSender = $senderSmtp; draftEntryId = ${draftEntryId} }
`, 'standard');
        const result = record(output);
        return {
            to: str(result.to),
            subject: str(result.subject),
            repliedToSender: str(result.repliedToSender),
            draftEntryId: str(result.draftEntryId),
        };
    } finally {
        insert.cleanup();
    }
}
