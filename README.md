# Gmail Cleanup Export

This is a Google Apps Script project for a Google Sheet. It exports Gmail message metadata into a sheet named `Gmail Cleanup Export`, then can safely import a partial reviewed list by adding cleanup labels.

It does not delete, archive, or remove labels from Gmail messages. The import step only adds cleanup labels for rows with valid actions.

## Export Query

```text
in:anywhere -in:spam -in:trash
```

That includes inbox and archived mail, but skips spam and trash.

## Columns

- `messageId`
- `threadId`
- `senderName`
- `senderEmail`
- `subject`
- `date`
- `internalDate`
- `sizeEstimate`
- `currentLabels`
- `hasAttachments`
- `snippet`
- `isUnread`
- `isStarred`
- `isImportant`
- `action`
- `notes`

## Actions For Later Import

The `action` column uses these values:

- blank
- `keep`
- `delete`
- `delete_candidate`
- `unsubscribe`
- `archive_candidate`

The import phase maps those to these Gmail labels:

- `Cleanup/Keep`
- `Cleanup/Delete Candidate`
- `Cleanup/Unsubscribe`
- `Cleanup/Archive Candidate`

`delete` and `delete_candidate` both map to `Cleanup/Delete Candidate`.

## How To Install

1. Create a new Google Sheet.
2. Go to **Extensions > Apps Script**.
3. Copy `Code.gs` into the Apps Script editor.
4. Copy the contents of `appsscript.json` into the Apps Script manifest.
   - In Apps Script, open **Project Settings**.
   - Enable **Show "appsscript.json" manifest file in editor**.
   - Open `appsscript.json` from the file list and replace its contents.
5. Save the project.
6. Reload the Google Sheet.
7. Use **Gmail Cleanup > Start new export**.

Do not also add Gmail API from **Services** after pasting this manifest. The manifest already includes the Gmail advanced service. If Apps Script shows `Found a service identifier used more than once: Gmail`, remove the duplicate Gmail entry from `enabledAdvancedServices`.

For a large mailbox, the export will pause after a batch of up to 1000 messages. Use **Gmail Cleanup > Continue export** until the status says it is complete.

## How To Import Labels

The import can use a partial sheet. You can delete rows you do not want to label and keep only the messages you want to review or remove later.

1. Keep the `messageId` and `action` columns in the sheet.
2. Set `action` to `delete`, `delete_candidate`, or `unsubscribe` for the rows you want labeled.
3. Use **Gmail Cleanup > Apply cleanup labels from sheet**.
4. Confirm the prompt.

The script skips rows with blank actions, unknown actions, or missing `messageId` values. It only adds labels; it never deletes or archives messages.

## Notes

- The export is message-based, not thread-based.
- `messageId` is the stable key we will use for the import/labeling phase.
- `sizeEstimate` comes from the Gmail API and is approximate.
- The `date` column is the email's Date header. `internalDate` is Gmail's timestamp for the message.
- Because the import modifies Gmail labels, the manifest uses the Gmail modify scope. Apps Script may ask you to re-authorize after you update from the export-only version.
