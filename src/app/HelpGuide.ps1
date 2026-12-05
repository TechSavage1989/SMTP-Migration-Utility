# Built-in help guide: the text of every topic. The window draws it (Show-HelpGuide in
# Start-SmtpMigrationGui.ps1). Works offline; nothing here touches a directory.
# Windows PowerShell 3.0 compatible. Keep it plain: no client names, example.com only.
#
# Each topic: Key, Title, Stage (0-5 on the journey strip, -1 for none), Intro,
# Steps (Click = the button or field to use, Text = what it does) and Tips.

function Get-HelpGuideStages {
    return @('Connect', 'Choose', 'Check', 'Pilot', 'Apply', 'Sync and verify')
}

function Get-HelpGuideTopics {
    return @(
        @{
            Key = 'welcome'; Title = 'Welcome'; Stage = -1
            Intro = 'This app moves people''s email addresses and sign-in names from an old domain to a new one. It always works in the same safe order: connect, choose, check, pilot, apply, then sync and verify. Nothing changes until you confirm on the Apply step, every run saves a backup, and every run can be undone.'
            Steps = @(
                @{ Click = 'Demo mode'; Text = 'Tick this (top right) to practise on built-in sample accounts. Nothing real is touched.' },
                @{ Click = '1  Connect'; Text = 'Start here. Connecting only reads; it never changes anything.' },
                @{ Click = 'Help'; Text = 'Opens this guide at any time. The small "?" buttons open the topic for that part of the window.' }
            )
            Tips = @('The old address is never removed. It stays as an alias, so mail to the old address keeps arriving.', 'Run a small pilot first: a handful of accounts, including your own.')
        },
        @{
            Key = 'connect'; Title = '1. Connect'; Stage = 0
            Intro = 'Tell the app where the accounts live. Most organizations only need Active Directory. Exchange Online is for cloud-only mailboxes and groups, and it also lets the check catch clashes with cloud-only addresses.'
            Steps = @(
                @{ Click = 'Connect'; Text = 'Under Active Directory. Leave "Domain controller" blank and one is picked for you.' },
                @{ Click = 'Use other credentials'; Text = 'Tick this first if your normal account cannot change users, then connect. You are asked for the admin account.' },
                @{ Click = 'Connect (Exchange Online)'; Text = 'Optional. Signs in to Microsoft 365. "Check this PC" tells you if anything is missing, and "Install module" adds the Exchange Online module.' },
                @{ Click = 'Domains found'; Text = 'Shows the AD domain, the sign-in suffixes, the email domains in use with account counts, and whether your account can add a sign-in suffix. Click any domain to copy it, "Copy" copies a row, "Copy all" copies everything.' },
                @{ Click = 'Next: choose what to change'; Text = 'Goes to the Migrate page.' }
            )
            Tips = @('The computer must be joined to the domain for Active Directory. No extra tools (RSAT) are needed.')
        },
        @{
            Key = 'change'; Title = '2. What to change'; Stage = 1
            Intro = 'Choose the directory, the old and new domain, and what kind of change to make.'
            Steps = @(
                @{ Click = 'Accounts in'; Text = '"Active Directory (synced)" for accounts that sync to Microsoft 365. "Exchange Online (cloud-only)" for mailboxes and groups that only exist in Microsoft 365.' },
                @{ Click = 'Old domain / New domain'; Text = 'Pick from the lists the app found, or type them.' },
                @{ Click = 'Email addresses'; Text = 'The new address becomes the main (reply-from) address. The old one stays as an alias.' },
                @{ Click = 'Also change sign-in names (UPN)'; Text = 'Tick this to change what people sign in with as well.' },
                @{ Click = 'Add sign-in suffix...'; Text = 'Appears when the new domain is not a sign-in suffix of the forest yet. It adds it after you confirm, saves a backup and can be undone.' },
                @{ Click = 'Hybrid mail routing'; Text = 'For hybrid Exchange only: adds the Microsoft 365 routing address, points mail to Microsoft 365, or repairs a wrong targetAddress.' }
            )
            Tips = @('Sign-in names only: choose this when the email addresses are already right and only the sign-in name should change.')
        },
        @{
            Key = 'accounts'; Title = '3. Which accounts'; Stage = 1
            Intro = 'Three ways to say which accounts to change.'
            Steps = @(
                @{ Click = 'Open review workbook...'; Text = 'Opens an Excel review workbook (.xlsx with Users Review and Groups Review tabs), reads the rows marked Yes and makes the lists for you. Excel is not needed.' },
                @{ Click = 'From a file'; Text = 'Use a spreadsheet saved as CSV. "Save sample CSV..." gives you a file to start from. One column is enough: Username, LogonName, SamAccountName, GroupName or EmailAddress.' },
                @{ Click = 'Type or paste names'; Text = 'One logon name, email address or display name per line.' },
                @{ Click = 'Find all on the old domain'; Text = 'Finds every account still on the old domain. Limit it to one OU with "Browse OUs..." or to one group''s members with "Search groups...".' }
            )
            Tips = @('Add a Migrate column (Yes/No) to leave rows out, or a NewEmailAddress column to choose an exact new address for a row.', 'Add an UpdateUpn column and write No for anyone who gets the new email address but keeps their sign-in name. It only counts when "Also change sign-in names" is ticked.', 'Browse... also opens a review workbook (.xlsx) with Users Review and Groups Review tabs. The rows marked Yes become lists, one for Active Directory and one for cloud-only accounts and groups, and you load the one you want. The workbook is not changed.')
        },
        @{
            Key = 'check'; Title = '4. Check (no changes)'; Stage = 2
            Intro = 'The check reads every account and shows exactly what would happen. It changes nothing, and it saves a backup and the plan to your reports folder.'
            Steps = @(
                @{ Click = 'Step 4: Check (no changes)'; Text = 'Runs the check. Each account gets a row.' },
                @{ Click = 'Edit settings'; Text = 'After the check, steps 2 and 3 fold away to one line so the list has room. Click this to see them again; drag the small handle under them to share the height.' },
                @{ Click = 'This run'; Text = 'The first column: "Will change" (green), "Left out", "No change" or "Cannot change".' },
                @{ Click = 'Will change: 6'; Text = 'The coloured counts above the list. Click one to show only that group; click "All" to show everything.' },
                @{ Click = 'How to fix...'; Text = 'Select a row that says "No change" and click this (or double-click the row). It explains the reason in plain words, gives the steps to fix it and, where it helps, finds the accounts involved.' },
                @{ Click = 'Use it and check again'; Text = 'In How to fix, when the new address is taken or cannot be used: type the address this account should get and click "Check address" first. The app keeps it for this account (no CSV edit) and runs the check again. "Stop using this address" goes back to the usual one.' },
                @{ Click = 'Remove this address from it'; Text = 'After "Show who has it": takes the address off the other object, when it is one of its other addresses. "Delete this contact" deletes an old or duplicate contact instead. Both show the change, ask for APPLY or DELETE, save a backup and can be undone.' }
            )
            Tips = @('"No change" is not an error. It means the tool refused to guess or to risk a clash, and tells you why.', 'After fixing something, run the check again. A check is always safe to repeat. The fix buttons in How to fix do it for you.')
        },
        @{
            Key = 'pilot'; Title = 'Pilot and batches'; Stage = 3
            Intro = 'Change a few accounts first, then the rest in stages.'
            Steps = @(
                @{ Click = 'Tick boxes'; Text = 'Tick the box on a row to select it. The box in the heading selects every row shown, or none. The "Select" menu under the list ticks the rows that will change, the rows that are left out, or the opposite of what is ticked. Clicking a selected row deselects it.' },
                @{ Click = 'Leave out'; Text = 'Takes the ticked "Will change" rows out of this run. "Put back" returns them.' },
                @{ Click = 'Pilot and batches > Only the first [5] > Keep'; Text = 'Keeps only the first few accounts for a pilot and leaves out the rest.' },
                @{ Click = 'Pilot and batches > Batches of [100] > Save batch files...'; Text = 'Saves the "Will change" accounts as separate CSV files, with a list of them. Nothing is changed.' },
                @{ Click = 'Pilot and batches > Saved batches...'; Text = 'Shows the saved batches and what has happened to each: not run, checked, applied, partly failed, undone. "Check this batch" loads it with the same domains and options and runs the check; you then apply it as usual. "Check the next one" picks the first batch still waiting. "Run failures again" makes a new batch from the accounts that failed. You can mark a batch done or skipped, open its file, show its run on the Undo page, or delete its file.' },
                @{ Click = 'Notify people > Write and save the notices...'; Text = 'Asks for the change date and who to contact, then saves a filled-in notice for every affected person, plus a list for a mail merge. "Open the saved notice" opens the notices.' },
                @{ Click = 'Notify people > Send the notices...'; Text = 'Nothing has to be saved first. Choose what to send (the announcement, each person''s notice, or both), sign in to Microsoft 365, send yourself a test, then confirm with SEND. Each person gets their own notice. It keeps a send log and never mails anyone twice. Best for many people.' },
                @{ Click = 'Announcement...'; Text = 'One general message for anyone or everyone, saying the addresses are changing, when, and what to expect. You choose who gets it (the accounts that change, everyone on the old domain, any addresses you paste, or the address of a distribution list), then save it as Outlook drafts with the recipients in Bcc, or send it through Microsoft 365 with a test first and the word SEND. In it and in the user notice you can say how long the old address keeps working.' },
                @{ Click = 'Notice on outgoing mail...'; Text = 'Sets up one Exchange Online mail flow rule that adds a short notice to messages sent to people outside the organization, saying the address is new. You choose its colour (green, blue, red, orange, yellow or your own). Needs Exchange Online connected. It is backed up, confirmed and can be undone or removed, like every other change.' },
                @{ Click = 'Notify people > Create Outlook drafts...'; Text = 'After saving the notices: puts each person''s notice in the Drafts folder of Outlook on this computer. Nothing is sent until you send it from Outlook.' },
                @{ Click = 'Build a report...'; Text = 'Turns any list (the plan, skipped rows, results and more) into a web page, PDF, Word document, Excel workbook or CSV, with the columns and filters you choose. Open shows it straight away; Save report... keeps it.' }
            )
            Tips = @('A good pilot: yourself, one shared mailbox, one group, and one person who uses a phone for mail.')
        },
        @{
            Key = 'apply'; Title = '5. Apply, then sync'; Stage = 4
            Intro = 'This is the only step that changes accounts. Each account is re-checked just before it is changed and read back straight after.'
            Steps = @(
                @{ Click = 'Type APPLY to confirm'; Text = 'Type the word exactly, or tick the box if you chose tick-box confirmations in Settings. The line beside it says how many accounts will change.' },
                @{ Click = 'Apply changes'; Text = 'Shows the accounts with their old and new address, and asks once more. Then it changes them one by one.' },
                @{ Click = 'Detect'; Text = 'Looks for your Entra Connect (Azure AD Connect) server and fills it in.' },
                @{ Click = 'Run delta sync now'; Text = 'Starts a sync so Microsoft 365 picks up Active Directory changes straight away. Otherwise the next automatic sync does it, usually within 30 minutes.' },
                @{ Click = 'Compare with Microsoft 365'; Text = 'After the sync, compares each account in Active Directory with Exchange Online (main address, aliases and sign-in name) and flags any that do not match yet.' }
            )
            Tips = @('Keep the run''s PreChange-Backup.json. It is what "Undo a run" uses.', 'If an account shows "Failed", open "How to fix..." on it before doing anything else.')
        },
        @{
            Key = 'undo'; Title = 'Undo a run'; Stage = 5
            Intro = 'Puts accounts back exactly as they were before a run, from that run''s backup file.'
            Steps = @(
                @{ Click = 'Browse'; Text = 'Pick the PreChange-Backup.json from the run''s folder in your reports folder.' },
                @{ Click = 'Preview'; Text = 'Shows what would be restored. Accounts the run never changed are left alone. Nothing is changed yet.' },
                @{ Click = 'Type ROLLBACK to confirm'; Text = 'Or tick the box, if you chose tick-box confirmations.' },
                @{ Click = 'Undo changes'; Text = 'Restores the accounts, re-checking each one first.' }
            )
            Tips = @('Undo covers address changes, sign-in names, routing changes, mailbox conversions, an added sign-in suffix (a suffix still in use is not removed) and the fixes made in How to fix. A deleted contact comes back as a new object with the same name, addresses and groups.')
        },
        @{
            Key = 'reports'; Title = 'Reports and tools'; Stage = -1
            Intro = 'Reports never change anything. Tools change one specific thing, with a preview and a confirmation.'
            Steps = @(
                @{ Click = 'Reports'; Text = 'Mail-enabled accounts, group members, mailboxes, permissions, environment readiness, sync status and mailbox moves. Each is saved as CSV in your reports folder.' },
                @{ Click = 'Build a report...'; Text = 'On the Migrate and Undo pages. Choose what to include, the columns, a status or text filter, the format (web page, PDF, Word, Excel or CSV), and a title and organization name for the heading.' },
                @{ Click = 'Convert'; Text = 'Converts mailboxes to shared or regular. It can be undone.' },
                @{ Click = 'Approve skipped items'; Text = 'For Microsoft 365 mailbox moves stuck in NeedsApproval. It cannot be undone.' }
            )
            Tips = @('Set your organization name once in Settings > Reports. It is shown above the title of every report you build.')
        },
        @{
            Key = 'trouble'; Title = 'If something looks wrong'; Stage = -1
            Intro = 'Most surprises are explained by the row itself.'
            Steps = @(
                @{ Click = 'How to fix...'; Text = 'On the Migrate page, select the row and click this. It covers every reason a row can be skipped.' },
                @{ Click = 'Show activity log'; Text = 'Bottom right. Everything the app did, with times. "Copy log" copies it and "Save log..." saves it as a file to send to whoever supports the tool.' },
                @{ Click = 'Run self-test'; Text = 'Top right. Checks the app itself against sample data.' },
                @{ Click = 'Undo a run'; Text = 'If a run went wrong, undo it with its backup file, then check again.' }
            )
            Tips = @('In Exchange Online a change can take a minute to show. Check again before undoing.', 'An unexpected error shows a message and keeps the window open. Details are saved in the app data folder (Settings > Data and files).')
        }
    )
}
