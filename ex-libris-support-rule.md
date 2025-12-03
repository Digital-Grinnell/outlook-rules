# Ex Libris Support Email Rule Workflow

This document describes how to create an Outlook email rule to automatically organize emails from Ex Libris Support based on case numbers.

## Goal

Automatically organize emails from "Ex Libris Support" that contain case number references (e.g., "case: 12345" or "case 12345") by moving them to `Inbox/Ex-Libris-Support/case-12345` folders.

## Important Limitation

**Outlook for Mac does not support automatic subfolder creation** through rules. The rule can move emails to a folder, but it cannot:
- Extract text from the email body or subject
- Dynamically create subfolders based on email content
- Use variables or patterns in folder names

## Recommended Workflow

Due to Outlook for Mac's limitations, you have three options:

### Option 1: Manual Subfolder Pre-creation (Recommended)

1. **Pre-create case-specific subfolders** whenever you receive a new case number
2. **Create separate rules** for each case number

#### Steps to Create a Rule for Each Case:

1. **Create the folder structure:**
   - In Outlook, right-click on your Inbox
   - Select "New Folder"
   - Create the folder: `Ex-Libris-Support`
   - Right-click on `Ex-Libris-Support`
   - Create a subfolder for each case, e.g., `case-12345`

2. **Create an email rule:**
   - Go to **Tools** > **Rules** (or **Outlook** > **Preferences** > **Rules** in some versions)
   - Click the **+** button to create a new rule
   - Name the rule: `Ex Libris - Case 12345` (replace with actual case number)

3. **Configure the rule conditions (When a new message arrives):**
   - Click **+** next to "When a new message arrives"
   - Select **From** > **contains** > Enter: `Ex Libris Support`
   - Click **+** to add another condition
   - Select **Subject** or **Body** > **contains** > Enter: `case: 12345` or `case 12345`
     - Note: You may need to create two variations if case numbers appear differently
   - Alternatively, use **Subject or Body** > **contains** > `case 12345` (without colon)
     - This will match both "case: 12345" and "case 12345"

4. **Configure the action (Do the following):**
   - Click **+** next to "Do the following"
   - Select **Move to folder**
   - Choose: `Inbox/Ex-Libris-Support/case-12345`

5. **Finalize the rule:**
   - Ensure **Enabled** is checked
   - Click **OK** to save the rule

6. **Repeat for each case number:**
   - Create new subfolders and rules for each new case as they arrive

#### Example Rule Configuration:

```
Rule Name: Ex Libris - Case 12345

When a new message arrives that meets ALL of the following conditions:
  From contains "Ex Libris Support"
  AND
  Subject or Body contains "case 12345"

Do the following:
  Move to folder "Inbox/Ex-Libris-Support/case-12345"
```

### Option 2: Single Folder with Manual Organization

If creating multiple rules is too cumbersome, use a simpler approach:

1. **Create a single folder:**
   - Create only: `Inbox/Ex-Libris-Support`

2. **Create one rule to move all Ex Libris emails:**
   - Go to **Tools** > **Rules**
   - Create a new rule: `Ex Libris - All Cases`
   - **Condition:** From contains `Ex Libris Support`
   - **Action:** Move to folder `Inbox/Ex-Libris-Support`

3. **Manually organize into subfolders:**
   - Periodically create case-specific subfolders
   - Manually move emails from the main folder to case-specific subfolders
   - Or use Outlook's search and filter features to find emails by case number

## Alternative: Using AppleScript (Advanced)

### Option 3: AppleScript Automation

For users comfortable with scripting, you can use AppleScript to achieve more dynamic folder organization:

1. **Create a base rule** to move Ex Libris emails to the `Ex-Libris-Support` folder
2. **Set up an AppleScript** that runs periodically to:
   - Scan emails in the `Ex-Libris-Support` folder
   - Extract case numbers using pattern matching
   - Create subfolders dynamically
   - Move emails to the appropriate subfolder

This approach requires:
- Knowledge of AppleScript
- Setting up a scheduled task (using macOS Automator or cron)
- Understanding of Outlook's AppleScript dictionary

Example AppleScript skeleton:
```applescript
tell application "Microsoft Outlook"
    set exLibrisFolder to folder "Ex-Libris-Support" of inbox
    set theMessages to messages of exLibrisFolder
    
    repeat with theMessage in theMessages
        set theSubject to subject of theMessage
        set theBody to plain text content of theMessage
        
        -- Extract case number using regular expression or text parsing
        -- Create subfolder if it doesn't exist
        -- Move message to subfolder
    end repeat
end tell
```

## Tips and Best Practices

1. **Test your rules:**
   - Right-click on an existing email from Ex Libris Support
   - Select **Apply Rule** to test if it moves to the correct folder

2. **Rule priority:**
   - Rules are evaluated in order from top to bottom
   - Use **Move Up/Down** to adjust rule priority if needed
   - Ensure more specific rules (with case numbers) are above more general rules

3. **Backup rules:**
   - Periodically export your rules via **Tools** > **Rules** > **Export Rules**
   - This allows you to restore rules if they're accidentally deleted

4. **Case number variations:**
   - If Ex Libris uses different formats (e.g., "Case: 12345", "CASE 12345", "Ticket #12345"), you may need to:
     - Add multiple conditions to a single rule (using OR logic)
     - Create separate rules for each variation

5. **Notification preferences:**
   - If you want to be notified when case-specific emails arrive, add an action:
     - **Display an alert** with custom text like "New Case 12345 email"
     - **Play a sound**

## Troubleshooting

### Rule not working:
- Verify the sender's email address exactly matches "Ex Libris Support"
- Check if the case number appears in the subject or body
- Ensure the destination folder exists
- Check rule is enabled and conditions are correct

### Multiple matches:
- If an email matches multiple rules, only the first matching rule will execute by default
- Each rule has a "Stop processing more rules" checkbox (enabled by default) that prevents subsequent rules from running
- For this use case, keep this option enabled to ensure each email is moved only once

### Missing emails:
- Check your **Junk Email** folder
- Verify sender is not blocked
- Ensure rule conditions are not too restrictive

## Summary

While Outlook for Mac cannot automatically create subfolders dynamically, you can:
1. **Pre-create folders and rules** for each case (Option 1 - most organized)
2. **Use a single folder** and manually organize (Option 2 - simpler)
3. **Implement AppleScript** for advanced automation (Option 3 - for advanced users)

Choose the option that best fits your workflow and technical comfort level.
