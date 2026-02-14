# Get Email from Outlook

Retrieve the latest email from a specified sender using Outlook.

## Usage
The user will provide a sender email address as an argument. If no argument is provided, ask for one.

## Instructions

1. Determine the sender email address from the user's argument: `$ARGUMENTS`
2. Run the PowerShell script to retrieve the email:

```
powershell.exe -ExecutionPolicy Bypass -File "$CLAUDE_SKILLS_DIR\scripts\get_outlook_email.ps1" -Sender "<sender_email>"
```

If `$CLAUDE_SKILLS_DIR` is not set, look for the script at:
- `c:\Users\uswashamad\claude-skills\scripts\get_outlook_email.ps1`

3. Display the results to the user in a clean format:
   - Subject
   - From (name and email)
   - Received date/time
   - Body text

4. If no emails are found, inform the user and suggest checking the sender address or that the email may be in a subfolder.

5. If the script errors out, try running the PowerShell commands inline as a fallback using the Outlook COM Restrict method.
