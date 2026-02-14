# claude-skills

Reusable skills for Claude Code. Includes custom slash commands and supporting scripts.

## Quick Start

```powershell
git clone https://github.com/awashnest/claude-skills.git
cd claude-skills
powershell -ExecutionPolicy Bypass -File setup.ps1
```

Restart Claude Code. Your commands are now available globally.

## Available Commands

| Command | Description |
|---------|-------------|
| `/get-email <sender>` | Retrieve the latest Outlook email from a sender |

## Adding a New Skill

1. Create a markdown file in `commands/` (e.g., `commands/my-skill.md`)
   - The filename (minus `.md`) becomes the slash command name
   - Write instructions telling Claude how to perform the task
2. Optionally add supporting scripts in `scripts/`
3. Re-run `setup.ps1` to install the new command

### Command file template

```markdown
# Skill Name

Brief description.

## Instructions

1. Step-by-step instructions for Claude to follow
2. Reference scripts with: `$CLAUDE_SKILLS_DIR\scripts\your-script.ps1`
```

## Structure

```
commands/    -> Markdown files that become /slash-commands
scripts/     -> Supporting scripts (PowerShell, Python, etc.)
setup.ps1    -> Installs commands to ~/.claude/commands/
```
