# Claude Skills Setup
# Run this script to install custom commands globally for Claude Code.
# Re-run after adding new skills to the commands/ directory.

$repoDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$commandsSource = Join-Path $repoDir "commands"
$commandsTarget = Join-Path $env:USERPROFILE ".claude\commands"

# Set environment variable so commands can find scripts
[System.Environment]::SetEnvironmentVariable("CLAUDE_SKILLS_DIR", $repoDir, "User")
Write-Output "Set CLAUDE_SKILLS_DIR = $repoDir"

# Create target directory if needed
if (-not (Test-Path $commandsTarget)) {
    New-Item -ItemType Directory -Path $commandsTarget -Force | Out-Null
    Write-Output "Created $commandsTarget"
}

# Symlink each command file
$installed = 0
$skipped = 0
Get-ChildItem -Path $commandsSource -Filter "*.md" | ForEach-Object {
    $target = Join-Path $commandsTarget $_.Name

    # Remove existing symlink or file
    if (Test-Path $target) {
        Remove-Item $target -Force
    }

    # Create symlink
    try {
        New-Item -ItemType SymbolicLink -Path $target -Target $_.FullName -Force | Out-Null
        Write-Output "  Linked: $($_.Name)"
        $installed++
    } catch {
        # Fallback: copy if symlinks not available (no admin)
        Copy-Item $_.FullName $target -Force
        Write-Output "  Copied: $($_.Name) (symlink failed, used copy)"
        $installed++
    }
}

Write-Output ""
Write-Output "Done! $installed command(s) installed to $commandsTarget"
Write-Output "Restart Claude Code to use new /slash-commands."
