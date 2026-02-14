param(
    [Parameter(Mandatory=$true)]
    [string]$Sender
)

try {
    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace('MAPI')
    $inbox = $namespace.GetDefaultFolder(6)

    # Fast lookup using Restrict with exact email match
    $filter = "[SenderEmailAddress] = '$Sender'"
    $filtered = $inbox.Items.Restrict($filter)

    # Fallback: try DASL/SMTP filter
    if ($filtered.Count -eq 0) {
        $filter2 = "@SQL=urn:schemas:httpmail:fromemail = '$Sender'"
        $filtered = $inbox.Items.Restrict($filter2)
    }

    # Fallback: try sender name match (extract last name from email)
    if ($filtered.Count -eq 0) {
        $namePart = ($Sender -split '@')[0] -replace '[^a-zA-Z]', ' '
        $lastWord = ($namePart -split '\s+' | Select-Object -Last 1)
        if ($lastWord.Length -gt 2) {
            $filter3 = "@SQL=""urn:schemas:httpmail:fromname"" LIKE '%$lastWord%'"
            $filtered = $inbox.Items.Restrict($filter3)
        }
    }

    if ($filtered.Count -gt 0) {
        $filtered.Sort("[ReceivedTime]", $true)
        $email = $filtered.GetFirst()
        Write-Output "=== LATEST EMAIL ==="
        Write-Output "Subject: $($email.Subject)"
        Write-Output "From: $($email.SenderName) <$($email.SenderEmailAddress)>"
        Write-Output "Received: $($email.ReceivedTime)"
        Write-Output "---"
        Write-Output $email.Body
    } else {
        Write-Output "No emails found from '$Sender' in Inbox."
        Write-Output "Searching all folders..."

        $found = $false
        foreach ($store in $namespace.Folders) {
            foreach ($folder in $store.Folders) {
                try {
                    $results = $folder.Items.Restrict("[SenderEmailAddress] = '$Sender'")
                    if ($results.Count -gt 0) {
                        $results.Sort("[ReceivedTime]", $true)
                        $email = $results.GetFirst()
                        Write-Output "Found in folder: $($store.Name)/$($folder.Name)"
                        Write-Output "=== LATEST EMAIL ==="
                        Write-Output "Subject: $($email.Subject)"
                        Write-Output "From: $($email.SenderName) <$($email.SenderEmailAddress)>"
                        Write-Output "Received: $($email.ReceivedTime)"
                        Write-Output "---"
                        Write-Output $email.Body
                        $found = $true
                        break
                    }
                } catch {}
            }
            if ($found) { break }
        }

        if (-not $found) {
            Write-Output "No emails found from '$Sender' in any folder."
        }
    }
} catch {
    Write-Output "Error: $($_.Exception.Message)"
} finally {
    if ($outlook) {
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
    }
}
