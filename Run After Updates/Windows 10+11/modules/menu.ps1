function Show-AutomationMenu {

    Clear-Host

    Write-Host "===================================" -ForegroundColor Cyan
    Write-Host " Windows Automation"
    Write-Host "===================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "1. Install Packages"
    Write-Host "2. Battery Test"
    Write-Host "3. Get System Info And Create Reports"
    Write-Host "4. Run Everything"
    Write-Host "0. Exit"
    Write-Host ""

    Write-Host "Select an option: " -NoNewline
    $choice = Read-MenuChoice -ValidChoices (0..4)
    switch ($choice) {
        
        '0' {
            return
        }

        '1' {
            return @{
                Packages = $true
                Battery  = $false
                SysInfo  = $false
            }
        }

        '2' {
            return @{
                Packages = $false
                Battery  = $true
                SysInfo  = $false
            }
        }

        '3' {
            return @{
                Packages = $false
                Battery  = $false
                SysInfo  = $true
            }
        }

        '4' {
            return @{
                Packages = $true
                Battery  = $true
                SysInfo  = $true
            }
        }

        default {
            return $null
        }
    }
}
function Read-MenuChoice {
    param(
        [int[]]$ValidChoices
    )

    do {
        $key = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
        $choice = [int]::Parse($key.Character.ToString())
    }
    until ($ValidChoices -contains $choice)

    Write-Host $choice

    return $choice
}