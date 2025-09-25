function Update-ADGroupFromXLSX {
    param (
        [Parameter(Mandatory=$True)]$ADgroup,
        [Parameter(Mandatory=$True)]$XLSXPath,
        $WorksheetName,
        $HeaderName = "email"
    )

    #Module dependant for function to run
    $Modules = "ImportExcel"

    #Installs and imports required modules
    ForEach ($Module in $Modules) {
        if (-not (Get-Module -Name "$Module" -ListAvailable)) {
            Write-Host "Module '$Module' is not installed. Installing..."
            Install-Module -Name "$Module" -Scope CurrentUser -Force
            Import-Module "$Module"
        } else {
            continue
        }
    }

    #Import XLSX for use
    $InputData = Import-Excel -Path $XLSXPath -WorkSheetname $WorksheetName

    $Credential = Get-Credential

    #Checks imported data for keys with null values and reports issue line prior to sanitization to ensure no data is missed
    for ($i = 0; $i -lt $InputData.Count; $i++) {          
        if ($($InputData[$i]) | Where-Object {$_.PSObject.Properties.Value -contains $null -or $_.PSObject.Properties.Value -contains ""}) {
        Write-Error "Error on line $($i+2). Manually check sheet and verify the field wasn't missed on data entry. Script is disregarding this field." -ErrorAction SilentlyContinue
        $ErrorLines += $($i+2)
        }
    }

    #Sanitizes input data prior to execution if errors are detected
    if ($ErrorLines.count -gt 0) {
        $InputData = $InputData | Where-Object {$_.PSObject.Properties.Value -notcontains $null -and $_.PSObject.Properties.Value -notcontains ""}
    }

    #Gets existing membership of AD Group for comparison
    $GroupUsers = Get-ADGroupMember -Identity "$ADGroup" | Where-Object {$_.ObjectClass -eq "user"} | Get-ADUser -Properties DisplayName, EmailAddress

    #Compares the input data to the users in group for execution
    $Comparisons = Compare-Object $InputData.email $GroupUsers.EmailAddress -IncludeEqual

    #Prepares empty hashtable to store the user and action taken in loop below
    $Actions = @()

    #Loops through each comparison and takes action based on whether user needs to be added or removed
    ForEach ($Comparison in $Comparisons) {
        $Side = $Comparison.SideIndicator
        $Email = $Comparison.InputObject

        #Uses email address to get SAMAccountName to use for addition to the group
        $User = Get-ADuser -Filter {EmailAddress -eq $Email} -Properties Name, SID, EmailAddress

        switch ($Side) {
            "<=" {
                write-host "$($User.Name): added" -ForegroundColor Green
                Add-ADGroupMember -Identity $ADgroup -Members $User.SamAccountName -credential $credential -Confirm:$false
                $Output = [PSCustomObject]@{
                    User = $Email
                    Action = 'Added'
                }
            }
            "=>" {
                write-host "$($User.Name): removed" -ForegroundColor Red
                Remove-ADGroupMember -Identity $ADgroup -Members $User.SamAccountName -credential $credential -Confirm:$false
                $Output = [PSCustomObject]@{
                    User = $Email
                    Action = 'Removed'
                }
            }
            "==" {
                write-host "$($User.Name): Unchanged" -ForegroundColor Blue
                $Output = [PSCustomObject]@{
                    User = $Email
                    Action = 'Unchanged'
                }
            }
        }
        $Actions += $Output
    }

    if ($ErrorLines.count -gt 0) {
        Write-Error "Detected $($ErrorLines.count) on the following lines: '$ErrorLines'. Please manually verify that these are empty rows, else it could indicate an issue with data entry."
    }

    $TimeStamp = Get-Date -Format "HH-mm-dd-MM"

    $ExportPath = $Env:TEMP + '\' + $TimeStamp + '-GroupUpdate.csv'

    $Added = ($Actions.action | Where-Object {$_ -eq "Added"}).count
    $Removed = ($Actions.action | Where-Object {$_ -eq "Removed"}).count
    $Unchanged = ($Actions.action | Where-Object {$_ -eq "Unchanged"}).count

    Write-Host "Total Users Added: $Added" -ForegroundColor Green
    Write-Host "Total Users Removed: $Removed" -ForegroundColor Red
    Write-Host "Total Users Unchanged: $Unchanged" -ForegroundColor Red

    Write-Host "Exporting CSV of results to filepath: $ExportPath"

    $Actions | Export-CSV -path $ExportPath
}
