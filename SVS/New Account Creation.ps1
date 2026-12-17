#   Original Uno spreadsheet location
#https://shoptikalllc.sharepoint.com/sites/InformationTechnology/SVS/00%20IT%20Dept%20and%20PHB%20Items/UNO%20Spreadsheet%20and%20Desktop/Uno.xlsx?web=1

param(
    $ou,
    $fName,
    $lName,
    $officeNumber,
    $docEmailGroup,
    $cellNumber,
    $mInitial,
    $jobTitle,
    $dept,
    $mgr,
    $displayName
)

function GetRandomPassword {
    param (
        [Parameter(Mandatory)]
        [int] $length,
        [int] $amountOfNonAlphanumeric = 16
    )
    Add-Type -AssemblyName 'System.Web'
    return [System.Web.Security.Membership]::GeneratePassword($length, $amountOfNonAlphanumeric)
}

function GetManager {
    Read-Host $mgr
    forEach ($person in $allADUsers)    {
        if ($person.samAccountName -eq $mgr)    {
            $global:foundMgr = $true
            $mgrDN = $person.DistinguishedName
            $mgrDisplayName = $person.DisplayName
            $mgrMail = $person.Mail

            Add-Content -Path $outputFile -Value "Gathering Manager Information >>> $mgrDisplayName [$mgrDN] [$mgrMail] [$mgrSAN]"

            ### Building the New-ADUser command
            $global:psCommand += ' -Manager "' + $mgrDN + '"'
            $global:psCommandView += ' -Manager ' + [char]34 + $mgrDN + [char]34
        }
    }

    if (!$foundMgr) {
        Read-Host "46: Not Found"
    }
    else {
        Write-Host "49:"$global:psCommand
        Write-Host ""
        Write-Host "51:"$global:psCommandView
    }
}

$global:foundMgr = $false
$stopScript = $false

$excelFile = "C:\Scripts\Supporting Files\Uno.xlsx"
### Check to see if the data file is present
if (Test-Path -Path $excelFile -PathType Leaf) {
    $officeInfoSheetInfo = Import-Excel -Path $excelFile -WorksheetName "Office Information"
    $ousSheetInfo = Import-Excel -Path $excelFile -WorksheetName "OUs"

    ### Check to see if the OU parameter is identified
    if ($ou.Length -ne 0)   {
        $foundOU = $false
        ### Try to locate a corresponding OU location
        forEach ($line in $ousSheetInfo) {
            if ($ou -eq $line.Keyword) {
                ### Assigning the AD OU location
                $ouLoc = $line.'AD OU'
                $foundOU = $true
                Break
            }
        }

        ### If a corresponding OU location is found
        if ($foundOU)   {
            $inputFNameError = $false
            $inputLNameError = $false
            $inputOfficeNumberError = $false
            $inputDocEmailGroupError = $false
            $inputTelephoneNumberError = $false
            $inputJobTitleError = $false
            $inputDepartmentError = $false
            $inputManagerError = $false

            ### Check to see if the First Name parameter is NOT identified
            if ($fName.Length -eq 0)   {
                $stopScript = $true
                $inputFNameError = $true
            }

            ### Check to see if the Last Name parameter is NOT identified
            if ($lName.Length -eq 0)   {
                $stopScript = $true
                $inputLNameError = $true
            }

            switch -Regex ($ou) {
                '^(Corp)'    {
                    ### Check to see if the Job Title parameter is NOT identified
                    if ($jobTitle.Length -eq 0)   {
                        $stopScript = $true
                        $inputJobTitleError = $true
                    }

                    ### Check to see if the Department parameter is NOT identified
                    if ($dept.Length -eq 0)   {
                        $stopScript = $true
                        $inputDepartmentError = $true
                    }

                    ### Check to see if the Manager parameter is NOT identified
                    if ($mgr.Length -eq 0)   {
                        $stopScript = $true
                        $inputManagerError = $true
                    }
                }
                '^(Doc)'    {
                    ### Check to see if the Doc Email Group parameter is NOT identified
                    if ($officeNumber.Length -eq 0)   {
                        $stopScript = $true
                        $inputOfficeNumberError = $true
                    }

                    ### Check to see if the Doc Email Group parameter is NOT identified
                    if ($docEmailGroup.Length -eq 0)   {
                        $stopScript = $true
                        $inputDocEmailGroupError = $true
                    }

                    ### Check to see if the Cell Number parameter is NOT identified
                    if ($cellNumber.Length -eq 0)   {
                        $stopScript = $true
                        $inputTelephoneNumberError = $true
                    }

                    ### Check to see if the Manager parameter is NOT identified
                    if ($mgr.Length -eq 0)   {
                        $stopScript = $true
                        $inputManagerError = $true
                    }
                }
                '^(OfficeM|OfficeU)'    {
                    ### Check to see if the Doc Email Group parameter is NOT identified
                    if ($officeNumber.Length -eq 0)   {
                        $stopScript = $true
                        $inputOfficeNumberError = $true
                    }

                }
            }

            if (!$stopScript)   {
                switch -Regex ($ou) {
                    '^(Corp)'    {
                        ### Assigning all the default variables
                        $address = "118 Cass Ave"
                        $addCity = "Mt. Clemens"
                        $addState = "MI"
                        $addZip = "48043"
                        $adPrimaryOffice = "Corporate - Mt Clemens"
                        $homeParentDir = "\\p-cor-nas-n-01.svsvision.com\users\"
                        $homeDrive = "P:"
                        $scriptPath = "SVS-Logon.vbs"
                    }
                    '^(Doc)'    {
                        ### Assigning all the default variables
                        $homeDir = $null
                        $homeDrive = $null
                        $scriptPath = $null
                        ### Check to see if the Job Title parameter is NOT identified
                        if ($jobTitle.Length -eq 0)   {
                            $jobTitle = "O.D."
                        }

                        ### Check to see if the Department parameter is NOT identified
                        if ($dept.Length -eq 0)   {
                            $dept = "Professional Services"
                            ### Assigning all the default variables
                        }

                        ### Check to see if the Office Number parameter is NOT identified
                        if ($officeNumber.Length -eq 0)   {
                            $stopScript = $true
                            $inputOfficeNumberError = $true
                        }
                    }
                    '^(OfficeM|OfficeU)'    {
                        ### Assigning all the default variables
                        $homeDir = $null
                        $homeDrive = $null
                        $scriptPath = $null
                        ### Check to see if the Job Title parameter is NOT identified
                        if ($jobTitle.Length -eq 0)   {
                            if ($ou -eq "OfficeM")    {
                                $jobTitle = "Office Manager"
                            }
                            else    {
                                $jobTitle = "Optician"
                            }
                        }

                        ### Check to see if the Department parameter is NOT identified
                        if ($dept.Length -eq 0)   {
                            $dept = "Retail"
                        }

                        ### Check to see if the Office Number parameter is NOT identified
                        if ($officeNumber.Length -eq 0)   {
                            $stopScript = $true
                            $inputOfficeNumberError = $true
                        }
                    }
                }

                $currentMonth = Get-Date -Format "MM"
                $currentYear = Get-Date -Format "yyyy"
                $currentDate = Get-Date -Format "dd"
                $currentHour = Get-Date -Format "HH"
                $currentMinute = Get-Date -Format "mm"
                $currentSecond = Get-Date -Format "ss"
                $currentDateTime = "$currentYear-$currentMonth-$currentDate" + "_" + "$currentHour.$currentMinute.$currentSecond"

                ### Generating the Name/Display Name value
                if ($mInitial.Length -ne 0)   {
                    $outputFile = "C:\Scripts\Output\$fName $mInitial $lName $currentDateTime.txt"
                }
                else    {
                    $outputFile = "C:\Scripts\Output\$fName $lName $currentDateTime.txt"
                }

                Add-Content -Path $outputFile -Value " $currentDateTime >>> Starting New Hire with the following inputted values:"
                Add-Content -Path $outputFile -Value ""
                Add-Content -Path $outputFile -Value "(Required) OU = $ou"
                Add-Content -Path $outputFile -Value "(Required) First Name = $fName"
                Add-Content -Path $outputFile -Value "(Required) Last Name = $lName"
                Add-Content -Path $outputFile -Value "(Required) Office Number(s) = $officeNumber"

                if ($ou -eq "Doc")    {
                    Add-Content -Path $outputFile -Value "(Required) Doc Email Group = $docEmailGroup"
                    Add-Content -Path $outputFile -Value "(Required) Telephone Number = $cellNumber"
                }
                else    {
                    Add-Content -Path $outputFile -Value "(Ignored) Doc Email Group = $docEmailGroup"
                    Add-Content -Path $outputFile -Value "(Optional) Telephone Number = $cellNumber"
                }

                Add-Content -Path $outputFile -Value "(Optional) Middle Initial = $mInitial"
                Add-Content -Path $outputFile -Value "(Optional) Job Title = $jobTitle"
                Add-Content -Path $outputFile -Value "(Optional) Department = $dept"

                if ($ou -eq "Corp" -Or $ou -eq "Doc")    {
                    Add-Content -Path $outputFile -Value "(Required) Manager SAN = $mgr"
                }
                else {
                    Add-Content -Path $outputFile -Value "(Optional) Manager SAN = $mgr"
                }

                Add-Content -Path $outputFile -Value "(Optional) Display Name = $displayName"
                Add-Content -Path $outputFile -Value ""

                Add-Content -Path $outputFile -Value "Creating all values to create account"
                Add-Content -Path $outputFile -Value "====================================="

                ### Getting all current AD User Accounts
                $allADUsers = Get-ADUser -Filter * -Properties *

                ### Generating Random Password
                $chars = [char[]]'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%^&*'
                $password = -join (1..16 | ForEach-Object { Get-SecureRandom -InputObject $chars })
                Add-Content -Path $outputFile -Value "Generating Random Password >>> $password"
                $securePW = ConvertTo-SecureString $password -AsPlainText -Force

                ### Assigning/Generating Name/Display Name
                if (!$displayName)  {
                    if ($mInitial.Length -eq 0)   {
                        $name = "$fName $lName"
                    }
                    else    {
                        $name = "$fName $mInitial $lName"
                    }
                    $displayName = $name
                    Add-Content -Path $outputFile -Value "Generating Name/Display Name >>> $name"
                }
                else    {
                    $name = $displayName
                    Add-Content -Path $outputFile -Value "Assigning Name/Display Name >>> $name"
                }

                ### Generating SamAccountName
                $firstChar = $fName.Substring(0,1)
                $lowerCaseF = $firstChar.ToLower()

                $lNameReplace = $lName -replace '[^a-z-]', ''
                $lowerCaseL = $lNameReplace.ToLower()

                if ($mInitial.Length -ne 0)   {
                    $firstM = $mInitial -replace '[^a-z-]', ''
                    $lowerCaseM = $firstM.ToLower()
                    $samAccountName = $lowerCaseF + $lowerCaseM + $lowerCaseL
                }
                else    {
                    $samAccountName = $lowerCaseF + $lowerCaseL
                }

                Add-Content -Path $outputFile -Value "Generating SamAccountName >>> $samAccountName"

                ### Building the New-ADUser command
                $global:psCommand = 'New-ADUser -samAccountName "' + $samAccountName + '" -GivenName "' + $fName + '" -Surname "' + $lName + '" -Path "' + $ouLoc + '" -Title "' + $jobtitle + '" -Description "' + $jobTitle + '" -Department "' + $dept + '"'
                $global:psCommand += ' -AccountPassword $securePW'
                $global:psCommandView = 'New-ADUser -samAccountName ' + [char]34 + $samAccountName + [char]34 + ' -GivenName ' + [char]34 + $fName + [char]34 + ' -Surname ' + [char]34 + $lName + [char]34 + ' -Path ' +[char]34 + $ouLoc + [char]34 + ' -Title ' +[char]34 + $jobtitle + [char]34 + ' -Description ' +[char]34 + $jobTitle + [char]34 + ' -Department ' +[char]34 + $dept + [char]34
                $global:psCommandView += ' -AccountPassword (ConvertTo-SecureString ' + [char]34 + $password + [char]34 + ' -AsPlainText -Force)'

                if ($mInitial.Length -ne 0)   {
                    ### Building the New-ADUser command
                    $global:psCommand += ' -Initials "' + $mInitial + '"'
                    $global:psCommandView += ' -Initials ' + [char]34 + $mInitial + [char]34
                }

                ### Building the New-ADUser command
                $global:psCommand += ' -Name "' + $name + '" -DisplayName "' + $displayName + '"'
                $global:psCommandView += ' -Name ' + [char]34 + $name + [char]34 + ' -DisplayName ' + [char]34 + $displayName + [char]34

                ### Generating UserPrincipalName
                $upn = "$samAccountName@svsvision.com"
                Add-Content -Path $outputFile -Value "Generating UserPrincipalName >>> $upn"

                ### Building the New-ADUser command
                $global:psCommand += ' -UserPrincipalName "' + $upn + '" -EmailAddress "' + $upn + '"'
                $global:psCommandView += ' -UserPrincipalName ' + [char]34 + $upn + [char]34 + ' -EmailAddress ' + [char]34 + $upn + [char]34

                ### Assinging Primary Office/Secondary Office(s)
                $tempOfficeSplit = $officeNumber.Split("/")
                $primaryOffice = $tempOfficeSplit[0]

                if ($ou -eq "Doc" -Or $ou -eq "OfficeM" -Or $ou -eq "OfficeU")  {
                    if ($primaryOffice.Length -eq 1)   {
                        $adPrimaryOffice = "500" + $primaryOffice
                    }
                    else    {
                        $adPrimaryOffice = "50" + $primaryOffice
                    }
                }

                Add-Content -Path $outputFile -Value "Generating Primary Office Number>>> $adPrimaryOffice"

                ### Building the New-ADUser command
                $global:psCommand += ' -Office "' + $adPrimaryOffice + '"'
                $global:psCommandView += ' -Office ' + [char]34 + $adPrimaryOffice + [char]34

                if ($tempOfficeSplit.Length -gt 1)   {
                    for ($i = 1; $i -lt $tempOfficeSplit.Count; $i++) {
                        $tempValue = $tempOfficeSplit[$i]
                        Add-Content -Path $outputFile -Value "Generating Secondary Office Number >>> $tempValue"
                    }
                }

                ### Generating Company Value and Department Value
                if ($ou -ne "SKO")  {
                    $company = "SVS Vision"

                    switch -Regex ($ou) {
                        '^(Doc)'    {
                        }
                        '^(OfficeM|OfficeU)'    {
                        }
                    }
                }
                else    {
                    $company = "Shopko"
                }

                Add-Content -Path $outputFile -Value "Generating Company Name >>> $company"

                ### Building the New-ADUser command
                $global:psCommand += ' -Company "' + $company + '"'
                $global:psCommandView += ' -Company ' + [char]34 + $company + [char]34

                ### Generating Country Values
                $country = "US"
                $countryCode = 840
                $countryDisplayName = "United States"
                Add-Content -Path $outputFile -Value "Generating Country Abbreviation >>> $country"
                Add-Content -Path $outputFile -Value "Generating Country Code >>> $countryCode"
                Add-Content -Path $outputFile -Value "Generating Country Name >>> $countryDisplayName"

                ### Building the New-ADUser command
                $global:psCommand += ' -Country "' + $country + '"'
                $global:psCommandView += ' -Country ' + [char]34 + $country + [char]34

                if ($otherAttributes.Length -eq 0)   {
                    $otherAttributes = '@{co = "United States"; countryCode = 840'
                }
                else    {
                    $otherAttributes = '; co = "United States"; countryCode = 840'
                }

                Add-Content -Path $outputFile -Value "Gathering OU Location >>> $ouLoc"

                ### Performing specific functions for each identifed OU
                if ($ou -eq "OfficeM" -Or $ou -eq "OfficeU")   {
                    ### Searching the Office Info tab for the assigned store information
                    forEach ($line in $officeInfoSheetInfo) {
                        ### If the Primary Office value matches the Primary Office in the data sheet
                        if ($primaryOffice -eq $line.'Office #')   {
                            ### Gathering Complete Address
                            $addNumber = $line.Address
                            $addStreet = $line.Street
                            $address = "$addNumber $AddStreet"
                            $addCity = $line.City
                            $addState = $line.State
                            $addZip = $line.Zip
                            Add-Content -Path $outputFile -Value "Generating Street Address >>> $address"
                            Add-Content -Path $outputFile -Value "Gathering City >>> $addCity"
                            Add-Content -Path $outputFile -Value "Gathering State >>> $addState"
                            Add-Content -Path $outputFile -Value "Gathering Zip >>> $addZip"

                            ### Building the New-ADUser command
                            $global:psCommand += ' -StreetAddress "' + $address + '" -City "' + $addCity + '" -State "' + $addState + '" -PostalCode "' +$addZip + '"'
                            $global:psCommandView += ' -StreetAddress ' + [char]34 + $address + [char]34 + ' -City ' + [char]34 + $addCity + [char]34 + ' -State ' + [char]34 + $addState + [char]34 + ' -PostalCode ' + [char]34 + $addZip + [char]34

                            ### Gathering the Telephone Number
                            if ($cellNumber.Length -eq 0)   {
                                $telephoneNumber = $line.'Main Number'
                                Add-Content -Path $outputFile -Value "Gathering Telephone Number >>> $telephoneNumber"
                            }
                            else    {
                                $telephoneNumber = $cellNumber
                                Add-Content -Path $outputFile -Value "Assigning Telephone Number >>> $telephoneNumber"
                            }

                            ### Building the New-ADUser command
                            $global:psCommand += ' -OfficePhone "' + $telephoneNumber
                            $global:psCommandView += ' -OfficePhone ' + [char]34 + $telephoneNumber + [char]34

                            $mgrLvl = $null
                            $mgrSAN = $null

                            ### Gathering the assigned Store Manager
#                            $mgrName = $line.'Mgr SamAccountName'

                            ### Gathering the assigned District/Market Number
                            $districtNumber = $line.'District/Market #'

                            ### Finding the correct Manager based upon the Manager Name, Asst. Manager or District Manager columns
                            if ($ou -eq "OfficeU")   {
                                $mgrLvl = "Store Manager"
                                $mgrSAN = $line.'Mgr SamAccountName'
                                $foundMgrName = $false
                                forEach ($person in $allADUsers)    {
                                    if ($mgrName -eq $person.samAccountName)   {
                                        $foundMgrName = $true
                                        Break
                                    }
                                }

                                if ($mgrName.Length -eq 0 -Or !$foundMgrName)   {
                                    $mgrLvl = "Asst. Manager"
                                    $mgrSAN = $line.'AMgr SamAccountName'
                                    forEach ($person in $allADUsers)    {
                                        if ($mgrSAN -eq $person.samAccountName)   {
                                            $foundMgrName = $true
                                            Break
                                        }
                                    }

                                    if ($mgrName.Length -eq 0 -Or !$foundMgrName)   {
                                        $mgrLvl = "District Manager"
                                        $mgrSAN = $line.'DM SamAccountName'
                                        forEach ($person in $allADUsers)    {
                                            if ($mgrSAN -eq $person.samAccountName)   {
                                                Break
                                            }
                                        }
                                    }
                                }
                            }
                            elseIf  ($ou -eq "OfficeM")  {
                                $mgrLvl = "District Manager"
                                $mgrSAN = $line.'DM SamAccountName'
                                forEach ($person in $allADUsers)    {
                                    if ($mgrSAN -eq $person.samAccountName)   {
                                        $foundMgrName = $true
                                        Break
                                    }
                                }
                            }

                            if ($null -ne $mgrLvl)  {
                                $mgrProps = Get-ADUser -Identity $mgrSAN -Properties *
                                $mgrDN = $mgrProps.DistinguishedName
                                $mgrMail = $mgrProps.Mail
                                Add-Content -Path $outputFile -Value "Gathering Manager >>> ($mgrLvl) $mgrName [$mgrDN] [$mgrMail]"

                                ### Building the New-ADUser command
                                $global:psCommand += '" -Manager "' + $mgrDN +'"'
                                $global:psCommandView += ' -Manager ' + [char]34 + $mgrDN + [char]34
                            }
                            else    {
                                Add-Content -Path $outputFile -Value "Gathering Manager >>> No Valid Manager Found"
                            }
                        }
                    }
                    Read-Host "504: Check Manager"
                }
                elseIf ($ou -eq "Corp") {
                    Add-Content -Path $outputFile -Value "Generating Street Address >>> $address"
                    Add-Content -Path $outputFile -Value "Generating City >>> $addCity"
                    Add-Content -Path $outputFile -Value "Generating State >>> $addState"
                    Add-Content -Path $outputFile -Value "Generating Zip >>> $addZip"

                    $homeDir = $homeParentDir + $samAccountName
                    Add-Content -Path $outputFile -Value "Generating Home Directory >>> $homeDir"
                    Add-Content -Path $outputFile -Value "Generating Home Drive >>> $homeDrive"
                    Add-Content -Path $outputFile -Value "Generating Script Path >>> $scriptPath"

                    ### Building the New-ADUser command
                    $global:psCommand += ' -HomeDirectory "' + $homeDir + '"' + ' -HomeDrive "' + $homeDrive + '"' + ' -ScriptPath "' + $scriptPath + '"'
                    $global:psCommandView += ' -HomeDirectory ' + [char]34 + $homeDir + [char]34 + ' -HomeDrive ' + [char]34 + $homeDrive + [char]34 + ' -ScriptPath ' + [char]34 + $scriptPath + [char]34
                    $global:psCommand += ' -StreetAddress "' + $address + '" -City "' + $addCity + '" -State "' + $addState + '" -PostalCode "' +$addZip + '"'
                    $global:psCommandView += ' -StreetAddress ' + [char]34 + $address + [char]34 + ' -City ' + [char]34 + $addCity + [char]34 + ' -State ' + [char]34 + $addState + [char]34 + ' -PostalCode ' + [char]34 + $addZip + [char]34

                    $telephoneNumber = $cellNumber
                    if ($telephoneNumber.Length -ne 0)  {
                        ### Building the New-ADUser command
                        $global:psCommand += ' -OfficePhone "' + $telephoneNumber +'"'
                        $global:psCommandView += ' -OfficePhone ' + [char]34 + $telephoneNumber + [char]34
                    }

                    ### Getting the Manager information
                    GetManager
#                    Write-Host "525:"$mgrInfo
#                    Write-Host "525:"$global:psCommand
#                    Write-Host ""
#                    Read-Host "527:"$global:psCommandView

                }
                elseIf ($ou -eq "Doc")    {
                    ### Gathering the Telephone Number
                    $telephoneNumber = $cellNumber
                    Add-Content -Path $outputFile -Value "Assigning Telephone Number >>> $telephoneNumber"

                    ### Building the New-ADUser command
                    $global:psCommand += ' -OfficePhone "' + $telephoneNumber + '"'
                    $global:psCommandView += ' -OfficePhone ' + [char]34 + $telephoneNumber + [char]34

                    $addNumber = $null
                    $addStreet = $null
                    $address = $null
                    $addCity = $null
                    $addState = $null
                    $addZip = $null
                    $mgrName = $null
                    $mgrMail = $null
                    $mgrDN = $null

                    ### Getting the Manager information
                    GetManager
                }

                Read-Host "562:"$foundMgr
                if ($foundMgr) {
                    ### Building the New-ADUser command
                    if ($otherAttributes.Length -ne 0)  {
                        $otherAttributes += "}"
                        $global:psCommand += ' -OtherAttribute ' + $otherAttributes + ' -ChangePasswordAtLogon $true -Enabled $true'
                        $global:psCommandView += ' -OtherAttributes ' + $otherAttributes + ' -ChangePasswordAtLogon $true -Enabled $true'
                    }

                    Add-Content -Path $outputFile -Value ""
                    Add-Content -Path $outputFile -Value "Attempting to run the following command:"
                    Add-Content -Path $outputFile -Value $global:psCommandView

                    Read-Host "579: Check Log File"
#                    Write-Host "Command: [$global:psCommand]" -ForegroundColor Yellow
                    Invoke-Expression -Command $global:psCommand
                }
                else    {
                    Clear-Host
                    Write-Host "Please review the following error(s):" -ForegroundColor Red
                    Write-Host
                    Write-Host "The '" -ForegroundColor Green -NoNewline
                    Write-Host "Manager" -ForegroundColor Yellow -NoNewline
                    Write-Host "' value did not match a value in Active directory" -ForegroundColor Green
                    Write-Host
                }
            }
            else    {
                Clear-Host
                Write-Host "Please review the following error(s):" -ForegroundColor Red
                Write-Host

                if ($inputFNameError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "First Name" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputLNameError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Last Name" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputOfficeNumberError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Office Number" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputDocEmailGroupError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Doc Email Group" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputTelephoneNumberError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Telephone Number" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputJobTitleError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Job Title" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputDepartmentError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Department" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                if ($inputManagerError)   {
                Write-Host "The '" -ForegroundColor Green -NoNewline
                Write-Host "Manager" -ForegroundColor Yellow -NoNewline
                Write-Host "' value is not present" -ForegroundColor Green
                }

                Write-Host
            }
        }
        ### If a corresponding OU location is NOT found
        else    {
            Clear-Host
            Write-Host "Please review the following error(s):" -ForegroundColor Red
            Write-Host
            Write-Host "The '" -ForegroundColor Green -NoNewline
            Write-Host "OU" -ForegroundColor Yellow -NoNewline
            Write-Host "' parameter does not match any corresponding value on the data sheet" -ForegroundColor Green
            Write-Host
        }
    }
    ### Process this code of the OU parameter in NOT identified
    else    {
        Clear-Host
        Write-Host "Please review the following error(s):" -ForegroundColor Red
        Write-Host
        Write-Host "The '" -ForegroundColor Green -NoNewline
        Write-Host "OU" -ForegroundColor Yellow -NoNewline
        Write-Host "' parameter cannot be empty" -ForegroundColor Green
        Write-Host
    }
}
### Process this code if the data file is NOT present
else    {   ### File Not Found
    Clear-Host
    Write-Host "Please review the following error(s):" -ForegroundColor Red
    Write-Host
    Write-Host "The '" -ForegroundColor Green -NoNewline
    Write-Host "Uno.xls" -ForegroundColor Yellow -NoNewline
    Write-Host "' file cannot be found" -ForegroundColor Green
    Write-Host
}
