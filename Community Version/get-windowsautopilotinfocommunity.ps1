<#PSScriptInfo
.VERSION 5.0.17
.GUID 39efc9c5-7b51-4d1f-b650-0f3818e5327a
.AUTHOR AndrewTaylor forked from the original by the legend who is Michael Niehaus
.COMPANYNAME
.COPYRIGHT GPL
.TAGS intune endpoint MEM autopilot
.LICENSEURI https://github.com/andrew-s-taylor/WindowsAutopilotInfo/blob/main/LICENSE
.PROJECTURI https://github.com/andrew-s-taylor/WindowsAutopilotInfo/community
.ICONURI
.EXTERNALMODULEDEPENDENCIES
.REQUIREDSCRIPTS
.EXTERNALSCRIPTDEPENDENCIES
.RELEASENOTES
v1.0.1 - Added support to update group tag on existing devices
v1.0.2 - Updated logic used to update group tag on existing devices [lines 1982-1990, 2058-2060]
v1.0.3 - Bug Fix
v1.0.4 - Suppressed error when importing modules if in use
v2.0.0 - Added Intune Wipe and Sysprep Parameters
v3.0.0 - Support added for v2 Graph SDK
v3.0.3 - Authentication fixes
v3.0.4 - Wipe fix
v3.0.5 - Added support for pre-provisioning
v4.0.0 - Added support to delete existing devices
v4.0.1 - Import Module fix
v4.0.2 - Code Signed!!
v4.0.3 - Timestamp fix
v4.0.4 - Updated devices grab
v4.0.5 - Added newdevice parameter for quicker imports
v4.0.6 - Region fix
v4.0.7 - Added ChangePK switch
v4.0.8 - Added logic around the sync command & Added AutoIt script for pre-prov
v4.0.9 - Extended sync timeout
v4.0.10 - Added array for group
v4.0.11 - Added cert based MsGraph connection
v5.0.0 - Added support for device identifiers
v5.0.2 - Removed dots and commas from make and model
v5.0.3 - Removed Group and GroupMember scopes if add to group not selected
v5.0.4 - Switched from Graph Groups module to raw requests
v5.0.5 - Groups fix
v5.0.6 - Don't display Entra ID token; don't prompt if -Force is specified
v5.0.7 - Re-written update/delete to stop grabbing all devices
v5.0.8 - Added certificate authentication
v5.0.9 - Another groups fix, use name instead of ID for lookup
v5.0.10 - Removed an unused variable to trigger error for devices in another tenant
v5.0.11 - Added new permissions
v5.0.12 - WAM fix
v5.0.13 - WAM Update
v5.0.14 - Update device fix from Manel Rodero on bsky
v5.0.15 - Yet another WAM fix
v5.0.16 - Fixed sync bug and added Graph disconnect
v5.0.17 - Added -QRCode to show the hardware hash, group tag, assigned user, computer name and groups as QR codes for the Autopilot Companion App
v5.0.17 - Fixed per-device serial handling on re-import and wipe, safer delete order, group membership, timeouts, JSON escaping, certificate subject name sign-in and removed Graph module version cap
#>

<#
.SYNOPSIS
Retrieves the Windows AutoPilot deployment details from one or more computers - Community Version
GPL LICENSE
Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:
The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.
THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
.DESCRIPTION
This script uses WMI to retrieve properties needed for a customer to register a device with Windows Autopilot. Note that it is normal for the resulting CSV file to not collect a Windows Product ID (PKID) value since this is not required to register a device. Only the serial number and hardware hash will be populated.
.PARAMETER Name
The names of the computers. These can be provided via the pipeline (property name Name or one of the available aliases, DNSHostName, ComputerName, and Computer).
.PARAMETER OutputFile
The name of the CSV file to be created with the details for the computers. If not specified, the details will be returned to the PowerShell
pipeline.
.PARAMETER Append
Switch to specify that new computer details should be appended to the specified output file, instead of overwriting the existing file.
.PARAMETER Credential
Credentials that should be used when connecting to a remote computer (not supported when gathering details from the local computer).
.PARAMETER Partner
Switch to specify that the created CSV file should use the schema for Partner Center (using serial number, make, and model).
.PARAMETER GroupTag
An optional tag value that should be included in a CSV file that is intended to be uploaded via Intune (not supported by Partner Center or Microsoft Store for Business).
.PARAMETER AssignedUser
An optional value specifying the UPN of the user to be assigned to the device. This can only be specified for Intune (not supported by Partner Center or Microsoft Store for Business).
.PARAMETER Online
Add computers to Windows Autopilot via the Intune Graph API
.PARAMETER AssignedComputerName
An optional value specifying the computer name to be assigned to the device. This can only be specified with the -Online switch and only works with AAD join scenarios.
.PARAMETER AddToGroup
Specifies the name of the Entra group that the new device should be added to.
.PARAMETER Assign
Wait for the Autopilot profile assignment. (This can take a while for dynamic groups.)
.PARAMETER Reboot
Reboot the device after the Autopilot profile has been assigned (necessary to download the profile and apply the computer name, if specified).
.PARAMETER Wipe
Wipe the device after the Autopilot profile has been assigned (sends an Intune wipe for Intune managed devices only).
.PARAMETER Sysprep
Kicks off Sysprep after the Autpilot profile has been assigned
.PARAMETER Delete
Removes the device if it already exists
.PARAMETER Updatetag
Updates group tag on existing devices
.PARAMETER preprov
Presses Windows key 5 times for whiteglove pre-provisioning
.PARAMETER identifier
Creates device identifier.  Can be used with OutputFile or Online.  Can also receive inputs from InputFile
.PARAMETER InputFile
CSV file containing multiple device identifiers
.PARAMETER ChangePK
Specifies a product key to inject into the OS.  This will cause the computer to reboot.  This should be combined with
the -Online and -Assign switches.
.PARAMETER QRCode
Shows the hardware hash together with the serial number, -GroupTag, -AssignedUser, -AssignedComputerName and -AddToGroup as a series of
QR codes on the screen, so that the Autopilot Companion App can scan them and register the device in Autopilot (Intune) without a
sign-in on this device. One QR code is too small for a hardware hash, therefore the data is split into parts that are shown one after the other
in a loop. The app collects the parts in any order. Works offline and cannot be combined with -Online, -Partner or -identifier.
Format: https://github.com/andrew-s-taylor/WindowsAutopilotInfo/blob/main/Community%20Version/QRCODE.md
.PARAMETER QRCodePath
Folder for the QR code images (PNG, one file per part). When specified, the images are saved there and no window is shown.
.PARAMETER QRPartSize
Number of characters of data per QR code (100 to 1000, default 400). Smaller values give simpler codes that are easier to scan, but more of them.
.PARAMETER QRDelay
Seconds each QR code is shown before the next one (1 to 30, default 3).
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER -OutputFile .\MyComputer.csv
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER -OutputFile .\MyComputer.csv -GroupTag Kiosk
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER -OutputFile .\MyComputer.csv -GroupTag Kiosk -AssignedUser JohnDoe@contoso.com
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER -OutputFile .\MyComputer.csv -Append
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER1,MYCOMPUTER2 -OutputFile .\MyComputers.csv
.EXAMPLE
Get-ADComputer -Filter * | .\GetWindowsAutoPilotInfo.ps1 -OutputFile .\MyComputers.csv
.EXAMPLE
Get-CMCollectionMember -CollectionName "All Systems" | .\GetWindowsAutoPilotInfo.ps1 -OutputFile .\MyComputers.csv
.EXAMPLE
.\Get-WindowsAutoPilotInfo.ps1 -ComputerName MYCOMPUTER1,MYCOMPUTER2 -OutputFile .\MyComputers.csv -Partner
.EXAMPLE
.\GetWindowsAutoPilotInfo.ps1 -Online
.EXAMPLE
.\Get-WindowsAutoPilotInfoCommunity.ps1 -QRCode -GroupTag Kiosk -AssignedUser JohnDoe@contoso.com -AddToGroup "Autopilot - Kiosk"
.NOTES
Version:        5.0.17
Author:         Andrew Taylor
WWW:            andrewstaylor.com
Creation Date:  14/06/2023
#>

[CmdletBinding(DefaultParameterSetName = 'Default')]
param(
    [Parameter(Mandatory = $False, ValueFromPipeline = $True, ValueFromPipelineByPropertyName = $True, Position = 0)][alias("DNSHostName", "ComputerName", "Computer")] [String[]] $Name = @("localhost"),
    [Parameter(Mandatory = $False)] [String] $OutputFile = "",
    [Parameter(Mandatory = $False)] [String] $InputFile = "",
    [Parameter(Mandatory = $False)] [Switch] $identifier = $false,
    [Parameter(Mandatory = $False)] [String] $GroupTag = "",
    [Parameter(Mandatory = $False)] [String] $AssignedUser = "",
    [Parameter(Mandatory = $False)] [Switch] $Append = $false,
    [Parameter(Mandatory = $False)] [System.Management.Automation.PSCredential] $Credential = $null,
    [Parameter(Mandatory = $False)] [Switch] $Partner = $false,
    [Parameter(Mandatory = $False)] [Switch] $Force = $false,
    [Parameter(Mandatory = $True, ParameterSetName = 'Online')] [Switch] $Online = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $TenantId = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $AppId = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $AppSecret = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $CertificateSubjectName = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $CertificateThumbprint = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Parameter(Mandatory = $False, ParameterSetName = 'QRCode')] [String[]] $AddToGroup = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Parameter(Mandatory = $False, ParameterSetName = 'QRCode')] [String] $AssignedComputerName = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $Assign = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $Reboot = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $Wipe = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $Sysprep = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $preprov = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $delete = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $updatetag = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [Switch] $newdevice = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'Online')] [String] $ChangePK = "",
    [Parameter(Mandatory = $True, ParameterSetName = 'QRCode')] [Switch] $QRCode = $false,
    [Parameter(Mandatory = $False, ParameterSetName = 'QRCode')] [String] $QRCodePath = "",
    [Parameter(Mandatory = $False, ParameterSetName = 'QRCode')] [ValidateRange(100, 1000)] [Int] $QRPartSize = 400,
    [Parameter(Mandatory = $False, ParameterSetName = 'QRCode')] [ValidateRange(1, 30)] [Int] $QRDelay = 3
)

Begin
{
    # Initialize empty list
    $computers = @()

    # QR code output for the Autopilot Companion App: helper functions
    if ($QRCode)
    {
        $qrDevices = @()

        # Cuts the data of one device into the texts of the QR codes: AHH1|<set>|<index>/<total>|<data>
        Function Get-AutopilotQrParts
        {
            param(
                [Parameter(Mandatory = $true)] $Device,
                [string[]] $Groups = @(),
                [string] $ComputerName = "",
                [int] $PartSize = 400
            )
            $info = [ordered]@{ serialNumber = [string]$Device."Device Serial Number" }
            if ($Device."Windows Product ID")
            { $info.productKey = [string]$Device."Windows Product ID" 
            }
            if ($Device."Group Tag")
            { $info.groupTag = [string]$Device."Group Tag" 
            }
            if ($Device."Assigned User")
            { $info.assignedUser = [string]$Device."Assigned User" 
            }
            if ($ComputerName)
            { $info.computerName = $ComputerName 
            }
            $groupList = @($Groups | Where-Object { $_ })
            if ($groupList.Count -gt 0)
            { $info.addToGroup = $groupList 
            }
            $info.hardwareHash = [string]$Device."Hardware Hash"
            $payload = $info | ConvertTo-Json -Compress

            # The set ID is the start of the SHA-256 of the whole payload; the app uses it to verify the parts.
            $sha = [System.Security.Cryptography.SHA256]::Create()
            $set = (($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($payload)) | ForEach-Object { $_.ToString('x2') }) -join '').Substring(0, 8)
            $total = [int][math]::Ceiling($payload.Length / $PartSize)
            for ($i = 0; $i -lt $total; $i++)
            {
                $length = [math]::Min($PartSize, $payload.Length - $i * $PartSize)
                "AHH1|$set|$($i + 1)/$total|$($payload.Substring($i * $PartSize, $length))"
            }
        }

        # Creates the PNG files of the parts and, without -QRCodePath, shows them one after the other in a window.
        Function Show-AutopilotQrCodes
        {
            param(
                [Parameter(Mandatory = $true)] [string[]] $Parts,
                [Parameter(Mandatory = $true)] [string] $Serial,
                [string] $Path = "",
                [int] $Seconds = 3
            )
            if (-not (Get-Module -ListAvailable -Name QRCodeGenerator))
            {
                Write-Host "Installing module QRCodeGenerator"
                [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
                Install-Module QRCodeGenerator -Force -Scope CurrentUser -AllowClobber
            }
            Import-Module QRCodeGenerator

            $keep = $Path -ne ""
            $folder = if ($keep)
            { $Path 
            } else
            { Join-Path ([System.IO.Path]::GetTempPath()) ("AutopilotQr-" + [guid]::NewGuid()) 
            }
            New-Item -ItemType Directory -Force -Path $folder | Out-Null
            $safeSerial = $Serial -replace '[^A-Za-z0-9._-]', '_'
            $files = @()
            for ($i = 0; $i -lt $Parts.Count; $i++)
            {
                $file = Join-Path $folder ("{0}-part{1:D2}.png" -f $safeSerial, ($i + 1))
                # -Width is the size of one QR module in pixels (10 is the smallest value the module accepts)
                New-PSOneQRCodeText -Text $Parts[$i] -Width 10 -OutPath $file | Out-Null
                $files += $file
            }
            if ($keep)
            {
                Write-Host "$($files.Count) QR code image(s) saved to $folder"
                return
            }

            try
            {
                Add-Type -AssemblyName System.Windows.Forms, System.Drawing
                $images = foreach ($file in $files)
                {
                    $stream = New-Object System.IO.MemoryStream (, [System.IO.File]::ReadAllBytes($file))
                    [System.Drawing.Image]::FromStream($stream)
                }
                $form = New-Object System.Windows.Forms.Form
                $form.Text = "Autopilot Companion App - hardware hash of $Serial"
                $form.TopMost = $true
                $form.StartPosition = 'CenterScreen'
                $form.ClientSize = New-Object System.Drawing.Size (760, 860)
                $form.BackColor = [System.Drawing.Color]::White
                $label = New-Object System.Windows.Forms.Label
                $label.Dock = 'Top'
                $label.Height = 90
                $label.Font = New-Object System.Drawing.Font ('Segoe UI', 12)
                $label.TextAlign = 'MiddleCenter'
                $picture = New-Object System.Windows.Forms.PictureBox
                $picture.Dock = 'Fill'
                $picture.SizeMode = 'Zoom'
                $form.Controls.Add($picture)
                $form.Controls.Add($label)
                $script:qrIndex = 0
                $showNext = {
                    $picture.Image = $images[$script:qrIndex]
                    $label.Text = "Scan every code with the Autopilot Companion App. Part {0} of {1}`nThe order does not matter. Close this window when the app says it is complete." -f ($script:qrIndex + 1), $images.Count
                    $script:qrIndex = ($script:qrIndex + 1) % $images.Count
                }
                $timer = New-Object System.Windows.Forms.Timer
                $timer.Interval = $Seconds * 1000
                $timer.Add_Tick($showNext)
                & $showNext
                $timer.Start()
                $form.ShowDialog() | Out-Null
                $timer.Stop()
                $form.Dispose()
                foreach ($image in $images)
                { $image.Dispose() 
                }
            } finally
            {
                Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # If online, make sure we are able to authenticate
    if ($Online)
    {

        # Get NuGet
        $provider = Get-PackageProvider NuGet -ErrorAction Ignore
        if (-not $provider)
        {
            Write-Host "Installing provider NuGet"
            Find-PackageProvider -Name NuGet -ForceBootstrap -IncludeDependencies
        }

        # Get Graph Authentication module (and dependencies)
        $module = Import-Module microsoft.graph.authentication -PassThru -ErrorAction Ignore
        if (-not $module)
        {
            Write-Host "Installing module microsoft.graph.authentication"
            Install-Module microsoft.graph.authentication -Force -ErrorAction Ignore
        }
        #Import-Module microsoft.graph.authentication -Scope Global

        ##Add functions from module
        Function Connect-ToGraph
        {
            <#
.SYNOPSIS
Authenticates to the Graph API via the Microsoft.Graph.Authentication module.

.DESCRIPTION
The Connect-ToGraph cmdlet is a wrapper cmdlet that helps authenticate to the Intune Graph API using the Microsoft.Graph.Authentication module. It leverages an Entra app ID and app secret for authentication or user-based auth.

.PARAMETER Tenant
Specifies the tenant (e.g. contoso.onmicrosoft.com) to which to authenticate.

.PARAMETER AppId
Specifies the Entra app ID (GUID) for the application that will be used to authenticate.

.PARAMETER AppSecret
Specifies the Entra app secret corresponding to the app ID that will be used to authenticate.

.PARAMETER Scopes
Specifies the user scopes for interactive authentication.

.EXAMPLE
Connect-ToGraph -Tenant $tenantID -AppId $app -AppSecret $secret

-#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $false)] [string]$Tenant,
                [Parameter(Mandatory = $false)] [string]$AppId,
                [Parameter(Mandatory = $false)] [string]$AppSecret,
                [Parameter(Mandatory = $false)] [string]$CertificateSubjectName,
                [Parameter(Mandatory = $false)] [string]$CertificateThumbprint,
                [Parameter(Mandatory = $false)] [string]$scopes
            )

            Process
            {
                Import-Module Microsoft.Graph.Authentication
                $version = (Get-Module microsoft.graph.authentication | Select-Object -ExpandProperty Version).major

                if ($AppId -ne "")
                {
                    if ($CertificateThumbprint)
                    {
                        $graph = Connect-MgGraph -CertificateThumbprint $CertificateThumbprint -TenantId $Tenant -AppId $AppId
                        Write-Host "Connected to Intune tenant $TenantId using certificate thumbprint authentication"
                    } elseif ($CertificateSubjectName)
                    {
                        $graph = Connect-MgGraph -CertificateName $CertificateSubjectName -TenantId $Tenant -AppId $AppId
                        Write-Host "Connected to Intune tenant $TenantId using certificate subject name authentication"
                    } else
                    {

                        $body = @{
                            grant_type    = "client_credentials";
                            client_id     = $AppId;
                            client_secret = $AppSecret;
                            scope         = "https://graph.microsoft.com/.default";
                        }

                        $response = Invoke-RestMethod -Method Post -Uri https://login.microsoftonline.com/$Tenant/oauth2/v2.0/token -Body $body
                        $accessToken = $response.access_token

                        $accessToken
                        if ($version -eq 2)
                        {
                            Write-Host "Version 2 module detected"
                            $accesstokenfinal = ConvertTo-SecureString -String $accessToken -AsPlainText -Force
                        } else
                        {
                            Write-Host "Version 1 Module Detected"
                            Select-MgProfile -Name Beta
                            $accesstokenfinal = $accessToken
                        }

                        $graph = Connect-MgGraph -AccessToken $accesstokenfinal
                        Write-Host "Connected to Intune tenant $TenantId using app-based authentication (Entra authentication not supported)"
                    }
                } else
                {
                    if ($version -eq 2)
                    {
                        Write-Host "Version 2 module detected"
                    } else
                    {
                        Write-Host "Version 1 Module Detected"
                        Select-MgProfile -Name Beta
                    }
                    $graph = Connect-MgGraph -Scopes $scopes
                    Write-Host "Connected to Intune tenant $($graph.TenantId)"
                }
            }
        }
        #region Helper methods

        Function BoolToString()
        {
            param
            (
                [Parameter(Mandatory = $false, ValueFromPipelineByPropertyName = $True)] [bool] $value
            )

            Process
            {
                return $value.ToString().ToLower()
            }
        }

        #endregion



        #region Core methods

        Function Get-AutopilotDevice()
        {
            <#
.SYNOPSIS
Gets devices currently registered with Windows Autopilot.

.DESCRIPTION
The Get-AutopilotDevice cmdlet retrieves either the full list of devices registered with Windows Autopilot for the current Entra tenant, or a specific device if the ID of the device is specified.

.PARAMETER id
Optionally specifies the ID (GUID) for a specific Windows Autopilot device (which is typically returned after importing a new device)

.PARAMETER serial
Optionally specifies the serial number of the specific Windows Autopilot device to retrieve

.PARAMETER expand
Expand the properties of the device to include the Autopilot profile information

.EXAMPLE
Get a list of all devices registered with Windows Autopilot

Get-AutopilotDevice
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $false, ValueFromPipelineByPropertyName = $True)] $id,
                [Parameter(Mandatory = $false)] $serial,
                [Parameter(Mandatory = $false)] [Switch]$expand = $false
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeviceIdentities"

                if ($id -and $expand)
                {
                    $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)/$($id)?`$expand=deploymentProfile,intendedDeploymentProfile"
                } elseif ($id)
                {
                    $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)/$id"
                } elseif ($serial)
                {
                    $encoded = [uri]::EscapeDataString($serial)
                    ##Check if serial contains a space
                    $serialelements = $serial.Split(" ")
                    if ($serialelements.Count -gt 1)
                    {
                        $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)?`$filter=contains(serialNumber,'$($serialelements[0])')"
                        $serialhasspaces = 1
                    } else
                    {
                        $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)?`$filter=contains(serialNumber,'$encoded')"
                    }
                } else
                {
                    $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)"
                }

                Write-Verbose "GET $uri"

                try
                {
                    $response = Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
                    if ($id)
                    {
                        $response
                    } else
                    {
                        if ($serialhasspaces -eq 1)
                        {
                            $devices = $response.value | Where-Object { $_.serialNumber -eq "$($serial)" }
                        } else
                        {
                            $devices = $response.value
                        }
                        $devicesNextLink = $response."@odata.nextLink"

                        while ($null -ne $devicesNextLink)
                        {
                            $devicesResponse = (Invoke-MgGraphRequest -Uri $devicesNextLink -Method Get -OutputType PSObject)
                            $devicesNextLink = $devicesResponse."@odata.nextLink"
                            if ($serialhasspaces -eq 1)
                            {
                                $devices += $devicesResponse.value | Where-Object { $_.serialNumber -eq "$($serial)" }
                            } else
                            {
                                $devices += $devicesResponse.value
                            }
                        }

                        if ($expand)
                        {
                            $devices | Get-AutopilotDevice -expand
                        } else
                        {
                            $devices
                        }
                    }
                } catch
                {
                    Write-Error $_.Exception
                }
            }
        }


        Function Set-AutopilotDevice()
        {
            <#
.SYNOPSIS
Updates settings on an Autopilot device.

.DESCRIPTION
The Set-AutopilotDevice cmdlet can be used to change the updatable properties on a Windows Autopilot device object.

.PARAMETER id
The Windows Autopilot device id (mandatory).

.PARAMETER userPrincipalName
The user principal name.

.PARAMETER addressibleUserName
The name to display during Windows Autopilot enrollment. If specified, the userPrincipalName must also be specified.

.PARAMETER displayName
The name (computer name) to be assigned to the device when it is deployed via Windows Autopilot. This is presently only supported with Entra Join scenarios. Note that names should not exceed 15 characters. After setting the name, you need to initiate a sync (Invoke-AutopilotSync) in order to see the name in the Intune object.

.PARAMETER groupTag
The group tag value to set for the device.

.EXAMPLE
Assign a user and a name to display during enrollment to a Windows Autopilot device.

Set-AutopilotDevice -id $id -userPrincipalName $userPrincipalName -addressableUserName "John Doe" -displayName "CONTOSO-0001" -groupTag "Testing"
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id,
                [Parameter(ParameterSetName = "Prop")] $userPrincipalName = $null,
                [Parameter(ParameterSetName = "Prop")] $addressableUserName = $null,
                [Parameter(ParameterSetName = "Prop")][Alias("ComputerName", "CN", "MachineName")] $displayName = $null,
                [Parameter(ParameterSetName = "Prop")] $groupTag = $null
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeviceIdentities"

                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id/UpdateDeviceProperties"

                # Build the body as an object so quotes/backslashes in values are escaped correctly
                $body = [ordered]@{}
                if ($PSBoundParameters.ContainsKey('userPrincipalName'))
                {
                    $body.userPrincipalName = "$userPrincipalName"
                }
                if ($PSBoundParameters.ContainsKey('addressableUserName'))
                {
                    $body.addressableUserName = "$addressableUserName"
                }
                if ($PSBoundParameters.ContainsKey('displayName'))
                {
                    $body.displayName = "$displayName"
                }
                if ($PSBoundParameters.ContainsKey('groupTag'))
                {
                    $body.groupTag = "$groupTag"
                }
                $json = $body | ConvertTo-Json

                Write-Verbose "POST $uri`n$json"

                try
                {
                    Invoke-MgGraphRequest -Uri $uri -Method POST -Body $json -ContentType "application/json" -OutputType PSObject
                } catch
                {
                    Write-Error $_.Exception
                }
            }
        }


        Function Remove-AutopilotDevice()
        {
            <#
.SYNOPSIS
Removes a specific device currently registered with Windows Autopilot.

.DESCRIPTION
The Remove-AutopilotDevice cmdlet removes the specified device, identified by its ID, from the list of devices registered with Windows Autopilot for the current Entra tenant.

.PARAMETER id
Specifies the ID (GUID) for a specific Windows Autopilot device

.EXAMPLE
Remove all Windows Autopilot devices from the current Entra tenant

Get-AutopilotDevice | Remove-AutopilotDevice
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id,
                [Parameter(Mandatory = $false, ValueFromPipelineByPropertyName = $True)] $serialNumber
            )

            Begin
            {
                $bulkList = @()
            }

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeviceIdentities"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"

                try
                {
                    Write-Verbose "DELETE $uri"
                    Invoke-MgGraphRequest -Uri $uri -Method DELETE
                } catch
                {
                    Write-Error $_.Exception
                }

            }
        }


        Function Get-AutopilotImportedDevice()
        {
            <#
.SYNOPSIS
Gets information about devices being imported into Windows Autopilot.

.DESCRIPTION
The Get-AutopilotImportedDevice cmdlet retrieves either the full list of devices being imported into Windows Autopilot for the current Entra tenant, or information for a specific device if the ID of the device is specified. Once the import is complete, the information instance is expected to be deleted.

.PARAMETER id
Optionally specifies the ID (GUID) for a specific Windows Autopilot device being imported.

.EXAMPLE
Get a list of all devices being imported into Windows Autopilot for the current Entra tenant.

Get-AutopilotImportedDevice
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $false)] $id = $null,
                [Parameter(Mandatory = $false)] $serial
            )

            # Defining Variables
            $graphApiVersion = "beta"
            if ($id)
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/deviceManagement/importedWindowsAutopilotDeviceIdentities/$id"
            } elseif ($serial)
            {
                # handles also serial numbers with spaces
                $uri = "https://graph.microsoft.com/$graphApiVersion/deviceManagement/importedWindowsAutopilotDeviceIdentities/?`$filter=contains(serialNumber,'$serial')"
            } else
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/deviceManagement/importedWindowsAutopilotDeviceIdentities"
            }

            Write-Verbose "GET $uri"

            try
            {
                $response = Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
                if ($id)
                {
                    $response
                } else
                {
                    $devices = $response.value

                    $devicesNextLink = $response."@odata.nextLink"

                    while ($null -ne $devicesNextLink)
                    {
                        $devicesResponse = (Invoke-MgGraphRequest -Uri $devicesNextLink -Method Get -OutputType PSObject)
                        $devicesNextLink = $devicesResponse."@odata.nextLink"
                        $devices += $devicesResponse.value
                    }

                    $devices
                }
            } catch
            {
                Write-Error $_.Exception
            }

        }


        <#
.SYNOPSIS
Adds a new device to Windows Autopilot.

.DESCRIPTION
The Add-AutopilotImportedDevice cmdlet adds the specified device to Windows Autopilot for the current Entra tenant. Note that a status object is returned when this cmdlet completes; the actual import process is performed as a background batch process by the Microsoft Intune service.

.PARAMETER serialNumber
The hardware serial number of the device being added (mandatory).

.PARAMETER hardwareIdentifier
The hardware hash (4K string) that uniquely identifies the device.

.PARAMETER groupTag
An optional identifier or tag that can be associated with this device, useful for grouping devices using Entra dynamic groups.

.PARAMETER displayName
The optional name (computer name) to be assigned to the device when it is deployed via Windows Autopilot. This is presently only supported with Entra Join scenarios. Note that names should not exceed 15 characters. After setting the name, you need to initiate a sync (Invoke-AutopilotSync) in order to see the name in the Intune object.

.PARAMETER assignedUser
The optional user UPN to be assigned to the device. Note that no validation is done on the UPN specified.

.EXAMPLE
Add a new device to Windows Autopilot for the current Entra tenant.

Add-AutopilotImportedDevice -serialNumber $serial -hardwareIdentifier $hash -groupTag "Kiosk" -assignedUser "anna@contoso.com"
#>
        Function Add-AutopilotImportedDevice()
        {
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true)] $serialNumber,
                [Parameter(Mandatory = $true)] $hardwareIdentifier,
                [Parameter(Mandatory = $false)] [Alias("orderIdentifier")] $groupTag = "",
                [Parameter(ParameterSetName = "Prop2")][Alias("UPN")] $assignedUser = ""
            )

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/importedWindowsAutopilotDeviceIdentities"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"
            # Build the body as an object so quotes/backslashes in values are escaped correctly
            $json = [ordered]@{
                "@odata.type"             = "#microsoft.graph.importedWindowsAutopilotDeviceIdentity"
                groupTag                  = "$groupTag"
                serialNumber              = "$serialNumber"
                productKey                = ""
                hardwareIdentifier        = "$hardwareIdentifier"
                assignedUserPrincipalName = "$assignedUser"
                state                     = [ordered]@{
                    "@odata.type"        = "microsoft.graph.importedWindowsAutopilotDeviceIdentityState"
                    deviceImportStatus   = "pending"
                    deviceRegistrationId = ""
                    deviceErrorCode      = 0
                    deviceErrorName      = ""
                }
            } | ConvertTo-Json -Depth 5

            Write-Verbose "POST $uri`n$json"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method Post -Body $json -ContentType "application/json"
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Remove-AutopilotImportedDevice()
        {
            <#
.SYNOPSIS
Removes the status information for a device being imported into Windows Autopilot.

.DESCRIPTION
The Remove-AutopilotImportedDevice cmdlet cleans up the status information about a new device being imported into Windows Autopilot. This should be done regardless of whether the import was successful or not.

.PARAMETER id
The ID (GUID) of the imported device status information to be removed (mandatory).

.EXAMPLE
Remove the status information for a specified device.

Remove-AutopilotImportedDevice -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/importedWindowsAutopilotDeviceIdentities"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"

                try
                {
                    Write-Verbose "DELETE $uri"
                    Invoke-MgGraphRequest -Uri $uri -Method DELETE
                } catch
                {
                    Write-Error $_.Exception
                }

            }

        }


        Function Get-AutopilotProfile()
        {
            <#
.SYNOPSIS
Gets Windows Autopilot profile details.

.DESCRIPTION
The Get-AutopilotProfile cmdlet returns either a list of all Windows Autopilot profiles for the current Entra tenant, or information for the specific profile specified by its ID.

.PARAMETER id
Optionally, the ID (GUID) of the profile to be retrieved.

.EXAMPLE
Get a list of all Windows Autopilot profiles.

Get-AutopilotProfile
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $false)] $id
            )

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"

            if ($id)
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"
            } else
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"
            }

            Write-Verbose "GET $uri"

            try
            {
                $response = Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
                if ($id)
                {
                    $response
                } else
                {
                    $devices = $response.value

                    $devicesNextLink = $response."@odata.nextLink"

                    while ($null -ne $devicesNextLink)
                    {
                        $devicesResponse = (Invoke-MgGraphRequest -Uri $devicesNextLink -Method Get -OutputType PSObject)
                        $devicesNextLink = $devicesResponse."@odata.nextLink"
                        $devices += $devicesResponse.value
                    }

                    $devices
                }
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Get-AutopilotProfileAssignedDevice()
        {
            <#
.SYNOPSIS
Gets the list of devices that are assigned to the specified Windows Autopilot profile.

.DESCRIPTION
The Get-AutopilotProfileAssignedDevice cmdlet returns the list of Autopilot devices that have been assigned the specified Windows Autopilot profile.

.PARAMETER id
The ID (GUID) of the profile to be retrieved.

.EXAMPLE
Get a list of all Windows Autopilot profiles.

Get-AutopilotProfileAssignedDevices -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $false, ValueFromPipelineByPropertyName = $True)] $id
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id/assignedDevices"

                Write-Verbose "GET $uri"

                try
                {
                    $response = Invoke-MgGraphRequest -Uri $uri -Method Get
                    $response.Value
                } catch
                {
                    Write-Error $_.Exception
                }
            }
        }



        Function ConvertTo-AutopilotConfigurationJSON()
        {
            <#
.SYNOPSIS
Converts the specified Windows Autopilot profile into a JSON format.

.DESCRIPTION
The ConvertTo-AutopilotConfigurationJSON cmdlet converts the specified Windows Autopilot profile, as represented by a Microsoft Graph API object, into a JSON format.

.PARAMETER profile
A Windows Autopilot profile object, typically returned by Get-AutopilotProfile

.EXAMPLE
Get the JSON representation of each Windows Autopilot profile in the current Entra tenant.

Get-AutopilotProfile | ConvertTo-AutopilotConfigurationJSON
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipeline = $True)]
                [Object] $profile
            )

            Begin
            {

                # Set the org-related info
                $script:TenantOrg = Get-Organization
                foreach ($domain in $script:TenantOrg.VerifiedDomains)
                {
                    if ($domain.isDefault)
                    {
                        $script:TenantDomain = $domain.name
                    }
                }
            }

            Process
            {

                $oobeSettings = $profile.outOfBoxExperienceSettings

                # Build up properties
                $json = @{}
                $json.Add("Comment_File", "Profile $($_.displayName)")
                $json.Add("Version", 2049)
                $json.Add("ZtdCorrelationId", $_.id)
                if ($profile."@odata.type" -eq "#microsoft.graph.activeDirectoryWindowsAutopilotDeploymentProfile")
                {
                    $json.Add("CloudAssignedDomainJoinMethod", 1)
                } else
                {
                    $json.Add("CloudAssignedDomainJoinMethod", 0)
                }
                if ($profile.deviceNameTemplate)
                {
                    $json.Add("CloudAssignedDeviceName", $_.deviceNameTemplate)
                }

                # Figure out config value
                $oobeConfig = 8 + 256
                if ($oobeSettings.userType -eq 'standard')
                {
                    $oobeConfig += 2
                }
                if ($oobeSettings.hidePrivacySettings -eq $true)
                {
                    $oobeConfig += 4
                }
                if ($oobeSettings.hideEULA -eq $true)
                {
                    $oobeConfig += 16
                }
                if ($oobeSettings.skipKeyboardSelectionPage -eq $true)
                {
                    $oobeConfig += 1024
                    if ($_.language)
                    {
                        $json.Add("CloudAssignedLanguage", $_.language)
                        # Use the same value for region so that screen is skipped too
                        $json.Add("CloudAssignedRegion", $_.language)
                    }
                }
                if ($oobeSettings.deviceUsageType -eq 'shared')
                {
                    $oobeConfig += 32 + 64
                }
                $json.Add("CloudAssignedOobeConfig", $oobeConfig)

                # Set the forced enrollment setting
                if ($oobeSettings.hideEscapeLink -eq $true)
                {
                    $json.Add("CloudAssignedForcedEnrollment", 1)
                } else
                {
                    $json.Add("CloudAssignedForcedEnrollment", 0)
                }

                $json.Add("CloudAssignedTenantId", $script:TenantOrg.id)
                $json.Add("CloudAssignedTenantDomain", $script:TenantDomain)
                $embedded = @{}
                $embedded.Add("CloudAssignedTenantDomain", $script:TenantDomain)
                $embedded.Add("CloudAssignedTenantUpn", "")
                if ($oobeSettings.hideEscapeLink -eq $true)
                {
                    $embedded.Add("ForcedEnrollment", 1)
                } else
                {
                    $embedded.Add("ForcedEnrollment", 0)
                }
                $ztc = @{}
                $ztc.Add("ZeroTouchConfig", $embedded)
                $json.Add("CloudAssignedAadServerData", (ConvertTo-Json $ztc -Compress))

                # Skip connectivity check
                if ($profile.hybridAzureADJoinSkipConnectivityCheck -eq $true)
                {
                    $json.Add("HybridJoinSkipDCConnectivityCheck", 1)
                }

                # Hard-code properties not represented in Intune
                $json.Add("CloudAssignedAutopilotUpdateDisabled", 1)
                $json.Add("CloudAssignedAutopilotUpdateTimeout", 1800000)

                # Return the JSON
                ConvertTo-Json $json
            }

        }


        Function Set-AutopilotProfile()
        {
            <#
.SYNOPSIS
Sets Windows Autopilot profile properties on an existing Autopilot profile.

.DESCRIPTION
The Set-AutopilotProfile cmdlet sets properties on an existing Autopilot profile.

.PARAMETER id
The GUID of the profile to be updated.

.PARAMETER displayName
The name of the Windows Autopilot profile to create. (This value cannot contain spaces.)

.PARAMETER description
The description to be configured in the profile. (This value cannot contain dashes.)

.PARAMETER ConvertDeviceToAutopilot
Configure the value "Convert all targeted devices to Autopilot"

.PARAMETER AllEnabled
Enable everything that can be enabled

.PARAMETER AllDisabled
Disable everything that can be disabled

.PARAMETER OOBE_HideEULA
Configure the OOBE option to hide or not the EULA

.PARAMETER OOBE_EnableWhiteGlove
Configure the OOBE option to allow or not White Glove OOBE

.PARAMETER OOBE_HidePrivacySettings
Configure the OOBE option to hide or not the privacy settings

.PARAMETER OOBE_HideChangeAccountOpts
Configure the OOBE option to hide or not the change account options

.PARAMETER OOBE_UserTypeAdmin
Configure the user account type as administrator.

.PARAMETER OOBE_NameTemplate
Configure the OOBE option to apply a device name template

.PARAMETER OOBE_language
The language identifier (e.g. "en-us") to be configured in the profile

.PARAMETER OOBE_SkipKeyboard
Configure the OOBE option to skip or not the keyboard selection page

.PARAMETER OOBE_HideChangeAccountOpts
Configure the OOBE option to hide or not the change account options

.PARAMETER OOBE_SkipConnectivityCheck
Specify whether to skip Active Directory connectivity check (UserDrivenAAD only)

.EXAMPLE
Update an existing Autopilot profile to specify a language:

Set-AutopilotProfile -ID <guid> -Language "en-us"

.EXAMPLE
Update an existing Autopilot profile to set multiple properties:

Set-AutopilotProfile -ID <guid> -Language "en-us" -displayname "My testing profile" -Description "Description of my profile" -OOBE_HideEULA $True -OOBE_hidePrivacySettings $True
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id,
                [Parameter(ParameterSetName = 'notAll')][string] $displayName,
                [Parameter(ParameterSetName = 'notAll')][string] $description,
                [Parameter(ParameterSetName = 'notAll')][Switch] $ConvertDeviceToAutopilot,
                [Parameter(ParameterSetName = 'notAll')][string] $OOBE_language,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_skipKeyboard,
                [Parameter(ParameterSetName = 'notAll')][string] $OOBE_NameTemplate,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_EnableWhiteGlove,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_UserTypeAdmin,
                [Parameter(ParameterSetName = 'AllEnabled', Mandatory = $true)][Switch] $AllEnabled,
                [Parameter(ParameterSetName = 'AllDisabled', Mandatory = $true)][Switch] $AllDisabled,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_HideEULA,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_hidePrivacySettings,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_HideChangeAccountOpts,
                [Parameter(ParameterSetName = 'notAll')][Switch] $OOBE_SkipConnectivityCheck
            )

            # Get the current values
            $current = Get-AutopilotProfile -id $id

            # If this is a Hybrid AADJ profile, make sure it has the needed property
            if ($current.'@odata.type' -eq "#microsoft.graph.azureADWindowsAutopilotDeploymentProfile")
            {
                if (-not ($current.PSObject.Properties | Where-Object { $_.Name -eq "hybridAzureADJoinSkipConnectivityCheck" }))
                {
                    $current | Add-Member -NotePropertyName hybridAzureADJoinSkipConnectivityCheck -NotePropertyValue $false
                }
            }

            # For parameters that were specified, update that object in place
            if ($PSBoundParameters.ContainsKey('displayName'))
            { $current.displayName = $displayName 
            }
            if ($PSBoundParameters.ContainsKey('description'))
            { $current.description = $description 
            }
            if ($PSBoundParameters.ContainsKey('ConvertDeviceToAutopilot'))
            { $current.extractHardwareHash = [bool]$ConvertDeviceToAutopilot 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_language'))
            { $current.language = $OOBE_language 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_skipKeyboard'))
            { $current.outOfBoxExperienceSettings.skipKeyboardSelectionPage = [bool]$OOBE_skipKeyboard 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_NameTemplate'))
            { $current.deviceNameTemplate = $OOBE_NameTemplate 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_EnableWhiteGlove'))
            { $current.enableWhiteGlove = [bool]$OOBE_EnableWhiteGlove 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_UserTypeAdmin'))
            {
                if ($OOBE_UserTypeAdmin)
                {
                    $current.outOfBoxExperienceSettings.userType = "administrator"
                } else
                {
                    $current.outOfBoxExperienceSettings.userType = "standard"
                }
            }
            if ($PSBoundParameters.ContainsKey('OOBE_HideEULA'))
            { $current.outOfBoxExperienceSettings.hideEULA = [bool]$OOBE_HideEULA 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_HidePrivacySettings'))
            { $current.outOfBoxExperienceSettings.hidePrivacySettings = [bool]$OOBE_HidePrivacySettings 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_HideChangeAccountOpts'))
            { $current.outOfBoxExperienceSettings.hideEscapeLink = [bool]$OOBE_HideChangeAccountOpts 
            }
            if ($PSBoundParameters.ContainsKey('OOBE_SkipConnectivityCheck'))
            { $current.hybridAzureADJoinSkipConnectivityCheck = [bool]$OOBE_SkipConnectivityCheck 
            }

            if ($AllEnabled)
            {
                $current.extractHardwareHash = $true
                $current.outOfBoxExperienceSettings.hidePrivacySettings = $true
                $current.outOfBoxExperienceSettings.hideEscapeLink = $true
                $current.hybridAzureADJoinSkipConnectivityCheck = $true
                $current.EnableWhiteGlove = $true
                $current.outOfBoxExperienceSettings.hideEULA = $true
                $current.outOfBoxExperienceSettings.hidePrivacySettings = $true
                $current.outOfBoxExperienceSettings.hideEscapeLink = $true
                $current.outOfBoxExperienceSettings.skipKeyboardSelectionPage = $true
                $current.outOfBoxExperienceSettings.userType = "administrator"
            } elseif ($AllDisabled)
            {
                $current.extractHardwareHash = $false
                $current.outOfBoxExperienceSettings.hidePrivacySettings = $false
                $current.outOfBoxExperienceSettings.hideEscapeLink = $false
                $current.hybridAzureADJoinSkipConnectivityCheck = $false
                $current.EnableWhiteGlove = $false
                $current.outOfBoxExperienceSettings.hideEULA = $false
                $current.outOfBoxExperienceSettings.hidePrivacySettings = $false
                $current.outOfBoxExperienceSettings.hideEscapeLink = $false
                $current.outOfBoxExperienceSettings.skipKeyboardSelectionPage = $false
                $current.outOfBoxExperienceSettings.userType = "standard"
            }

            # Clean up unneeded properties
            $current.PSObject.Properties.Remove("lastModifiedDateTime")
            $current.PSObject.Properties.Remove("createdDateTime")
            $current.PSObject.Properties.Remove("@odata.context")
            $current.PSObject.Properties.Remove("id")
            $current.PSObject.Properties.Remove("roleScopeTagIds")

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"
            $json = ($current | ConvertTo-Json).ToString()

            Write-Verbose "PATCH $uri`n$json"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method PATCH -Body $json -ContentType "application/json" -OutputType PSObject
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function New-AutopilotProfile()
        {
            <#
.SYNOPSIS
Creates a new Autopilot profile.

.DESCRIPTION
The New-AutopilotProfile creates a new Autopilot profile.

.PARAMETER displayName
The name of the Windows Autopilot profile to create. (This value cannot contain spaces.)

.PARAMETER mode
The type of Autopilot profile to create. Choices are "UserDrivenAAD", "UserDrivenAD", and "SelfDeployingAAD".

.PARAMETER description
The description to be configured in the profile. (This value cannot contain dashes.)

.PARAMETER ConvertDeviceToAutopilot
Configure the value "Convert all targeted devices to Autopilot"

.PARAMETER OOBE_HideEULA
Configure the OOBE option to hide or not the EULA

.PARAMETER OOBE_EnableWhiteGlove
Configure the OOBE option to allow or not White Glove OOBE

.PARAMETER OOBE_HidePrivacySettings
Configure the OOBE option to hide or not the privacy settings

.PARAMETER OOBE_HideChangeAccountOpts
Configure the OOBE option to hide or not the change account options

.PARAMETER OOBE_UserTypeAdmin
Configure the user account type as administrator.

.PARAMETER OOBE_NameTemplate
Configure the OOBE option to apply a device name template

.PARAMETER OOBE_language
The language identifier (e.g. "en-us") to be configured in the profile

.PARAMETER OOBE_SkipKeyboard
Configure the OOBE option to skip or not the keyboard selection page

.PARAMETER OOBE_HideChangeAccountOpts
Configure the OOBE option to hide or not the change account options

.PARAMETER OOBE_SkipConnectivityCheck
Specify whether to skip Active Directory connectivity checks (UserDrivenAAD only)

.EXAMPLE
Create profiles of different types:

New-AutopilotProfile -mode UserDrivenAAD -displayName "My AAD profile" -description "My user-driven AAD profile" -OOBE_Quiet
New-AutopilotProfile -mode UserDrivenAD -displayName "My AD profile" -description "My user-driven AD profile" -OOBE_Quiet
New-AutopilotProfile -mode SelfDeployingAAD -displayName "My Self Deploying profile" -description "My self-deploying profile" -OOBE_Quiet

.EXAMPLE
Create a user-driven AAD profile:

New-AutopilotProfile -mode UserDrivenAAD -displayName "My testing profile" -Description "Description of my profile" -OOBE_Language "en-us" -OOBE_HideEULA -OOBE_HidePrivacySettings

#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true)][string] $displayName,
                [Parameter(Mandatory = $true)][ValidateSet('UserDrivenAAD', 'UserDrivenAD', 'SelfDeployingAAD')][string] $mode,
                [string] $description,
                [Switch] $ConvertDeviceToAutopilot,
                [string] $OOBE_language,
                [Switch] $OOBE_skipKeyboard,
                [string] $OOBE_NameTemplate,
                [Switch] $OOBE_EnableWhiteGlove,
                [Switch] $OOBE_UserTypeAdmin,
                [Switch] $OOBE_HideEULA,
                [Switch] $OOBE_hidePrivacySettings,
                [Switch] $OOBE_HideChangeAccountOpts,
                [Switch] $OOBE_SkipConnectivityCheck
            )

            # Adjust values as needed
            switch ($mode)
            {
                "UserDrivenAAD"
                { $odataType = "#microsoft.graph.azureADWindowsAutopilotDeploymentProfile"; $usage = "singleUser" 
                }
                "SelfDeployingAAD"
                { $odataType = "#microsoft.graph.azureADWindowsAutopilotDeploymentProfile"; $usage = "shared" 
                }
                "UserDrivenAD"
                { $odataType = "#microsoft.graph.activeDirectoryWindowsAutopilotDeploymentProfile"; $usage = "singleUser" 
                }
            }

            if ($OOBE_UserTypeAdmin)
            {
                $OOBE_userType = "administrator"
            } else
            {
                $OOBE_userType = "standard"
            }

            if ($OOBE_EnableWhiteGlove)
            {
                $OOBE_HideChangeAccountOpts = $True
            }

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"
            if ($mode -eq "UserDrivenAD")
            {
                $json = @"
{
    "@odata.type": "$odataType",
    "displayName": "$displayname",
    "description": "$description",
    "language": "$OOBE_language",
    "extractHardwareHash": $(BoolToString($ConvertDeviceToAutopilot)),
    "deviceNameTemplate": "$OOBE_NameTemplate",
    "deviceType": "windowsPc",
    "enableWhiteGlove": $(BoolToString($OOBE_EnableWhiteGlove)),
    "hybridAzureADJoinSkipConnectivityCheck": $(BoolToString($OOBE_SkipConnectivityChecks)),
    "outOfBoxExperienceSettings": {
        "hidePrivacySettings": $(BoolToString($OOBE_hidePrivacySettings)),
        "hideEULA": $(BoolToString($OOBE_HideEULA)),
        "userType": "$OOBE_userType",
        "deviceUsageType": "$usage",
        "skipKeyboardSelectionPage": $(BoolToString($OOBE_skipKeyboard)),
        "hideEscapeLink": $(BoolToString($OOBE_HideChangeAccountOpts))
    }
}
"@
            } else
            {
                $json = @"
{
    "@odata.type": "$odataType",
    "displayName": "$displayname",
    "description": "$description",
    "language": "$OOBE_language",
    "extractHardwareHash": $(BoolToString($ConvertDeviceToAutopilot)),
    "deviceNameTemplate": "$OOBE_NameTemplate",
    "deviceType": "windowsPc",
    "enableWhiteGlove": $(BoolToString($OOBE_EnableWhiteGlove)),
    "outOfBoxExperienceSettings": {
        "hidePrivacySettings": $(BoolToString($OOBE_hidePrivacySettings)),
        "hideEULA": $(BoolToString($OOBE_HideEULA)),
        "userType": "$OOBE_userType",
        "deviceUsageType": "$usage",
        "skipKeyboardSelectionPage": $(BoolToString($OOBE_skipKeyboard)),
        "hideEscapeLink": $(BoolToString($OOBE_HideChangeAccountOpts))
    }
}
"@
            }

            Write-Verbose "POST $uri`n$json"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method POST -Body $json -ContentType "application/json" -OutputType PSObject
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Remove-AutopilotProfile()
        {
            <#
.SYNOPSIS
Remove a Deployment Profile
.DESCRIPTION
The Remove-AutopilotProfile allows you to remove a specific deployment profile
.PARAMETER id
Mandatory, the ID (GUID) of the profile to be removed.
.EXAMPLE
Remove-AutopilotProfile -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $True, ValueFromPipelineByPropertyName = $True)] $id
            )

            Process
            {
                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"

                Write-Verbose "DELETE $uri"

                Try
                {
                    Invoke-MgGraphRequest -Uri $uri -Method DELETE
                } catch
                {
                    Write-Error $_.Exception
                }
            }
        }


        Function Get-AutopilotProfileAssignments()
        {
            <#
.SYNOPSIS
List all assigned devices for a specific profile ID
.DESCRIPTION
The Get-AutopilotProfileAssignments cmdlet returns the list of groups that ae assigned to a spcific deployment profile
.PARAMETER id
Type: Integer - Mandatory, the ID (GUID) of the profile to be retrieved.
.EXAMPLE
Get-AutopilotProfileAssignments -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id/assignments"

                Write-Verbose "GET $uri"

                try
                {
                    $response = Invoke-MgGraphRequest -Uri $uri -Method Get
                    $Group_ID = $response.Value.target.groupId
                    ForEach ($Group in $Group_ID)
                    {
                        Try
                        {
                            #Get-MgGroup | Where-Object { $_.ObjectId -like $Group }
                            ##Use Graph Request
                            $guri = "https://graph.microsoft.com/beta/groups?`$filter=id eq '$Group'"
                            (Invoke-MgGraphRequest -Uri $guri -Method GET -OutputType PSObject).value
                        } Catch
                        {
                            $Group
                        }
                    }
                } catch
                {
                    Write-Error $_.Exception
                }

            }

        }


        Function Remove-AutopilotProfileAssignments()
        {
            <#
.SYNOPSIS
Removes a specific group assigntion for a specifc deployment profile
.DESCRIPTION
The Remove-AutopilotProfileAssignments cmdlet allows you to remove a group assignation for a deployment profile
.PARAMETER id
Type: Integer - Mandatory, the ID (GUID) of the profile
.PARAMETER groupid
Type: Integer - Mandatory, the ID of the group
.EXAMPLE
Remove-AutopilotProfileAssignments -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true)]$id,
                [Parameter(Mandatory = $true)]$groupid
            )
            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"

            $full_assignment_id = $id + "_" + $groupid + "_0"

            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id/assignments/$full_assignment_id"

            Write-Verbose "DELETE $uri"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method DELETE
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Set-AutopilotProfileAssignedGroup()
        {
            <#
.SYNOPSIS
Assigns a group to a Windows Autopilot profile.
.DESCRIPTION
The Set-AutopilotProfileAssignedGroup cmdlet allows you to assign a specific group to a specific deployment profile
.PARAMETER id
Type: Integer - Mandatory, the ID (GUID) of the profile
.PARAMETER groupid
Type: Integer - Mandatory, the ID of the group
.EXAMPLE
Set-AutopilotProfileAssignedGroup -id $id -groupid $groupid
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true)]$id,
                [Parameter(Mandatory = $true)]$groupid
            )
            $full_assignment_id = $id + "_" + $groupid + "_0"

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotDeploymentProfiles"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id/assignments"

            $json = @"
{
    "id": "$full_assignment_id",
    "target": {
        "@odata.type": "#microsoft.graph.groupAssignmentTarget",
        "groupId": "$groupid"
    }
}
"@

            Write-Verbose "POST $uri`n$json"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method Post -Body $json -ContentType "application/json" -OutputType PSObject
            } catch
            {
                Write-Error $_.Exception
            }
        }


        Function Get-EnrollmentStatusPage()
        {
            <#
.SYNOPSIS
List enrollment status page
.DESCRIPTION
The Get-EnrollmentStatusPage cmdlet returns available enrollment status page with their options
.PARAMETER id
The ID (GUID) of the status page (optional)
.EXAMPLE
Get-EnrollmentStatusPage
#>

            [cmdletbinding()]
            param
            (
                [Parameter()] $id
            )

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/deviceEnrollmentConfigurations"

            if ($id)
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"
            } else
            {
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"
            }

            Write-Verbose "GET $uri"

            try
            {
                $response = Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
                if ($id)
                {
                    $response
                } else
                {
                    $response.Value | Where-Object { $_.'@odata.type' -eq "#microsoft.graph.windows10EnrollmentCompletionPageConfiguration" }
                }
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Add-EnrollmentStatusPage()
        {
            <#
.SYNOPSIS
Adds a new Windows Autopilot Enrollment Status Page.
.DESCRIPTION
The Add-EnrollmentStatusPage cmdlet sets properties on an existing Autopilot profile.
.PARAMETER DisplayName
Type: String - Configure the display name of the enrollment status page
.PARAMETER description
Type: String - Configure the description of the enrollment status page
.PARAMETER HideProgress
Type: Boolean - Configure the option: Show app and profile installation progress
.PARAMETER AllowCollectLogs
Type: Boolean - Configure the option: Allow users to collect logs about installation errors
.PARAMETER Message
Type: String - Configure the option: Show custom message when an error occurs
.PARAMETER AllowUseOnFailure
Type: Boolean - Configure the option: Allow users to use device if installation error occurs
.PARAMETER AllowResetOnError
Type: Boolean - Configure the option: Allow users to reset device if installation error occurs
.PARAMETER BlockDeviceUntilComplete
Type: Boolean - Configure the option: Block device use until all apps and profiles are installed
.PARAMETER TimeoutInMinutes
Type: Integer - Configure the option: Show error when installation takes longer than specified number of minutes
.EXAMPLE
Add-EnrollmentStatusPage -Message "Oops an error occured, please contact your support" -HideProgress $True -AllowResetOnError $True
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $True)][string]$DisplayName,
                [string]$Description,
                [bool]$HideProgress,
                [bool]$AllowCollectLogs,
                [bool]$blockDeviceSetupRetryByUser,
                [string]$Message,
                [bool]$AllowUseOnFailure,
                [bool]$AllowResetOnError,
                [bool]$BlockDeviceUntilComplete,
                [Int]$TimeoutInMinutes
            )

            If ($HideProgress -eq $False)
            {
                $blockDeviceSetupRetryByUser = $true
            }

            If (($Description -eq $null))
            {
                $Description = $EnrollmentPage_Description
            }

            If (($DisplayName -eq $null))
            {
                $DisplayName = ""
            }

            If (($TimeoutInMinutes -eq ""))
            {
                $TimeoutInMinutes = "60"
            }

            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/deviceEnrollmentConfigurations"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"
            $json = @"
{
    "@odata.type": "#microsoft.graph.windows10EnrollmentCompletionPageConfiguration",
    "displayName": "$DisplayName",
    "description": "$description",
    "showInstallationProgress": "$hideprogress",
    "blockDeviceSetupRetryByUser": "$blockDeviceSetupRetryByUser",
    "allowDeviceResetOnInstallFailure": "$AllowResetOnError",
    "allowLogCollectionOnInstallFailure": "$AllowCollectLogs",
    "customErrorMessage": "$Message",
    "installProgressTimeoutInMinutes": "$TimeoutInMinutes",
    "allowDeviceUseOnInstallFailure": "$AllowUseOnFailure",
}
"@

            Write-Verbose "POST $uri`n$json"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method Post -Body $json -ContentType "application/json" -OutputType PSObject
            } catch
            {
                Write-Error $_.Exception
            }

        }


        Function Set-EnrollmentStatusPage()
        {
            <#
.SYNOPSIS
Sets Windows Autopilot Enrollment Status Page properties.
.DESCRIPTION
The Set-EnrollmentStatusPage cmdlet sets properties on an existing Autopilot profile.
.PARAMETER id
The ID (GUID) of the profile to be updated.
.PARAMETER DisplayName
Type: String - Configure the display name of the enrollment status page
.PARAMETER description
Type: String - Configure the description of the enrollment status page
.PARAMETER HideProgress
Type: Boolean - Configure the option: Show app and profile installation progress
.PARAMETER AllowCollectLogs
Type: Boolean - Configure the option: Allow users to collect logs about installation errors
.PARAMETER Message
Type: String - Configure the option: Show custom message when an error occurs
.PARAMETER AllowUseOnFailure
Type: Boolean - Configure the option: Allow users to use device if installation error occurs
.PARAMETER AllowResetOnError
Type: Boolean - Configure the option: Allow users to reset device if installation error occurs
.PARAMETER BlockDeviceUntilComplete
Type: Boolean - Configure the option: Block device use until all apps and profiles are installed
.PARAMETER TimeoutInMinutes
Type: Integer - Configure the option: Show error when installation takes longer than specified number of minutes
.EXAMPLE
Set-EnrollmentStatusPage -id $id -Message "Oops an error occured, please contact your support" -HideProgress $True -AllowResetOnError $True
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true, ValueFromPipelineByPropertyName = $True)] $id,
                [string]$DisplayName,
                [string]$Description,
                [bool]$HideProgress,
                [bool]$AllowCollectLogs,
                [string]$Message,
                [bool]$AllowUseOnFailure,
                [bool]$AllowResetOnError,
                [bool]$AllowUseOnError,
                [bool]$BlockDeviceUntilComplete,
                [Int]$TimeoutInMinutes
            )

            Process
            {

                # LIST EXISTING VALUES FOR THE SELECTING STAUS PAGE
                # Default profile values
                $EnrollmentPage_Values = Get-EnrollmentStatusPage -id $id
                $EnrollmentPage_DisplayName = $EnrollmentPage_Values.displayName
                $EnrollmentPage_Description = $EnrollmentPage_Values.description
                $EnrollmentPage_showInstallationProgress = $EnrollmentPage_Values.showInstallationProgress
                $EnrollmentPage_blockDeviceSetupRetryByUser = $EnrollmentPage_Values.blockDeviceSetupRetryByUser
                $EnrollmentPage_allowDeviceResetOnInstallFailure = $EnrollmentPage_Values.allowDeviceResetOnInstallFailure
                $EnrollmentPage_allowLogCollectionOnInstallFailure = $EnrollmentPage_Values.allowLogCollectionOnInstallFailure
                $EnrollmentPage_customErrorMessage = $EnrollmentPage_Values.customErrorMessage
                $EnrollmentPage_installProgressTimeoutInMinutes = $EnrollmentPage_Values.installProgressTimeoutInMinutes
                $EnrollmentPage_allowDeviceUseOnInstallFailure = $EnrollmentPage_Values.allowDeviceUseOnInstallFailure

                If (!($HideProgress))
                {
                    $HideProgress = $EnrollmentPage_showInstallationProgress
                }

                If (!($BlockDeviceUntilComplete))
                {
                    $BlockDeviceUntilComplete = $EnrollmentPage_blockDeviceSetupRetryByUser
                }

                If (!($AllowCollectLogs))
                {
                    $AllowCollectLogs = $EnrollmentPage_allowLogCollectionOnInstallFailure
                }

                If (!($AllowUseOnFailure))
                {
                    $AllowUseOnFailure = $EnrollmentPage_allowDeviceUseOnInstallFailure
                }

                If (($Message -eq ""))
                {
                    $Message = $EnrollmentPage_customErrorMessage
                }

                If (($Description -eq $null))
                {
                    $Description = $EnrollmentPage_Description
                }

                If (($DisplayName -eq $null))
                {
                    $DisplayName = $EnrollmentPage_DisplayName
                }

                If (!($AllowResetOnError))
                {
                    $AllowResetOnError = $EnrollmentPage_allowDeviceResetOnInstallFailure
                }

                If (($TimeoutInMinutes -eq ""))
                {
                    $TimeoutInMinutes = $EnrollmentPage_installProgressTimeoutInMinutes
                }

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/deviceEnrollmentConfigurations"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"
                $json = @"
{
    "@odata.type": "#microsoft.graph.windows10EnrollmentCompletionPageConfiguration",
    "displayName": "$DisplayName",
    "description": "$description",
    "showInstallationProgress": "$HideProgress",
    "blockDeviceSetupRetryByUser": "$BlockDeviceUntilComplete",
    "allowDeviceResetOnInstallFailure": "$AllowResetOnError",
    "allowLogCollectionOnInstallFailure": "$AllowCollectLogs",
    "customErrorMessage": "$Message",
    "installProgressTimeoutInMinutes": "$TimeoutInMinutes",
    "allowDeviceUseOnInstallFailure": "$AllowUseOnFailure"
}
"@

                Write-Verbose "PATCH $uri`n$json"

                try
                {
                    Invoke-MgGraphRequest -Uri $uri -Method PATCH -Body $json -ContentType "application/json" -OutputType PSObject
                } catch
                {
                    Write-Error $_.Exception
                }

            }

        }


        Function Remove-EnrollmentStatusPage()
        {
            <#
.SYNOPSIS
Remove a specific enrollment status page
.DESCRIPTION
The Remove-EnrollmentStatusPage allows you to remove a specific enrollment status page
.PARAMETER id
Mandatory, the ID (GUID) of the profile to be retrieved.
.EXAMPLE
Remove-EnrollmentStatusPage -id $id
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $True, ValueFromPipelineByPropertyName = $True)] $id
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/deviceEnrollmentConfigurations"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource/$id"

                Write-Verbose "DELETE $uri"

                try
                {
                    Invoke-MgGraphRequest -Uri $uri -Method DELETE
                } catch
                {
                    Write-Error $_.Exception
                }

            }

        }


        Function Invoke-AutopilotSync()
        {
            <#
.SYNOPSIS
Initiates a synchronization of Windows Autopilot devices between the Autopilot deployment service and Intune.

.DESCRIPTION
The Invoke-AutopilotSync cmdlet initiates a synchronization between the Autopilot deployment service and Intune.
This can be done after importing new devices, to ensure that they appear in Intune in the list of registered
Autopilot devices. See https://developer.microsoft.com/en-us/graph/docs/api-reference/beta/api/intune_enrollment_windowsautopilotsettings_sync
for more information.

.EXAMPLE
Initiate a synchronization.

Invoke-AutopilotSync
#>
            [cmdletbinding()]
            param
            (
            )
            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotSettings/sync"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"

            Write-Verbose "POST $uri"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method Post
            } catch
            {
                Write-Error $_.Exception
            }

        }

        Function Get-AutopilotSyncInfo()
        {
            <#
    .SYNOPSIS
    Returns details about the last Autopilot sync.

    .DESCRIPTION
    The Get-AutopilotSyncInfo cmdlet retrieves details about the sync status between Intune and the Autopilot service.
    See https://docs.microsoft.com/en-us/graph/api/resources/intune-enrollment-windowsautopilotsettings?view=graph-rest-beta
    for more information.

    .EXAMPLE
    Get-AutopilotSyncInfo
    #>
            [cmdletbinding()]
            param
            (
            )
            # Defining Variables
            $graphApiVersion = "beta"
            $Resource = "deviceManagement/windowsAutopilotSettings"
            $uri = "https://graph.microsoft.com/$graphApiVersion/$Resource"

            Write-Verbose "GET $uri"

            try
            {
                Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
            } catch
            {
                Write-Error $_.Exception
            }

        }

        #endregion


        Function Import-AutopilotCSV()
        {
            <#
.SYNOPSIS
Adds a batch of new devices into Windows Autopilot.

.DESCRIPTION
The Import-AutopilotCSV cmdlet processes a list of new devices (contained in a CSV file) using a several of the other cmdlets included in this module. It is a convenient wrapper to handle the details. After the devices have been added, the cmdlet will continue to check the status of the import process. Once all devices have been processed (successfully or not) the cmdlet will complete. This can take several minutes, as the devices are processed by Intune as a background batch process.

.PARAMETER csvFile
The file containing the list of devices to be added.

.PARAMETER groupTag
An optional identifier or tag that can be associated with this device, useful for grouping devices using Entra dynamic groups. This value overrides an Group Tag value specified in the CSV file.

.EXAMPLE
Add a batch of devices to Windows Autopilot for the current Entra tenant.

Import-AutopilotCSV -csvFile C:\Devices.csv
#>
            [cmdletbinding()]
            param
            (
                [Parameter(Mandatory = $true)] $csvFile,
                [Parameter(Mandatory = $false)] [Alias("orderIdentifier")] $groupTag = ""
            )

            # Read CSV and process each device
            $devices = Import-Csv $csvFile
            $importedDevices = @()
            foreach ($device in $devices)
            {
                if ($groupTag -ne "")
                {
                    $o = $groupTag
                } elseif ($device.'Group Tag' -ne "")
                {
                    $o = $device.'Group Tag'
                } else
                {
                    $o = $device.'OrderID'
                }
                Add-AutopilotImportedDevice -serialNumber $device.'Device Serial Number' -hardwareIdentifier $device.'Hardware Hash' -groupTag $o -assignedUser $device.'Assigned User'
            }

            # While we could keep a list of all the IDs that we added and then check each one, it is
            # easier to just loop through all of them
            $processingCount = 1
            while ($processingCount -gt 0)
            {
                $deviceStatuses = @(Get-AutopilotImportedDevice)
                $deviceCount = $deviceStatuses.Length

                # Check to see if any devices are still processing
                $processingCount = 0
                foreach ($device in $deviceStatuses)
                {
                    if ($device.state.deviceImportStatus -eq "unknown")
                    {
                        $processingCount = $processingCount + 1
                    }
                }
                Write-Host "Waiting for $processingCount of $deviceCount"

                # Still processing? Sleep before trying again.
                if ($processingCount -gt 0)
                {
                    Start-Sleep 15
                }
            }

            # Display the statuses
            $deviceStatuses | ForEach-Object {
                Write-Host "Serial number $($_.serialNumber): $($_.state.deviceImportStatus) $($_.state.deviceErrorCode) $($_.state.deviceErrorName)"
            }

            # Cleanup the imported device records
            $deviceStatuses | ForEach-Object {
                Remove-AutopilotImportedDevice -id $_.id
            }
        }


        Function Get-AutopilotEvent()
        {
            <#
.SYNOPSIS
Gets Windows Autopilot deployment events.

.DESCRIPTION
The Get-AutopilotEvent cmdlet retrieves the list of deployment events (the data that you would see in the "Autopilot deployments" report in the Intune portal).

.EXAMPLE
Get a list of all Windows Autopilot events

Get-AutopilotEvent
#>
            [cmdletbinding()]
            param
            (
            )

            Process
            {

                # Defining Variables
                $graphApiVersion = "beta"
                $Resource = "deviceManagement/autopilotEvents"
                $uri = "https://graph.microsoft.com/$graphApiVersion/$($Resource)"

                try
                {
                    $response = Invoke-MgGraphRequest -Uri $uri -Method Get -OutputType PSObject
                    $devices = $response.value
                    $devicesNextLink = $response."@odata.nextLink"

                    while ($null -ne $devicesNextLink)
                    {
                        $devicesResponse = (Invoke-MgGraphRequest -Uri $devicesNextLink -Method Get -OutputType PSObject)
                        $devicesNextLink = $devicesResponse."@odata.nextLink"
                        $devices += $devicesResponse.value
                    }

                    $devices
                } catch
                {
                    Write-Error $_.Exception
                }
            }
        }

        function getdevicesandusers()
        {
            $alldevices = getallpagination -url "https://graph.microsoft.com/beta/devicemanagement/manageddevices"
            $outputarray = @()
            foreach ($value in $alldevices)
            {
                $objectdetails = [pscustomobject]@{
                    DeviceID        = $value.id
                    DeviceName      = $value.deviceName
                    OSVersion       = $value.operatingSystem
                    PrimaryUser     = $value.userPrincipalName
                    operatingSystem = $value.operatingSystem
                    AADID           = $value.azureActiveDirectoryDeviceId
                    SerialNumber    = $value.serialnumber

                }


                $outputarray += $objectdetails

            }

            return $outputarray
        }

        function getallpagination ()
        {
            <#
    .SYNOPSIS
    This function is used to grab all items from Graph API that are paginated
    .DESCRIPTION
    The function connects to the Graph API Interface and gets all items from the API that are paginated
    .EXAMPLE
    getallpagination -url "https://graph.microsoft.com/v1.0/groups"
     Returns all items
    .NOTES
     NAME: getallpagination
    #>
            [cmdletbinding()]

            param
            (
                $url
            )
            $response = (Invoke-MgGraphRequest -Uri $url -Method Get -OutputType PSObject)
            $alloutput = $response.value

            $alloutputNextLink = $response."@odata.nextLink"

            while ($null -ne $alloutputNextLink)
            {
                $alloutputResponse = (Invoke-MgGraphRequest -Uri $alloutputNextLink -Method Get -OutputType PSObject)
                $alloutputNextLink = $alloutputResponse."@odata.nextLink"
                $alloutput += $alloutputResponse.value
            }

            return $alloutput
        }


        function check-importeddevice
        {
            <#
    .SYNOPSIS
    This function is used to check if a device identifier (Windows) already exists in the Intune environment
    .DESCRIPTION
    This function is used to check if a device identifier (Windows) already exists in the Intune environment
    .EXAMPLE
    check-importeddevice -manufacturer "Microsoft Corporation" -model "Virtual Machine" -serial "xxxxx"
    Returns true or false
    .NOTES
    NAME: check-importeddevice
    #>
            [cmdletbinding()]

            param
            (
                $manufacturer,
                $model,
                $serial
            )
            ##Check it exists
            $uri = "https://graph.microsoft.com/beta/deviceManagement/importedDeviceIdentities/searchExistingIdentities"
            $json = @"
    {
        "importedDeviceIdentities": [
            {
                "importedDeviceIdentifier": "$manufacturer,$model,$serial",
                "importedDeviceIdentityType": "manufacturerModelSerial"
            }
        ]
    }
"@
            $response = (Invoke-MgGraphRequest -Uri $uri -Method Post -Body $json -OutputType PSObject).value


            if (!$response)
            {
                return $false
            } else
            {
                return $true
            }

        }


        function import-deviceidentifier
        {
            <#
.SYNOPSIS
This function is used to import a device identifier (Windows) already exists in the Intune environment
.DESCRIPTION
This function is used to import a device identifier (Windows) already exists in the Intune environment
.EXAMPLE
import-deviceidentifier -manufacturer "Microsoft Corporation" -model "Virtual Machine" -serial "xxxxx"
Returns true or false
.NOTES
NAME: import-deviceidentifier
#>
            [cmdletbinding()]

            param
            (
                $manufacturer,
                $model,
                $serial
            )
            ##Send it
            $uri = "https://graph.microsoft.com/beta/deviceManagement/importedDeviceIdentities/importDeviceIdentityList"

            $json = @"
{
"importedDeviceIdentities": [
    {
        "importedDeviceIdentifier": "$manufacturer,$model,$serial",
        "importedDeviceIdentityType": "manufacturerModelSerial"
    }
],
"overwriteImportedDeviceIdentities": false
}
"@
            Invoke-MgGraphRequest -Uri $uri -Method Post -Body $json -OutputType PSObject
        }



        # Connect
        if (($AppId -ne "") -and ($AppSecret -ne ""))
        {
            Set-MgGraphOption -DisableLoginByWAM $true
            Connect-ToGraph -AppId $AppId -AppSecret $AppSecret -Tenant $TenantId | Out-Null
        } elseif ($CertificateThumbprint -ne "")
        {
            Connect-ToGraph -AppId $AppId -CertificateThumbprint $CertificateThumbprint -Tenant $TenantId | Out-Null
        } elseif ($CertificateSubjectName -ne "")
        {
            Connect-ToGraph -AppId $AppId -CertificateSubjectName $CertificateSubjectName -Tenant $TenantId | Out-Null
        } else
        {
            ##Disable WAM for this process only (setx only changes the persisted user variable, not the running session)
            $script:wamOverridden = $true
            $script:previousMsalForceWam = $env:MSAL_FORCE_WAM
            $env:MSAL_FORCE_WAM = "0"
            $graph = Connect-ToGraph -scopes "Device.ReadWrite.All, DeviceManagementManagedDevices.ReadWrite.All, DeviceManagementServiceConfig.ReadWrite.All, DeviceManagementScripts.ReadWrite.All"
            Write-Host "Connected to Intune tenant $($graph.TenantId)"
            if ($AddToGroup)
            {
                $aadId = Connect-ToGraph -scopes "Group.ReadWrite.All, Device.ReadWrite.All, DeviceManagementManagedDevices.ReadWrite.All, DeviceManagementServiceConfig.ReadWrite.All, GroupMember.ReadWrite.All, DeviceManagementScripts.ReadWrite.All"
                Write-Host "Connected to Entra tenant $($aadId.TenantId)"
            }
        }

        # Force the output to a file
        if ($OutputFile -eq "")
        {
            $OutputFile = "$($env:TEMP)\autopilot.csv"
        }
    }
}



Process
{

    ##Check ImportCSV is empty
    if ($InputFile -eq "")
    {

        foreach ($comp in $Name)
        {
            $bad = $false

            # Get a CIM session
            if ($comp -eq "localhost")
            {
                $session = New-CimSession
            } else
            {
                $session = New-CimSession -ComputerName $comp -Credential $Credential
            }

            # Get the common properties.
            Write-Verbose "Checking $comp"
            $serial = (Get-CimInstance -CimSession $session -Class Win32_BIOS).SerialNumber

            if ($identifier)
            {
                $cs = Get-CimInstance -CimSession $session -Class Win32_ComputerSystem
                $make = $cs.Manufacturer.Trim().Replace(".", "").Replace(",", "")
                $model = $cs.Model.Trim().Replace(".", "").Replace(",", "")

            } else
            {
                # Get the hash (if available)
                $devDetail = (Get-CimInstance -CimSession $session -Namespace root/cimv2/mdm/dmmap -Class MDM_DevDetail_Ext01 -Filter "InstanceID='Ext' AND ParentID='./DevDetail'")
                if ($devDetail)
                {
                    $hash = $devDetail.DeviceHardwareData
                } else
                {
                    $bad = $true
                    $hash = ""
                }

                # If the hash isn't available, get the make and model
                if ($bad)
                {
                    $cs = Get-CimInstance -CimSession $session -Class Win32_ComputerSystem
                    $make = $cs.Manufacturer.Trim()
                    $model = $cs.Model.Trim()
                    if ($Partner)
                    {
                        $bad = $false
                    }
                } else
                {
                    $make = ""
                    $model = ""
                }
            }
            # Getting the PKID is generally problematic for anyone other than OEMs, so let's skip it here
            $product = ""

            # Depending on the format requested, create the necessary object
            if ($Partner)
            {
                # Create a pipeline object
                $c = New-Object psobject -Property @{
                    "Device Serial Number" = $serial
                    "Windows Product ID"   = $product
                    "Hardware Hash"        = $hash
                    "Manufacturer name"    = $make
                    "Device model"         = $model
                }
                # From spec:
                # "Manufacturer Name" = $make
                # "Device Name" = $model

            } elseif ($identifier)
            {
                # Create a pipeline object
                $c = New-Object psobject -Property @{
                    "Serial"       = $serial
                    "Manufacturer" = $make
                    "Model"        = $model
                }
            } else
            {
                # Create a pipeline object
                $c = New-Object psobject -Property @{
                    "Device Serial Number" = $serial
                    "Windows Product ID"   = $product
                    "Hardware Hash"        = $hash
                }

                if ($GroupTag -ne "")
                {
                    Add-Member -InputObject $c -NotePropertyName "Group Tag" -NotePropertyValue $GroupTag
                }
                if ($AssignedUser -ne "")
                {
                    Add-Member -InputObject $c -NotePropertyName "Assigned User" -NotePropertyValue $AssignedUser
                }
            }

            # Write the object to the pipeline or array
            if ($bad)
            {
                # Report an error when the hash isn't available
                Write-Error -Message "Unable to retrieve device hardware data (hash) from computer $comp" -Category DeviceError
            } elseif ($OutputFile -eq "")
            {
                if ($QRCode)
                {
                    $qrDevices += $c
                } else
                {
                    $c
                }
            } else
            {
                $computers += $c
                if ($QRCode)
                {
                    $qrDevices += $c
                }
                Write-Host "Gathered details for device with serial number: $serial"
            }

            Remove-CimSession $session
        }
    } elseif (-not $identifier)
    {
        Write-Warning "-InputFile is only supported with -identifier, the file will be ignored and nothing will be gathered or imported"
    } else
    {
        write-host "CSV Imported, skipping device check"
    }

}

End
{
    if ($OutputFile -ne "")
    {
        if ($Append)
        {
            if (Test-Path $OutputFile)
            {
                if ($identifier)
                {
                    # Identifier CSVs are written without a header row
                    $computers += Import-Csv -Path $OutputFile -Header "Manufacturer", "Model", "Serial"
                } else
                {
                    $computers += Import-Csv -Path $OutputFile
                }
            }
        }
        if ($Partner)
        {
            $computers | Select-Object "Device Serial Number", "Windows Product ID", "Hardware Hash", "Manufacturer name", "Device model" | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Out-File $OutputFile
        } elseif ($AssignedUser -ne "")
        {
            $computers | Select-Object "Device Serial Number", "Windows Product ID", "Hardware Hash", "Group Tag", "Assigned User" | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Out-File $OutputFile
        } elseif ($GroupTag -ne "")
        {
            $computers | Select-Object "Device Serial Number", "Windows Product ID", "Hardware Hash", "Group Tag" | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Out-File $OutputFile
        } elseif ($identifier)
        {
            $computers | Select-Object "Manufacturer", "Model", "Serial" | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Select-Object -Skip 1 | Out-File $OutputFile
        } else
        {
            $computers | Select-Object "Device Serial Number", "Windows Product ID", "Hardware Hash" | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Out-File $OutputFile
        }
    }
    if ($QRCode)
    {
        if ($Partner -or $identifier)
        {
            Write-Error "-QRCode needs the hardware hash and cannot be combined with -Partner or -identifier."
        }
        foreach ($device in $qrDevices)
        {
            $parts = @(Get-AutopilotQrParts -Device $device -Groups $AddToGroup -ComputerName $AssignedComputerName -PartSize $QRPartSize)
            Write-Host "$($parts.Count) QR code(s) for device with serial number: $($device.'Device Serial Number')"
            Show-AutopilotQrCodes -Parts $parts -Serial $device."Device Serial Number" -Path $QRCodePath -Seconds $QRDelay
        }
    }
    if ($Online)
    {

        if ($identifier)
        {
            if ($InputFile)
            {
                ##Import the CSV
                Import-Csv $InputFile -header "Manufacturer", "Model", "Serial" | ForEach-Object {
                    $serial = $_.Serial
                    $manufacturer = $_.Manufacturer
                    $model = $_.Model
                    write-host "Checking if device $serial exists in AutoPilot"
                    $exists = check-importeddevice -manufacturer $manufacturer -model $model -serial $serial
                    if ($exists -eq $false)
                    {
                        write-host "Device $serial does not exist in AutoPilot, adding it"
                        $import = import-deviceidentifier -manufacturer $manufacturer -model $model -serial $serial
                        write-host "Device $serial added to AutoPilot"
                    } else
                    {
                        write-host "Device $serial already exists in AutoPilot"
                    }
                }
            } else
            {
                $computers | ForEach-Object {
                    $serial = $_.Serial
                    $manufacturer = $_.Manufacturer
                    $model = $_.Model
                    write-host "Checking if device $serial exists in AutoPilot"
                    $exists = check-importeddevice -manufacturer $manufacturer -model $model -serial $serial
                    if ($exists -eq $false)
                    {
                        write-host "Device $serial does not exist in AutoPilot, adding it"
                        import-deviceidentifier -manufacturer $manufacturer -model $model -serial $serial
                        write-host "Device $serial added to AutoPilot"
                    } else
                    {
                        write-host "Device $serial already exists in AutoPilot"
                    }
                }
            }

        }

        else
        {
            # Removes an existing device from Intune, Autopilot and Entra ID (in Microsoft's recommended order)
            # Returns $true when the Autopilot record is gone and the device can be imported again
            function Remove-ExistingAutopilotDevice
            {
                param(
                    [Parameter(Mandatory = $true)] $AutopilotDevice,
                    [Parameter(Mandatory = $true)] [string] $SerialNumber
                )
                $escapedSerial = $SerialNumber.Replace("'", "''")
                $aadDeviceIds = @()
                if ($AutopilotDevice.azureActiveDirectoryDeviceId)
                {
                    $aadDeviceIds += $AutopilotDevice.azureActiveDirectoryDeviceId
                }
                try
                {
                    # 1. Intune - exact match on serial number (startsWith could match other devices)
                    $managedDevices = @((Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/beta/deviceManagement/managedDevices?`$filter=serialNumber eq '$escapedSerial'" -Method GET -OutputType PSObject -ErrorAction Stop).value)
                    if ($managedDevices.Count -eq 0)
                    {
                        Write-Host "Device $SerialNumber not found in Intune"
                    }
                    foreach ($managedDevice in $managedDevices)
                    {
                        if ($managedDevice.azureADDeviceId)
                        {
                            $aadDeviceIds += $managedDevice.azureADDeviceId
                        }
                        Write-Host "Deleting device $SerialNumber ($($managedDevice.id)) from Intune"
                        Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/beta/deviceManagement/managedDevices/$($managedDevice.id)" -Method DELETE -ErrorAction Stop
                    }

                    # 2. Autopilot
                    Write-Host "Deleting device $SerialNumber from Autopilot"
                    Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/beta/deviceManagement/windowsAutopilotDeviceIdentities/$($AutopilotDevice.id)" -Method DELETE -ErrorAction Stop

                    # Autopilot deletion is asynchronous - wait until the record is gone before re-importing
                    $deleteDeadline = (Get-Date).AddMinutes(15)
                    do
                    {
                        Start-Sleep -Seconds 15
                        $stillThere = Get-AutopilotDevice -serial $SerialNumber | Where-Object { $_.serialNumber -eq $SerialNumber }
                        if ($stillThere)
                        {
                            Write-Host "Waiting for Autopilot to remove device $SerialNumber"
                        }
                    } while ($stillThere -and (Get-Date) -lt $deleteDeadline)
                    if ($stillThere)
                    {
                        Write-Warning "Device $SerialNumber is still registered in Autopilot after 15 minutes, skipping re-import"
                        return $false
                    }
                    Write-Host "Device $SerialNumber deleted from Autopilot"

                    # 3. Entra ID
                    foreach ($aadDeviceId in ($aadDeviceIds | Where-Object { $_ -and $_ -ne "00000000-0000-0000-0000-000000000000" } | Select-Object -Unique))
                    {
                        $aadObjects = @((Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/beta/devices?`$filter=deviceId eq '$aadDeviceId'" -Method GET -OutputType PSObject -ErrorAction Stop).value)
                        foreach ($aadObject in $aadObjects)
                        {
                            Write-Host "Deleting device $SerialNumber ($($aadObject.id)) from Entra ID"
                            Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/beta/devices/$($aadObject.id)" -Method DELETE -ErrorAction Stop
                        }
                    }
                    return $true
                } catch
                {
                    Write-Warning "Failed to delete device $($SerialNumber): $($_.Exception.Message)"
                    return $false
                }
            }

            if (-not $newdevice)
            {
                Write-Host "Checking for existing devices in Autopilot"
            }

            $importStart = Get-Date
            $imported = @()          # import records (importedWindowsAutopilotDeviceIdentities) to wait for
            $existingDevices = @()   # devices that already existed and were updated in place

            foreach ($computer in $computers)
            {
                # Always use the serial number of the device being processed, never the leftover $serial from the Process block
                $currentSerial = $computer.'Device Serial Number'
                $existing = $null
                if (-not $newdevice)
                {
                    # Update existing devices by Thiago Beier https://twitter.com/thiagobeier https://www.linkedin.com/in/tbeier/
                    $existing = Get-AutopilotDevice -serial $currentSerial | Where-Object { $_.serialNumber -eq $currentSerial } | Select-Object -First 1
                }

                $action = "add"
                if ($existing)
                {
                    Write-Host "Device $currentSerial already exists in Autopilot"
                    Write-Host "AutoPilot indicates model is a $($existing.model), last checked-in $($existing.lastContactedDateTime)."
                    if ($delete)
                    {
                        $action = "delete"
                    } elseif ($updatetag -or $Force)
                    {
                        $action = "update"
                    } else
                    {
                        $choice = Read-Host "Device $currentSerial exists. Do you want to delete or update? (delete/update)"
                        if ($choice -eq "delete" -or $choice -eq "update")
                        {
                            $action = $choice
                        } else
                        {
                            Write-Warning "Invalid choice '$choice', skipping device $currentSerial"
                            $action = "skip"
                        }
                    }
                }

                switch ($action)
                {
                    "delete"
                    {
                        if (Remove-ExistingAutopilotDevice -AutopilotDevice $existing -SerialNumber $currentSerial)
                        {
                            Write-Host "Adding device $currentSerial back to Autopilot"
                            $imported += Add-AutopilotImportedDevice -serialNumber $currentSerial -hardwareIdentifier $computer.'Hardware Hash' -groupTag $computer.'Group Tag' -assignedUser $computer.'Assigned User'
                        }
                    }
                    "update"
                    {
                        if ($GroupTag -ne "")
                        {
                            Write-Host "Updating group tag on existing device $currentSerial to '$GroupTag'"
                            Set-AutopilotDevice -id $existing.id -groupTag $GroupTag | Out-Null
                        } else
                        {
                            # Don't overwrite an existing group tag with an empty value
                            Write-Host "No -GroupTag specified, leaving existing group tag on $currentSerial unchanged"
                        }
                        $existingDevices += $existing
                    }
                    "skip"
                    {
                    }
                    default
                    {
                        Write-Host "Adding new device serial $currentSerial"
                        $imported += Add-AutopilotImportedDevice -serialNumber $currentSerial -hardwareIdentifier $computer.'Hardware Hash' -groupTag $computer.'Group Tag' -assignedUser $computer.'Assigned User'
                    }
                }
            }

            # Wait until the devices have been imported
            # Drop failed imports (the helper functions write an error and return nothing), otherwise
            # Get-AutopilotImportedDevice -id $null would return every import record in the tenant
            $imported = @($imported | Where-Object { $_ -and $_.id })
            $current = @()
            if ($imported.Count -gt 0)
            {
                $importDeadline = (Get-Date).AddMinutes(30)
                $processingCount = 1
                while ($processingCount -gt 0)
                {
                    $current = @()
                    $processingCount = 0
                    foreach ($importRecord in $imported)
                    {
                        $device = Get-AutopilotImportedDevice -id $importRecord.id
                        if (-not $device)
                        {
                            # Lookup failed (e.g. throttling) - try again on the next pass
                            $processingCount = $processingCount + 1
                            continue
                        }
                        if ($device.state.deviceImportStatus -eq "unknown" -or $device.state.deviceImportStatus -eq "pending")
                        {
                            $processingCount = $processingCount + 1
                        }
                        $current += $device
                    }
                    Write-Host "Waiting for $processingCount of $($imported.Count) to be imported"
                    if ($processingCount -gt 0)
                    {
                        if ((Get-Date) -gt $importDeadline)
                        {
                            Write-Warning "Timed out after 30 minutes waiting for $processingCount device(s) to be imported"
                            break
                        }
                        Start-Sleep 30
                    }
                }
                $importDuration = (Get-Date) - $importStart
                $importSeconds = [Math]::Ceiling($importDuration.TotalSeconds)
                $successCount = 0
                $current | ForEach-Object {
                    Write-Host "$($_.serialNumber): $($_.state.deviceImportStatus) $($_.state.deviceErrorCode) $($_.state.deviceErrorName)"
                    if ($_.state.deviceImportStatus -eq "complete")
                    {
                        $successCount = $successCount + 1
                    }
                }
                Write-Host "$successCount devices imported successfully. Elapsed time to complete import: $importSeconds seconds"
            }

            # Wait until the devices can be found in Intune (should sync automatically)
            $syncStart = Get-Date
            $syncDeadline = (Get-Date).AddMinutes(60)
            $autopilotDevices = @()
            $processingCount = 1
            while ($processingCount -gt 0)
            {
                $autopilotDevices = @()
                $processingCount = 0
                $current | ForEach-Object {
                    if ($_.state.deviceImportStatus -eq "complete")
                    {
                        $registrationId = $_.state.deviceRegistrationId
                        if (-not $registrationId)
                        {
                            $processingCount = $processingCount + 1
                            return
                        }
                        $device = Get-AutopilotDevice -id $registrationId
                        if (-not $device)
                        {
                            $processingCount = $processingCount + 1
                        }
                        $autopilotDevices += $device
                    }
                }
                $deviceCount = $autopilotDevices.Length
                Write-Host "Waiting for $processingCount of $deviceCount to be synced"
                if ($processingCount -gt 0)
                {
                    if ((Get-Date) -gt $syncDeadline)
                    {
                        Write-Warning "Timed out after 60 minutes waiting for $processingCount device(s) to sync"
                        break
                    }
                    Start-Sleep 30
                }
            }
            # Devices that already existed are also targets for group membership, naming and assignment
            $autopilotDevices = @($autopilotDevices | Where-Object { $_ }) + @($existingDevices)
            $syncDuration = (Get-Date) - $syncStart
            $syncSeconds = [Math]::Ceiling($syncDuration.TotalSeconds)
            Write-Host "All devices synced. Elapsed time to complete sync: $syncSeconds seconds"

            ##Only do this when updatetag is set
            if ($UpdateTag)
            {
                $current | Where-Object { $_.id } | ForEach-Object { Remove-AutopilotImportedDevice -id $_.id }
                try
                {
                    Invoke-AutopilotSync -ErrorAction Stop
                } catch
                {
                    Write-Host "$($_.exception.message)"
                    Write-Host "An error occurred. Waiting for 12,5 minutes before retrying..."
                    Start-Sleep -Seconds 750
                    Invoke-AutopilotSync
                }
            }

            $emptyGuid = "00000000-0000-0000-0000-000000000000"

            # Add the devices to the specified Entra groups
            if ($AddToGroup)
            {
                foreach ($ADGroup in ($AddToGroup | Where-Object { $_ }))
                {
                    $escapedGroup = $ADGroup.Replace("'", "''")
                    $guri = "https://graph.microsoft.com/beta/groups?`$filter=displayName eq '$escapedGroup'&`$select=id,displayName"
                    $aadGroups = @((Invoke-MgGraphRequest -Uri $guri -Method GET -OutputType PSObject).value)
                    if ($aadGroups.Count -eq 0)
                    {
                        Write-Error "Unable to find group $ADGroup"
                        continue
                    }
                    if ($aadGroups.Count -gt 1)
                    {
                        Write-Error "Found $($aadGroups.Count) groups named '$ADGroup', skipping. Group names used with -AddToGroup must be unique."
                        continue
                    }
                    $egrpid = $aadGroups[0].id
                    $addedCount = 0
                    foreach ($apDevice in $autopilotDevices)
                    {
                        $entraDeviceId = $apDevice.azureActiveDirectoryDeviceId
                        if (-not $entraDeviceId -or $entraDeviceId -eq $emptyGuid)
                        {
                            Write-Warning "Device $($apDevice.serialNumber) has no Entra device yet, skipping group $ADGroup"
                            continue
                        }
                        $uri = "https://graph.microsoft.com/beta/devices?`$filter=deviceId eq '$entraDeviceId'&`$select=id,displayName"
                        $aadDevice = @((Invoke-MgGraphRequest -Uri $uri -Method GET -OutputType PSObject -SkipHttpErrorCheck).value) | Select-Object -First 1
                        if (-not $aadDevice)
                        {
                            Write-Error "Unable to find Entra device with ID $entraDeviceId"
                            continue
                        }
                        $eguri = "https://graph.microsoft.com/beta/groups/$egrpid/members/`$ref"
                        $json = @{ "@odata.id" = "https://graph.microsoft.com/beta/directoryObjects/$($aadDevice.id)" } | ConvertTo-Json
                        try
                        {
                            Invoke-MgGraphRequest -Method POST -Uri $eguri -Body $json -ContentType "application/json" -OutputType PSObject -ErrorAction Stop | Out-Null
                            Write-Host "Added device $($aadDevice.displayName) to group $ADGroup"
                            $addedCount++
                        } catch
                        {
                            # Graph returns 400 "added object references already exist" when the device is already a member
                            if ("$($_.ErrorDetails.Message) $($_.Exception.Message)" -match "already exist")
                            {
                                Write-Host "Device $($aadDevice.displayName) is already a member of group $ADGroup"
                            } else
                            {
                                Write-Error "Failed to add device $($aadDevice.displayName) to group $($ADGroup): $($_.Exception.Message)"
                            }
                        }
                    }
                    Write-Host "Added $addedCount device(s) to group '$ADGroup' ($egrpid)"
                }
            }

            # Assign the computer name
            if ($AssignedComputerName -ne "")
            {
                if (@($autopilotDevices).Count -gt 1)
                {
                    Write-Warning "-AssignedComputerName '$AssignedComputerName' is being applied to $(@($autopilotDevices).Count) devices - they will all get the same name"
                }
                $autopilotDevices | ForEach-Object {
                    Set-AutopilotDevice -id $_.Id -displayName $AssignedComputerName
                }
            }

            # Wait for assignment (if specified)
            if ($Assign)
            {
                $assignStart = Get-Date
                $assignDeadline = (Get-Date).AddMinutes(60)
                $processingCount = 1
                while ($processingCount -gt 0)
                {
                    $processingCount = 0
                    $autopilotDevices | ForEach-Object {
                        $device = Get-AutopilotDevice -id $_.id -expand
                        if (-not ("$($device.deploymentProfileAssignmentStatus)".StartsWith("assigned")))
                        {
                            $processingCount = $processingCount + 1
                        }
                    }
                    $deviceCount = $autopilotDevices.Length
                    Write-Host "Waiting for $processingCount of $deviceCount to be assigned"
                    if ($processingCount -gt 0)
                    {
                        if ((Get-Date) -gt $assignDeadline)
                        {
                            Write-Warning "Timed out after 60 minutes waiting for $processingCount device(s) to be assigned a profile"
                            break
                        }
                        Start-Sleep 30
                    }
                }
                $assignDuration = (Get-Date) - $assignStart
                $assignSeconds = [Math]::Ceiling($assignDuration.TotalSeconds)
                if ($processingCount -eq 0)
                {
                    Write-Host "Profiles assigned to all devices. Elapsed time to complete assignment: $assignSeconds seconds"
                }
                if ($Wipe)
                {
                    # Wipe each processed device (not just the last serial gathered in the Process block)
                    foreach ($apDevice in $autopilotDevices)
                    {
                        $wipeIds = @()
                        if ($apDevice.managedDeviceId -and $apDevice.managedDeviceId -ne $emptyGuid)
                        {
                            $wipeIds += $apDevice.managedDeviceId
                        } else
                        {
                            $escapedSerial = "$($apDevice.serialNumber)".Replace("'", "''")
                            $deviceuri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=serialNumber eq '$escapedSerial'&`$select=id"
                            $wipeIds += @((Invoke-MgGraphRequest -Uri $deviceuri -Method GET -OutputType PSObject -SkipHttpErrorCheck).value | Where-Object { $_.id } | ForEach-Object { $_.id })
                        }
                        if ($wipeIds.Count -eq 0)
                        {
                            Write-Warning "Device $($apDevice.serialNumber) is not managed by Intune, skipping wipe"
                            continue
                        }
                        foreach ($deviceid in $wipeIds)
                        {
                            Write-Host "Sending a wipe to $($apDevice.serialNumber) ($deviceid)"
                            $wipeuri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices/$deviceid/wipe"
                            $wipebody = @{
                                keepEnrollmentData = $false
                                keepUserData       = $false
                            } | ConvertTo-Json
                            Invoke-MgGraphRequest -Uri $wipeuri -Method POST -Body $wipebody -ContentType "application/json"
                            Write-Host "Wipe sent to $deviceid"
                        }
                    }
                }
                if ($Sysprep)
                {
                    ##Send a sysprep
                    Start-Process -NoNewWindow -FilePath "C:\windows\system32\sysprep\sysprep.exe" -ArgumentList "/oobe /reboot /quiet"
                    Write-Host "Sysprep executed"
                }
                if ($preprov)
                {
                    ##Create directory in %temp%
                    $path = $env:TEMP + "\preprov"
                    New-Item -Path $path -ItemType Directory
                    $uri = "https://github.com/andrew-s-taylor/WindowsAutopilotInfo/raw/main/windowskey-autoit.exe"
                    ##Download it
                    $output = "$path\windowskey-autoit.exe"
                    Invoke-WebRequest -Uri $uri -OutFile $output -UseBasicParsing
                    Write-Host "File downloaded to $output"
                    ##Run it
                    &$output

                }
                if ($ChangePK -ne "")
                {
                    # Run ChangePK.exe
                    Write-Host "Starting ChangePK"
                    Start-Process -NoNewWindow -Wait -FilePath "c:\windows\system32\changepk.exe" -ArgumentList "/ProductKey $ChangePK /NoUI /NoReboot"
                    Restart-Computer -Force
                }
                # Reboot last so -Wipe, -Sysprep and -preprov get a chance to run first
                if ($Reboot)
                {
                    Restart-Computer -Force
                }

            }
        }
    }

    ##Restore the previous WAM setting (only if we changed it) and disconnect from Graph (only when -Online connected to it)
    if ($script:wamOverridden)
    {
        $env:MSAL_FORCE_WAM = $script:previousMsalForceWam
    }
    if ($Online)
    {

        ##Disconnect from Graph (silently error if not connected)
        try
        {
            Disconnect-MgGraph -ErrorAction SilentlyContinue
        } catch
        {
            Write-Host "Not connected to Graph"
        }
    }

}





##Script ends

# SIG # Begin signature block
# MIIgyAYJKoZIhvcNAQcCoIIguTCCILUCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCE8o9t8fC+WmQP
# 0WISCA7Jn7YCkiciOvldTadeGHZxH6CCGXgwggZkMIIETKADAgECAhAS8XA+9Ydg
# /3YhZAcZstc+MA0GCSqGSIb3DQEBCwUAMFYxCzAJBgNVBAYTAlBMMSEwHwYDVQQK
# ExhBc3NlY28gRGF0YSBTeXN0ZW1zIFMuQS4xJDAiBgNVBAMTG0NlcnR1bSBDb2Rl
# IFNpZ25pbmcgMjAyMSBDQTAeFw0yNjA3MDIxNTEwMjdaFw0yNzA3MDIxNTEwMjZa
# MIGJMQswCQYDVQQGEwJHQjEWMBQGA1UECAwNVHluZSBhbmQgV2VhcjEUMBIGA1UE
# BwwLV2hpdGxleSBCYXkxHjAcBgNVBAoMFU9wZW4gU291cmNlIERldmVsb3BlcjEs
# MCoGA1UEAwwjT3BlbiBTb3VyY2UgRGV2ZWxvcGVyIEFuZHJldyBUYXlsb3IwggGi
# MA0GCSqGSIb3DQEBAQUAA4IBjwAwggGKAoIBgQCnCgy7kRK+oRemFk4QvTO7tPjN
# TA9/UDqFIBhBgPQQpu/MjCb+st6cWBaBn/+sVLfBldlLGw6tI5XPNH/eKCRPdTjj
# XLcSp+qy8eGF2MV0Puh9MsApKnMQX2ouSbplty7+yZ/IA0JisxbhKxlOhah8B1bP
# AZMz9P+ATFwMOooiGDEiNsLnfcGwRciFAUNJjiqiYQ9TAzc1MACVjJcIzaydMPRl
# O/kKWXgkz1jrHIrKIOkCnRl++x46zsSmkgCsohM/xsTbDtpDm/eiQxl99w1fXZti
# d+UegobNMf1Xbt5S4G/by0DVxg5Yvf7sUJwhOicsAWuTACPeLPhjJugaJEyKuJcT
# wjJ7pYAYuPoU6WjR1nlbWPqM2xD7pxPkWELugomZFlatmcxFghjgezXWl8TPh2kk
# DOc2amMNaWy5w/2EfVNahyD0+sAseHQNn2vSKO0fDbIxH4BHAncyXmxRXB/1m3DB
# /16fUJl6/9m/n6eS9E/f6exlKP7PL9iMKm46J10CAwEAAaOCAXgwggF0MAwGA1Ud
# EwEB/wQCMAAwPQYDVR0fBDYwNDAyoDCgLoYsaHR0cDovL2Njc2NhMjAyMS5jcmwu
# Y2VydHVtLnBsL2Njc2NhMjAyMS5jcmwwcwYIKwYBBQUHAQEEZzBlMCwGCCsGAQUF
# BzABhiBodHRwOi8vY2NzY2EyMDIxLm9jc3AtY2VydHVtLmNvbTA1BggrBgEFBQcw
# AoYpaHR0cDovL3JlcG9zaXRvcnkuY2VydHVtLnBsL2Njc2NhMjAyMS5jZXIwHwYD
# VR0jBBgwFoAU3XRdTADbe5+gdMqxbvc8wDLAcM0wHQYDVR0OBBYEFG9R7EL/FSag
# C7ZtvLrCU/kyCr6dMEsGA1UdIAREMEIwCAYGZ4EMAQQBMDYGCyqEaAGG9ncCBQEE
# MCcwJQYIKwYBBQUHAgEWGWh0dHBzOi8vd3d3LmNlcnR1bS5wbC9DUFMwEwYDVR0l
# BAwwCgYIKwYBBQUHAwMwDgYDVR0PAQH/BAQDAgeAMA0GCSqGSIb3DQEBCwUAA4IC
# AQB5xXYlb0U8hHXmEpFcJg5ptU8YSPwNX9MV5w7RUvBihhAtqrFxeQg5LAMadlox
# RwroBMakQX73lGn3o70fkGaZDvaFOjdQL41lRdltzb76Vii0aBHcz7+MTCifhwwX
# zE/OerGhkRjfr2KqxMOtrnS7KGlJBQU//870FINT2l0RhnEX9dvG0UwZrjWifART
# VP3pk99cO3jJ4T4xmI52+RS7O6EUOKcPLYK//LDkaqpmnzD0XuEf5w/wN7217y7I
# 3PV2WlSd+/CSwlhSj93hqkwyBYlLbzTZl4WMkdrhXCDGjd8iR5t+U7IvDVERJA+1
# IuYoFiF+E19KnE0vPN7k8Vznwa+Vo96QmgmRHiDh+qEBAXCYZdZrZb6iiBclnvHy
# OuoD3BWj/mYjpVXCWd1LJ9Qq07m6dHdkj93vR4/b+WpiVHOFpu9dXVnRAKZes5cZ
# 28JZuU+RZHzRBuYVjTPJ21Jk4+qrjlTaPNxKco7QQb0Ljk2VANFAInO9aLGkw83G
# +1GK4pFCDyJ3XtbAdKtwYtDUOxAidODWbEWoKnchVHMiyCCu6/Tjb9qKE90j/zSz
# LBqgTQM/1L65n9xEbcY9WMkBO2rkVAsHP49R6yGYSfbT4D8vasreRzy9G1Sh4cMi
# NpR0JT/W9+YiLbK840tf6jDKVwizpeZ4dZ7H1JtCW4gEPDCCBckwggSxoAMCAQIC
# EBu1jyUq3yMASSjJrj1+7ScwDQYJKoZIhvcNAQEMBQAwfjELMAkGA1UEBhMCUEwx
# IjAgBgNVBAoTGVVuaXpldG8gVGVjaG5vbG9naWVzIFMuQS4xJzAlBgNVBAsTHkNl
# cnR1bSBDZXJ0aWZpY2F0aW9uIEF1dGhvcml0eTEiMCAGA1UEAxMZQ2VydHVtIFRy
# dXN0ZWQgTmV0d29yayBDQTAeFw0yMTA1MzEwNjQzMDZaFw0yOTA5MTcwNjQzMDZa
# MIGAMQswCQYDVQQGEwJQTDEiMCAGA1UEChMZVW5pemV0byBUZWNobm9sb2dpZXMg
# Uy5BLjEnMCUGA1UECxMeQ2VydHVtIENlcnRpZmljYXRpb24gQXV0aG9yaXR5MSQw
# IgYDVQQDExtDZXJ0dW0gVHJ1c3RlZCBOZXR3b3JrIENBIDIwggIiMA0GCSqGSIb3
# DQEBAQUAA4ICDwAwggIKAoICAQC9+Xj45tWADGSdhhuWZGc/IjoedQF97/tcZ4zJ
# zFxrqZHmuULlIEub2pt7uZld2ZuAS9eEQCsn0+i6MLs+CRqnSZXvK0AkwpfHp+6b
# Je+oCgCXhVqqndwpyeI1B+twTUrWwbNWuKFBOJvR+zF/j+Bf4bE/D44WSWDXBo0Y
# +aomEKsq09DRZ40bRr5HMNUuctHFY9rnY3lEfktjJImGLjQ/KUxSiyqnwOKRKIm5
# wFv5HdnnJ63/mgKXwcZQkpsCLL2puTRZCr+ESv/f/rOf69me4Jgj7KZrdxYq28yt
# Oxykh9xGc14ZYmhFV+SQgkK7QtbwYeDBoz1mo130GO6IyY0XRSmZMnUCMe4pJshr
# Aua1YkV/NxVaI2iJ1D7eTiew8EAMvE0Xy02isx7QBlrd9pPPV3WZ9fqGGmd4s7+W
# /jTcvedSVuWz5XV710GRBdxdaeOVDUO5/IOWOZV7bIBaTxNyxtd9KXpEulKkKtVB
# Rgkg/iKgtlswjbyJDNXXcPiHUv3a76xRLgezTv7QCdpw75j6VuZt27VXS9zlLCUV
# yJ4ueE742pyehizKV/Ma5ciSixqClnrDvFASadgOWkaLOusm+iPJtrCBvkIApPjW
# /jAux9JG9uWOdf3yzLnQh1vMBhBgu4M1t15n3kfsmUjxpKEV/q2MYo45VU85Frmx
# Y53/twIDAQABo4IBPjCCATowDwYDVR0TAQH/BAUwAwEB/zAdBgNVHQ4EFgQUtqFU
# OQLDoD+Oirz61PgcptE6Dv0wHwYDVR0jBBgwFoAUCHbNywf/JPbFze27kLzihDdG
# dfcwDgYDVR0PAQH/BAQDAgEGMC8GA1UdHwQoMCYwJKAioCCGHmh0dHA6Ly9jcmwu
# Y2VydHVtLnBsL2N0bmNhLmNybDBrBggrBgEFBQcBAQRfMF0wKAYIKwYBBQUHMAGG
# HGh0dHA6Ly9zdWJjYS5vY3NwLWNlcnR1bS5jb20wMQYIKwYBBQUHMAKGJWh0dHA6
# Ly9yZXBvc2l0b3J5LmNlcnR1bS5wbC9jdG5jYS5jZXIwOQYDVR0gBDIwMDAuBgRV
# HSAAMCYwJAYIKwYBBQUHAgEWGGh0dHA6Ly93d3cuY2VydHVtLnBsL0NQUzANBgkq
# hkiG9w0BAQwFAAOCAQEAUcKhWBYiEIv8hjHUwjLTXPhLoi9qPk34qwge7dXo+ucI
# Dey3xh4OsnUFerEL+td0agAGH6TOqvJrfdgRwBEI1A5NYcU6qPqx4eOY6uJj/UH1
# k30NvF2SO5GaZbrQX0y+TI1oAxAW1fHQBIqFM/k351suJmlCPLrNvNR66U2d2udD
# +2NSgIUExCWVVfB+p58BxVso+ODOhnCmJzs5+zgumFNlInUt1/bdIiKRluvdaO0/
# oxmX0zsliOw2Ej2pfs4CjQWakqcnbkWynGKGNw2kM47XqE7QShdDTMXxp2zSHlhs
# FFF+ilSh9u+feXpdgZoWkA/hu/FKAPn53b7tquzOCjCCBrkwggShoAMCAQICEQDn
# /2nHOzXOS5Em2HR8aKWHMA0GCSqGSIb3DQEBDAUAMIGAMQswCQYDVQQGEwJQTDEi
# MCAGA1UEChMZVW5pemV0byBUZWNobm9sb2dpZXMgUy5BLjEnMCUGA1UECxMeQ2Vy
# dHVtIENlcnRpZmljYXRpb24gQXV0aG9yaXR5MSQwIgYDVQQDExtDZXJ0dW0gVHJ1
# c3RlZCBOZXR3b3JrIENBIDIwHhcNMjEwNTE5MDUzMjA3WhcNMzYwNTE4MDUzMjA3
# WjBWMQswCQYDVQQGEwJQTDEhMB8GA1UEChMYQXNzZWNvIERhdGEgU3lzdGVtcyBT
# LkEuMSQwIgYDVQQDExtDZXJ0dW0gVGltZXN0YW1waW5nIDIwMjEgQ0EwggIiMA0G
# CSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQDpEh8ENe25XXrFppVBvoplf0530W0l
# ddNmjtv4YSh/f7eDQKFaIqc7tHj7ox+u8vIsJZlroakUeMS3i3T8aJRC+eQs4FF0
# GqvkM6+WZO8kmzZfxmZaBYmMLs8FktgFYCzywmXeQ1fEExflee2OpbHVk665eXRH
# jH7MYZIzNnjl2m8Hy8ulB9mR8wL/W0v0pjKNT6G0sfrx1kk+3OGosFUb7yWNnVkW
# KU4qSxLv16kJ6oVJ4BSbZ4xMak6JLeB8szrK9vwGDpvGDnKCUMYL3NuviwH1x4gZ
# G0JAXU3x2pOAz91JWKJSAmRy/l0s0l5bEYKolg+DMqVhlOANd8Yh5mkQWaMEvBRE
# /kAGzIqgWhwzN2OsKIVtO8mf5sPWSrvyplSABAYa13rMYnzwfg08nljZHghquCJY
# Ca/xHK9acev9UD7Y+usr15d7mrszzxhF1JOr1Mpup2chNSBlyOObhlSO16rwrffV
# rg/SzaKfSndS5swRhr8bnDqNJY9TNyEYvBYpgF95K7p0g4LguR4A++Z1nFIHWVY5
# v0fNVZmgzxD9uVo/gta3onGOQj3JCxgYx0KrCXu4yc9QiVwTFLWbNdHFSjBCt5/8
# Q9pLuRhVocdCunhcHudMS1CGQ/Rn0+7P+fzMgWdRKfEOh/hjLrnQ8BdJiYrZNxvI
# OhM2aa3zEDHNwwIDAQABo4IBVTCCAVEwDwYDVR0TAQH/BAUwAwEB/zAdBgNVHQ4E
# FgQUvlQCL79AbHNDzqwJJU6eQ0Qa7uAwHwYDVR0jBBgwFoAUtqFUOQLDoD+Oirz6
# 1PgcptE6Dv0wDgYDVR0PAQH/BAQDAgEGMBMGA1UdJQQMMAoGCCsGAQUFBwMIMDAG
# A1UdHwQpMCcwJaAjoCGGH2h0dHA6Ly9jcmwuY2VydHVtLnBsL2N0bmNhMi5jcmww
# bAYIKwYBBQUHAQEEYDBeMCgGCCsGAQUFBzABhhxodHRwOi8vc3ViY2Eub2NzcC1j
# ZXJ0dW0uY29tMDIGCCsGAQUFBzAChiZodHRwOi8vcmVwb3NpdG9yeS5jZXJ0dW0u
# cGwvY3RuY2EyLmNlcjA5BgNVHSAEMjAwMC4GBFUdIAAwJjAkBggrBgEFBQcCARYY
# aHR0cDovL3d3dy5jZXJ0dW0ucGwvQ1BTMA0GCSqGSIb3DQEBDAUAA4ICAQC4k1l3
# yUwV/ZQHCKCneqAs8EGTnwEUJLdDpokN/dMhKjK0rR5qX8nIIHzxpQR3TAw2IRw1
# Uxsr2PliG3bCFqSdQTUbfaTq6V3vBzEebDru9QFjqlKnxCF2h1jhLNFFplbPJiW+
# JSnJTh1fKEqEdKdxgl9rVTvlxfEJ7exOn25MGbd/wGPwuSmMxRJVO0wnqgS7kmoJ
# jNF9zqeehFSDDP8ZVkWg4EZ2tIS0M3uZmByRr+1Lkwjjt8AtW83mVnZTyTsOb+FN
# fwJY7DS4FmWhkRbgcHRetreoTirPOr/ozyDKhT8MTSTf6Lttg6s6T/u08mDWw6HK
# 04ZRDfQ9sb77QV8mKgO44WGP31vXnVKoWVJpFBjPvjL8/Zck/5wXX2iqjOaLStFO
# R/IQki+Ehn4zlcgVm22ZVCBPF+l8nAwUUShCtKuSU7GmZLKCmmxQMkSiWILTm8Et
# VD6AxnJhoq8EnhjEEyUoflkeRF2WhFiVQOmWTwZRr44IxWGkNJC6tTorW5rl2Zl+
# 2e9JLPYf3pStAPMDoPKIjVXd6NW2+fZrNUBeDo2eOa5Fn7Brs/HLQff5Xgris5Me
# UbdVgDrF8uxO6cLPvZPo63j62SsNg55pTWk9fUIF9iPoRbb4QurjoY/woI1RAOKt
# YtTic6aAJq3u83RIPpGXBSJKwx4KJAOZnCDCtTCCBoIwggRqoAMCAQICECjwd8Ec
# Nr3+X3QyR3AnLgMwDQYJKoZIhvcNAQEMBQAwVjELMAkGA1UEBhMCUEwxITAfBgNV
# BAoTGEFzc2VjbyBEYXRhIFN5c3RlbXMgUy5BLjEkMCIGA1UEAxMbQ2VydHVtIFRp
# bWVzdGFtcGluZyAyMDIxIENBMB4XDTI2MDMxMTA3MzQ1NFoXDTM2MDIyNzA3MzQ1
# NFowUDELMAkGA1UEBhMCUEwxITAfBgNVBAoMGEFzc2VjbyBEYXRhIFN5c3RlbXMg
# Uy5BLjEeMBwGA1UEAwwVQ2VydHVtIFRpbWVzdGFtcCAyMDI2MIICIjANBgkqhkiG
# 9w0BAQEFAAOCAg8AMIICCgKCAgEAuL3N8HD7EjXaGLYX241AE05JORMiLXd+6HcO
# JbJsjnf3ZsF8nDq07vMOztSo/+t6NV/jEVNTdc04+y44WQ/lI8WydbCfdUkv42E2
# Gy66O9ixC1pCe82jXCTjqt5ODCzUvw4UR0prGDKpPjM5DHzWYvA1lKpc1T1Gtv2g
# AlYkXgzJ3P4LV5u7QPT6+Aze2oBDxNTbTd+qAoI+oh0eWhoWof17JH7y2embLaGe
# c3n1k62ay4d5HB/mJM6GWF/R3+qqq4s5IgY+AZUvUePlcFSjHY4Tu1BGv6X/HE1s
# vo67AE7gBrYRu7FiDftyle/mLb+VMvg0BIH925/1bh+MDdGj4Y/5sLnifY5iIzcK
# rzP3Z6PHwXkdY7Z7j/vl4L3kH20zD96rvXT0YPJbb7a63kGfSjwxclMRGTLKy1Zu
# pydSSiYD3up+IMLC+la44x19M6Sxd71L7EPE4loJuLJOK+A+6XFxP619BNFcGvlT
# C0+9z4g2dp84SKXNUcDXW2/6kdzKWvLEFzTxxSKF/+22qRlLRubHdXFBrLy6iFpO
# nT/8QID29gZbnVIp0kwmFe8rIh0EvLxZg1yFO3zJEhO/0B3GD0moa6OH5Oc/Vtbd
# pCMW2USXtLOA14jw5UD8IkBZZS5FPcC71Og6kfL9+WuuSeE3iF4TDv/ogsy/gdKy
# PRhnii0CAwEAAaOCAVAwggFMMHUGCCsGAQUFBwEBBGkwZzA7BggrBgEFBQcwAoYv
# aHR0cDovL3N1YmNhLnJlcG9zaXRvcnkuY2VydHVtLnBsL2N0c2NhMjAyMS5jZXIw
# KAYIKwYBBQUHMAGGHGh0dHA6Ly9zdWJjYS5vY3NwLWNlcnR1bS5jb20wHwYDVR0j
# BBgwFoAUvlQCL79AbHNDzqwJJU6eQ0Qa7uAwDAYDVR0TAQH/BAIwADA5BgNVHR8E
# MjAwMC6gLKAqhihodHRwOi8vc3ViY2EuY3JsLmNlcnR1bS5wbC9jdHNjYTIwMjEu
# Y3JsMBYGA1UdJQEB/wQMMAoGCCsGAQUFBwMIMA4GA1UdDwEB/wQEAwIHgDAiBgNV
# HSAEGzAZMAgGBmeBDAEEAjANBgsqhGgBhvZ3AgUBCzAdBgNVHQ4EFgQUIzlqKKua
# Eqekp/If+UWav43+ggMwDQYJKoZIhvcNAQEMBQADggIBAGb+k5usC95OpgU8JK2H
# E1XAEdNbhN+4FBjYoYJ0yUfoAuNU9h/ZcBE0YxNdJxHQlDb9zYvEumgceFHDEV/d
# 33fcOEVLXrmtiPqI9JAqbjWtz0AylMKMx2ZqLVor2jzvSk7NPMtGFYVUjGb7lB/6
# 3hXnPXi0+hSwBZ19EoPVnO/N97kAeUT2vE5lwZE6JQvGzcR1/tknxFkjSPMP2O6P
# agRfZdLsFUq40IrVbSHWaNqm/TbzKqjxS1mHn/UhvjxjKnzwENhKGHk9IZRS5Lm1
# hdV9x24g8F7c901NhFh1PlU3GTAuCMzMhyv/pIfZ96MUkOOcLGO9cu5qsSsmD8h0
# j6Fd0YgENU4a/XOuQXiS2hC8VkinkMgBiHQbDJSFzzuqqflRphOPb6LKIENI2Hto
# YKuS4CeqDtCHt+uFf5CEwZ4n1Kkumcbvqo3zmEvKO9hHqBFiItOPwbh/GOpXjTT9
# u4/DSsGj3IlnKr/xwZ0I4s85h/2ql59Nytkp472mD5QkfHxQAFtpOqLNHGbyxRIT
# JxxwIIWEiK3cAj/fAa5I4AN6IDrvo1xDv52w/Thi/O903ulNk3KDrvZakEMl2DR4
# i0eXjKia814g5aHWqzhCo5bpMjw5yyLi5INMuivEtQOcFPApDPOnF3VhRy0SBGHf
# ZHQn0WQWR4Su4lT3hGWMWvW4MYIGpjCCBqICAQEwajBWMQswCQYDVQQGEwJQTDEh
# MB8GA1UEChMYQXNzZWNvIERhdGEgU3lzdGVtcyBTLkEuMSQwIgYDVQQDExtDZXJ0
# dW0gQ29kZSBTaWduaW5nIDIwMjEgQ0ECEBLxcD71h2D/diFkBxmy1z4wDQYJYIZI
# AWUDBAIBBQCggYgwGQYJKoZIhvcNAQkDMQwGCisGAQQBgjcCAQQwHAYJKoZIhvcN
# AQkFMQ8XDTI2MTIwMTE2Mzg0MlowHAYKKwYBBAGCNwIBCzEOMAwGCisGAQQBgjcC
# ARUwLwYJKoZIhvcNAQkEMSIEIOz6OYYuHipF6HFubZ4iLzFqYCjz3ZWiuVCPxkln
# UEqjMA0GCSqGSIb3DQEBAQUABIIBgBxGlbcxOkqWGyiZUWOUH2wEiqYxpqyoQXaS
# bt5GTZ1bk2hRbwRf6PS3x4jkonNzv5mwe0sdqVJvExt82bxQwq49HEa5N1PHa68e
# 7+ZAAh/5gl28GD67z+iD90xlALQYlDaQ9k0iYQnbVRBzqP0aGHKzWBnIRcWo8MLj
# m4ETZsEv/2HIghFdk1xEf+rLEfket5CdabFU7o21XpzUgtcGvetQhhCplBmD4Dft
# clH4G8I5eqUb61LH5jnoMbvxrYI+xcBunjegsWbkknoQck9pJ1h57+OO70MMnR+R
# tUiJax2mdLMKMnacKq+61OMqyzWQZzf1X8tbmweyZb540RiKMK5ydzLZLhv6nNK2
# YbFb7AP2LbMIlr9PTKvwmEat4xPElIZBKXU1xXtASV5oyBhe8HaheUqo3BWfypWZ
# HSns8jyWAY6X9Ufo2cAhOaiQKj+OT59hzhV0AIEoAdQPSlxy/97JyvATiBrpb1r5
# ZhyJ/1jvivT8Gibt//n7PkLiNshZL6GCBAIwggP+BgkqhkiG9w0BCQYxggPvMIID
# 6wIBATBqMFYxCzAJBgNVBAYTAlBMMSEwHwYDVQQKExhBc3NlY28gRGF0YSBTeXN0
# ZW1zIFMuQS4xJDAiBgNVBAMTG0NlcnR1bSBUaW1lc3RhbXBpbmcgMjAyMSBDQQIQ
# KPB3wRw2vf5fdDJHcCcuAzANBglghkgBZQMEAgIFAKCCAVYwGgYJKoZIhvcNAQkD
# MQ0GCyqGSIb3DQEJEAEEMBwGCSqGSIb3DQEJBTEPFw0yNjEyMDExNjM4NDJaMDcG
# CyqGSIb3DQEJEAIvMSgwJjAkMCIEIIW+kOEK0kONfMkotq9IsJqyCBd87PiwEmxY
# 05EFJcQ8MD8GCSqGSIb3DQEJBDEyBDD7ht7OF6UMoH1cbn5kyy5vtA9PXzfkTZhe
# r3ABpYq/aZMXyhVgxHBlGrsslXFT4y0wgZ8GCyqGSIb3DQEJEAIMMYGPMIGMMIGJ
# MIGGBBRXFGhBDKha80JO+RZKUTYQ9NONmDBuMFqkWDBWMQswCQYDVQQGEwJQTDEh
# MB8GA1UEChMYQXNzZWNvIERhdGEgU3lzdGVtcyBTLkEuMSQwIgYDVQQDExtDZXJ0
# dW0gVGltZXN0YW1waW5nIDIwMjEgQ0ECECjwd8EcNr3+X3QyR3AnLgMwDQYJKoZI
# hvcNAQEBBQAEggIAp04opXbIzCKs+riVe6eJZeeqGq+2VEzAt1h4EF4qpiOynoOb
# pZ53cllQT43gYWhovlcGOPvevXJ5tUeiI0WeuJz58+sfONrItX9gUAMheETK8P0Z
# Q0bkvNNYLC+ZtMtXFo4HK7odEXo/eSwFc2Pm2VbBWO03DNqNQ3XTp4dm1Lz3pV1F
# /vCA/TWxZngc11uoYgw5ZyQpIXGX/sy/HftQ9pAiVkuXGJl4+ESdtAJOutbl8aUC
# XLOZRbN2dfN/aqmmqMDMpWmRMdtPR2vtTGNl7Z0YoGJiSLf6NVYac3/P/kHeEYWH
# pjRSL6RLneiFrqGtrBTurJBhPNbUComlbZx9v2pAwW7NsYr4SOCr6U4wt8MplkWy
# wo+GgstnCd9TKFr7qdOAOIzhsD97osmHii5aUKxSkm7d8ARkEI/jgt0Lsm+uB92i
# ySYT3V7knmhgG/oyA9gTq6EIC02ATq4J3dJbLcOWF9sxOb27ntO7sBG3cVrDKsu6
# 4GxEGdpOaq93XayqdiUVRbeVUUgUhLKLIJtJMjhND4A26EipdcAXyF3TcPivK5R/
# 4KIghREUXy+DRpw8KE0Gjsftj8BaRTOnIqR5fkztvtGq9P99JamAKewV5VwXxNR2
# jjopsT+ZgQoUZwK5Ft7TXOnHePQb1sfq1dMAf/JygMLD0ZUiofGWf7a+kbM=
# SIG # End signature block
