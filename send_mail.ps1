<#
.SYNOPSIS
Create Outlook Mail Test Configuration with PowerShell

.DESCRIPTION
Create a mail test configuration from the running Outlook user information.
Outlook must be running for this to work.

.VERSION
1.0

.CREATED
2026-03-15
#>

Add-Type -AssemblyName System.Windows.Forms

function Add-XmlElement {
    param (
        [System.Xml.XmlDocument]$Document,
        [System.Xml.XmlElement]$Parent,
        [string]$Name,
        [string]$Value
    )

    $element = $Document.CreateElement($Name)
    $element.InnerText = $Value
    [void]$Parent.AppendChild($element)
}

function Save-MailConfig {
    param (
        [string]$Path,
        [string]$From,
        [string]$To,
        [string]$Subject,
        [string]$Body
    )

    $config_xml = New-Object System.Xml.XmlDocument
    $declaration = $config_xml.CreateXmlDeclaration("1.0", "utf-8", $null)
    [void]$config_xml.AppendChild($declaration)

    $root = $config_xml.CreateElement("MailSendConfig")
    [void]$config_xml.AppendChild($root)

    Add-XmlElement $config_xml $root "From" $From
    Add-XmlElement $config_xml $root "To" $To
    Add-XmlElement $config_xml $root "Subject" $Subject
    Add-XmlElement $config_xml $root "Body" $Body

    $config_xml.Save($Path)
}

function Format-MailConfig {
    param (
        [string]$From,
        [string]$To,
        [string]$Subject,
        [string]$Body
    )

    return @"
From: $From
To: $To
Subject: $Subject
Body: $Body
"@
}

function Get-MailConfigValue {
    param (
        [xml]$Config,
        [string]$Name
    )

    $value = [string]$Config.MailSendConfig.$Name

    if ([string]::IsNullOrWhiteSpace($value) -and $Config.MailSendConfig.MailSettings -ne $null) {
        $value = [string]$Config.MailSendConfig.MailSettings.$Name
    }

    if ([string]::IsNullOrWhiteSpace($value) -and
        $Name -eq "Subject" -and
        $Config.MailSendConfig.MailSettings -ne $null) {
        $value = [string]$Config.MailSendConfig.MailSettings.SubjectTemplate
    }

    return $value
}

function ConvertTo-CsvField {
    param (
        [string]$Value
    )

    if ($null -eq $Value) {
        return '""'
    }

    return '"' + $Value.Replace('"', '""') + '"'
}

function Add-SendLog {
    param (
        [string]$ScriptDirectory,
        [string]$Time,
        [string]$From,
        [string]$To,
        [string]$Subject
    )

    $log_dir = Join-Path $ScriptDirectory "log"

    if (-not (Test-Path -LiteralPath $log_dir)) {
        New-Item -ItemType Directory -Path $log_dir | Out-Null
    }

    $log_file_name = "send_mail_{0}.log" -f (Get-Date -Format "yyyyMMdd")
    $log_path = Join-Path $log_dir $log_file_name

    if (-not (Test-Path -LiteralPath $log_path)) {
        "Time,From,To,Subject" | Out-File -FilePath $log_path -Encoding utf8
    }

    $log_line = @(
        ConvertTo-CsvField $Time
        ConvertTo-CsvField $From
        ConvertTo-CsvField $To
        ConvertTo-CsvField $Subject
    ) -join ","

    Add-Content -LiteralPath $log_path -Value $log_line -Encoding utf8
}

try {
    $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
}
catch {
    [System.Windows.Forms.MessageBox]::Show(
        "Outlook is not running. Please launch Outlook and try again.",
        "Outlook has not started",
        "OK",
        "Warning"
    )
    exit
}

# Get Outlook User Information
$namespace = $outlook.Session
$current_user = $namespace.CurrentUser

$user_name = $current_user.Name
$user_address = $current_user.Address
$user_address_entry_type = $current_user.AddressEntry.Type
$primary_smtp_address = ""
$exchange_user = $null

try {
    if ($current_user.AddressEntry.Type -eq "EX") {
        $exchange_user = $current_user.AddressEntry.GetExchangeUser()

        if ($exchange_user -ne $null) {
            $primary_smtp_address = $exchange_user.PrimarySmtpAddress
        }
    }
}
catch {
    $primary_smtp_address = "Unable to retrieve from Exchange user."
}

$selected_account_smtp_address = ""

foreach ($account in $namespace.Accounts) {
    if ([string]::IsNullOrWhiteSpace($selected_account_smtp_address) -and
        -not [string]::IsNullOrWhiteSpace($account.SmtpAddress)) {
        $selected_account_smtp_address = $account.SmtpAddress
    }
}

$mail_address = $primary_smtp_address

if ([string]::IsNullOrWhiteSpace($mail_address) -or $mail_address -notmatch "@") {
    $mail_address = $selected_account_smtp_address
}

if ([string]::IsNullOrWhiteSpace($mail_address) -or $mail_address -notmatch "@") {
    [System.Windows.Forms.MessageBox]::Show(
        "Could not retrieve an SMTP mail address from Outlook.",
        "Mail Address Not Found",
        "OK",
        "Warning"
    )
    exit
}

$script_dir = $PSScriptRoot

if ([string]::IsNullOrWhiteSpace($script_dir)) {
    $script_dir = Split-Path -Parent $MyInvocation.MyCommand.Path
}

$config_dir = Join-Path $script_dir "config"
$config_path = Join-Path $config_dir "config.xml"

$from = $mail_address
$to = $mail_address
$subject = "Testing Email Sending with PowerShell"
$body = "テストメール"
$proposed_config_text = Format-MailConfig $from $to $subject $body

if (-not (Test-Path -LiteralPath $config_path)) {
    $create_result = [System.Windows.Forms.MessageBox]::Show(
        "Config file does not exist. Create config.xml with the following content?`r`n`r`n$proposed_config_text",
        "Create Config",
        "YesNo",
        "Question"
    )

    if ($create_result -ne "Yes") {
        exit
    }

    if (-not (Test-Path -LiteralPath $config_dir)) {
        New-Item -ItemType Directory -Path $config_dir | Out-Null
    }

    Save-MailConfig $config_path $from $to $subject $body

    [System.Windows.Forms.MessageBox]::Show(
        "Config file was created.`r`n`r`n$proposed_config_text`r`n$config_path",
        "Config Created",
        "OK",
        "Information"
    )
}
else {
    try {
        [xml]$config = Get-Content -Raw -LiteralPath $config_path
    }
    catch {
        $overwrite_invalid_result = [System.Windows.Forms.MessageBox]::Show(
            "Could not read config.xml. Overwrite it with the following content?`r`n`r`n$proposed_config_text",
            "Config Read Error",
            "YesNo",
            "Warning"
        )

        if ($overwrite_invalid_result -ne "Yes") {
            exit
        }

        Save-MailConfig $config_path $from $to $subject $body
        [xml]$config = Get-Content -Raw -LiteralPath $config_path
    }

    $config_from = Get-MailConfigValue $config "From"
    $config_to = Get-MailConfigValue $config "To"
    $config_subject = Get-MailConfigValue $config "Subject"
    $config_body = Get-MailConfigValue $config "Body"
    $config_text = Format-MailConfig $config_from $config_to $config_subject $config_body
    $needs_migration = (
        $config.MailSendConfig.MailSettings -ne $null -or
        $config.MailSendConfig.Subject -eq $null
    )

    $is_different = (
        $config_from -ne $from -or
        $config_to -ne $to -or
        $needs_migration
    )

    if ($is_different) {
        $overwrite_result = [System.Windows.Forms.MessageBox]::Show(
            "Existing config.xml content:`r`n`r`n$config_text`r`n`r`nCurrent Outlook-based content:`r`n`r`n$proposed_config_text`r`n`r`nOverwrite config.xml?",
            "Overwrite Config",
            "YesNo",
            "Question"
        )

        if ($overwrite_result -ne "Yes") {
            exit
        }

        Save-MailConfig $config_path $from $to $subject $body

        [System.Windows.Forms.MessageBox]::Show(
            "Config file was overwritten.`r`n`r`n$proposed_config_text`r`n$config_path",
            "Config Updated",
            "OK",
            "Information"
        )
    }
    else {
        [System.Windows.Forms.MessageBox]::Show(
            "Existing config.xml content:`r`n`r`n$config_text`r`n$config_path",
            "Config",
            "OK",
            "Information"
        )
    }
}

# Load Config
[xml]$send_config = Get-Content -Raw -LiteralPath $config_path

$send_from = Get-MailConfigValue $send_config "From"
$send_to = Get-MailConfigValue $send_config "To"
$send_subject = Get-MailConfigValue $send_config "Subject"
$send_body = Get-MailConfigValue $send_config "Body"

if ([string]::IsNullOrWhiteSpace($send_from) -or
    [string]::IsNullOrWhiteSpace($send_to) -or
    [string]::IsNullOrWhiteSpace($send_subject) -or
    [string]::IsNullOrWhiteSpace($send_body)) {
    [System.Windows.Forms.MessageBox]::Show(
        "Config file is missing required values. Required: From, To, Subject, Body.",
        "Config Error",
        "OK",
        "Warning"
    )
    exit
}

# Get Execution Date and Time
$exec_time = Get-Date -Format "yyyy/MM/dd HH:mm:ss"
$send_subject_with_time = $send_subject + " " + $exec_time
$send_config_text = Format-MailConfig $send_from $send_to $send_subject_with_time $send_body

$send_result = [System.Windows.Forms.MessageBox]::Show(
    "Send the test mail with the following content?`r`n`r`n$send_config_text",
    "Confirm Send",
    "OKCancel",
    "Question"
)

if ($send_result -ne "OK") {
    exit
}

# Compose Email
$mail_item = $outlook.CreateItem(0)

# Email Settings
$mail_item.To = $send_to
$mail_item.Subject = $send_subject_with_time
$mail_item.Body = $send_body

# Select Sending Account
$send_account = $null

foreach ($account in $namespace.Accounts) {
    if ($account.SmtpAddress -eq $send_from) {
        $send_account = $account
        break
    }
}

if ($send_account -eq $null) {
    [System.Windows.Forms.MessageBox]::Show(
        "Could not find the sending account in Outlook.`r`n`r`nFrom: $send_from",
        "Sending Account Not Found",
        "OK",
        "Warning"
    )
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail_item)
    exit
}

$mail_item.SendUsingAccount = $send_account

try {
    $mail_item.Send()
}
catch {
    [System.Windows.Forms.MessageBox]::Show(
        "Failed to send the test mail.`r`n`r`n$($_.Exception.Message)",
        "Send Error",
        "OK",
        "Error"
    )
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail_item)
    exit
}

try {
    Add-SendLog $script_dir $exec_time $send_from $send_to $send_subject_with_time
    $send_message = "Test mail was sent. Please check your mailer."
}
catch {
    $send_message = "Test mail was sent, but the send log could not be saved.`r`n`r`n$($_.Exception.Message)`r`n`r`nPlease check your mailer."
}

[System.Windows.Forms.MessageBox]::Show(
    $send_message,
    "Mail Sent",
    "OK",
    "Information"
)

# COM Release
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail_item)
if ($exchange_user -ne $null) {
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($exchange_user)
}
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($current_user)
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace)
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook)
