# Knowledge Base installer and updater. Started by "2 - INSTALL OR UPDATE (double-click me).cmd". Safe to run again.
# It doesn't need the Support Hub, but connects to it if it's there. The updater passes the tenant it signed in to as -SharePoint.
param([string] $SharePoint, [switch] $KeepSignIn)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')
$portalPart = 'c7d52e90-1f3b-4a68-b0e4-9a2c61f7d385'
$footerPart = '3f8a06d4-6c92-4e17-a5b8-d07e419c2b63'
$approverRole = 'Knowledge Base Approver'

$startingTopics = @{
  'Everyone' = [ordered]@{
    'Accounts and passwords' = 'Sign in, reset, two-step'; 'Email and calendar' = 'Outlook, shared mailboxes'; 'Wi-Fi and internet' = 'Connecting, blocked websites'
    'Printing and scanning' = 'Add a printer, clear a jam'; 'Classroom equipment' = 'Projectors, screens, sound'; 'Phones and tablets' = 'Set up, lost or stolen'
  }
  'Internal' = [ordered]@{
    'Servers and network' = 'How things are set up'; 'Accounts and access' = 'New starters, leavers, permissions'
    'Known faults' = 'Fixes that need an administrator'; 'Suppliers and contracts' = 'Who to call'
  }
}
$ask = '<p>Say who this is for, and when to use it. One or two sentences.</p>'
$templates = [ordered]@{
  'How to' = "$ask<h2>Before you start</h2><p>What people need first, such as a password or a cable. Delete this part if there is nothing.</p><h2>What to do</h2><ol><li>Start each step with what to do, such as <strong>Select Settings</strong>.</li><li>One thing in each step.</li><li>Add a picture where it helps.</li></ol><h2>If it doesn&#8217;t work</h2><p>The most likely thing to check.</p>"
  'Fix a problem' = "$ask<h2>What you&#8217;ll see</h2><p>The message or what happens, in the words people would use.</p><h2>Try this first</h2><ol><li>The quickest fix that usually works.</li></ol><h2>If that didn&#8217;t fix it</h2><ol><li>The next thing to try.</li></ol><h2>When to contact us</h2><p>What to tell us, such as the room and the message on the screen.</p>"
  'Quick answer' = '<p>Answer the question in the first sentence.</p><p>Add anything else people need to know.</p>'
}

# Characters that SharePoint doesn't allow in the name of a group are left out.
function Get-AreaName([string] $Name) { return ($Name -replace '[^\p{L}\p{N} _.-]', '' -replace '\s+', ' ').Trim() }
function Test-Public([string] $Audience) { return "$Audience".Trim() -eq 'Everyone' }

# A newly uploaded app can take a few minutes to be available on a site.
function Get-Part([string] $Page, [string] $PartId) {
  for ($try = 1; $try -le 15; $try++) {
    $part = Get-PnPPageComponent -Page $Page -ListAvailable | Where-Object { "$($_.Id)".Trim('{}') -eq $PartId } | Select-Object -First 1
    if ($part) { return $part }
    if ($try -eq 1) { Write-Host '  Waiting for SharePoint to make the new app available here. This can take a few minutes...' }
    Start-Sleep -Seconds 20
  }
  throw 'SharePoint has not made the new app available yet. Wait 15 minutes, then run this again. It carries on from here.'
}

function Test-Page([string] $Name) {
  try { return [bool] (Get-PnPPage -Identity $Name) } catch { return $false }
}

# Makes the site if it isn't there, and connects to it.
function Open-Site([string] $Title, [string] $Url) {
  Connect-Site $adminUrl
  if (-not (Find-Site $Url)) {
    Write-Host "  Creating the $Title site. This can take a few minutes..."
    New-Site $Title $Url
  }
  Connect-Site $Url
}

# The columns that every article has.
function Add-ArticleColumns([string] $PagesId, [string] $TopicsId) {
  $columns = @(Get-PnPField -List $PagesId | ForEach-Object InternalName)
  $xml = [ordered]@{
    KbTopic = "<Field Type=""Lookup"" Name=""KbTopic"" StaticName=""KbTopic"" DisplayName=""Topic"" List=""{$TopicsId}"" ShowField=""Title"" />"
    KbKeywords = '<Field Type="Text" Name="KbKeywords" StaticName="KbKeywords" DisplayName="Search words" Description="Other words people might search for" MaxLength="255" />'
    KbFeatured = '<Field Type="Boolean" Name="KbFeatured" StaticName="KbFeatured" DisplayName="Show in Popular"><Default>0</Default></Field>'
  }
  foreach ($name in $xml.Keys) {
    if ($columns -notcontains $name) { Add-PnPFieldFromXml -List $PagesId -FieldXml $xml[$name] | Out-Null }
  }
}

# A list that readers can't open. Search leaves it out.
function Set-StaffOnly([string] $ListId, [string] $Name, [string] $Role) {
  Set-PnPListPermission -Identity $ListId -Group (Get-PnPGroup -AssociatedOwnerGroup).Id -AddRole 'Full Control'
  foreach ($group in "$Name Writers", "$Name Approvers") { Set-PnPListPermission -Identity $ListId -Group $group -AddRole $Role }
}

function Add-Templates {
  foreach ($title in $templates.Keys) {
    $name = $title -replace ' ', '-'
    if (Test-Page "Templates/$name") { continue }
    Add-PnPPage -Name $name -Title $title -LayoutType Article -HeaderLayoutType NoImage -PromoteAs Template | Out-Null
    try {
      Add-PnPPageTextPart -Page "Templates/$name" -Text $templates[$title] | Out-Null
      Add-PnPPageWebPart -Page "Templates/$name" -Component (Get-Part "Templates/$name" $footerPart) | Out-Null
      Set-PnPPage -Identity "Templates/$name" -Publish | Out-Null
    }
    catch {
      # Don't leave half a template behind, so that running this again starts cleanly.
      $reason = $_
      Remove-PnPPage -Identity "Templates/$name" -Force
      throw $reason
    }
    Write-Host "  Created template: $title"
  }
}

# Makes one area's site ready, or brings it up to date. $IsNew is for things that owners can change afterwards.
function Set-Area([string] $Name, [string] $Url, [string] $Audience, [bool] $IsNew, [string[]] $Writers, [string] $Approvers) {
  $public = Test-Public $Audience
  Write-Host "`n  $Name ($(if ($public) { 'everyone can read it' } else { 'only the people you choose can read it' }))" -ForegroundColor Cyan
  Open-Site $Name $Url

  Add-PnPRoleDefinition -RoleName $approverRole -Clone 'Contribute' -Include ApproveItems -Description 'Can write and approve Knowledge Base articles' -WarningAction SilentlyContinue | Out-Null
  foreach ($role in 'Readers', 'Writers', 'Approvers') {
    $group = "$Name $role"
    if (-not (Test-Group $group)) { New-PnPGroup -Title $group | Out-Null }
    # So that the portal can find out who to email.
    Set-PnPGroup -Identity $group -OnlyAllowMembersViewMembership $false | Out-Null
    Set-PnPWebPermission -Group $group -AddRole $(@{ Readers = 'Read'; Writers = 'Contribute'; Approvers = $approverRole }[$role])
  }
  $everyone = Get-Everyone
  $hasEveryone = [bool] (Get-PnPGroupMember -Group "$Name Readers" | Where-Object { "$($_.LoginName)" -eq $everyone })
  if ($public -and -not $hasEveryone) { Add-PnPGroupMember -LoginName $everyone -Group "$Name Readers" }
  if (-not $public -and $hasEveryone) { Remove-PnPGroupMember -LoginName $everyone -Group "$Name Readers" }

  $topicsId = Get-OrAddList 'Topics' 'Lists/KnowledgeTopics'
  Add-Columns $topicsId ([ordered]@{ About = 'Text', 'Description', ''; SortOrder = 'Number', 'Order', '' })
  if ($IsNew -and -not (Get-PnPListItem -List $topicsId)) {
    $order = 0
    $topics = $startingTopics[$(if ($public) { 'Everyone' } else { 'Internal' })]
    foreach ($topic in $topics.Keys) {
      $order += 10
      Add-PnPListItem -List $topicsId -Values @{ Title = $topic; About = $topics[$topic]; SortOrder = $order } | Out-Null
    }
  }
  $pagesId = "$((Find-List 'SitePages').Id)"
  Add-ArticleColumns $pagesId $topicsId

  # Both lose the site's permissions before anything can be written in them.
  $logId = Get-OrAddList 'Article log' 'Lists/ArticleLog'
  Set-PnPList -Identity $logId -BreakRoleInheritance -NoCrawl | Out-Null
  Add-Columns $logId ([ordered]@{ PageId = 'Number', 'Page number', ''; PageVersion = 'Text', 'Version', ''; Decision = 'Text', 'What happened', ''; Remark = 'Note', 'Comment', '' })
  Set-StaffOnly $logId $Name 'Contribute'
  $feedbackId = Get-OrAddList 'Article feedback' 'Lists/ArticleFeedback'
  # Readers can add an answer, but can't see anybody else's.
  Set-PnPList -Identity $feedbackId -BreakRoleInheritance -ReadSecurity 2 -WriteSecurity 2 -NoCrawl | Out-Null
  Add-Columns $feedbackId ([ordered]@{ PageId = 'Number', 'Page number', ''; Helped = 'Text', 'Did it help?', '' })
  Set-StaffOnly $feedbackId $Name 'Full Control'
  Set-PnPListPermission -Identity $feedbackId -Group "$Name Readers" -AddRole 'Contribute'

  # How many people each article helped, for the intranet cards. Readers can see the totals, but not the answers.
  $figuresId = Get-OrAddList 'Article figures' 'Lists/ArticleFigures'
  Set-PnPList -Identity $figuresId -BreakRoleInheritance -NoCrawl | Out-Null
  Add-Columns $figuresId ([ordered]@{ Figures = 'Note', 'Figures', '' })
  Set-StaffOnly $figuresId $Name 'Contribute'
  Set-PnPListPermission -Identity $figuresId -Group "$Name Readers" -AddRole 'Read'

  if (-not $IsNew) { Write-Host '  Up to date.'; return }
  foreach ($person in $Writers) {
    try { Add-PnPGroupMember -LoginName $person -Group "$Name Writers" }
    catch { $todo.Add("Writers: add $person in the Knowledge Base, under Settings for $Name.") }
  }
  if ($Writers) { Write-Host "  Added $($Writers.Count) $(if ($Writers.Count -eq 1) { 'person' } else { 'people' }) who can write articles" }
  Add-Staff "$Name Approvers" $Approvers
  Add-Templates
  # Last, because templates would need approving too. Owners can turn it off in the portal.
  Set-PnPList -Identity $pagesId -EnableVersioning $true -EnableMinorVersions $true -MajorVersions 100 -MinorVersions 20 | Out-Null
  Set-PnPList -Identity $pagesId -EnableModeration $true -DraftVersionVisibility Author | Out-Null
  if (-not (Get-PnPNavigationNode -Location TopNavigationBar | Where-Object Title -eq 'Knowledge Base')) {
    Add-PnPNavigationNode -Location TopNavigationBar -Title 'Knowledge Base' -Url "$portalUrl/SitePages/Help.aspx?area=$($Url.Split('/')[-1])" | Out-Null
  }
  Write-Host '  Articles need approval. You can change that in the Knowledge Base, under Settings.'
}

# Creates the full-page portal, and makes it the site's home page.
function Add-PortalPage {
  if (Test-Page 'Help') { Write-Host '  The page is already there.'; return }
  Add-PnPPage -Name 'Help' -Title 'Knowledge Base' -LayoutType SingleWebPartAppPage | Out-Null
  try {
    Add-PnPPageWebPart -Page 'Help' -Component (Get-Part 'Help' $portalPart) | Out-Null
    Set-PnPPage -Identity 'Help' -Publish | Out-Null
  }
  catch {
    $reason = $_
    Remove-PnPPage -Identity 'Help' -Force
    throw $reason
  }
  Set-PnPHomePage -RootFolderRelativeUrl 'SitePages/Help.aspx'
  Write-Host "  Created the page: $portalUrl"
}

Start-Transcript -Path (Join-Path $PSScriptRoot 'setup-log.txt') -Append | Out-Null
try {
  Write-Host "`nKNOWLEDGE BASE SETUP" -ForegroundColor Cyan
  Write-Host 'Installs the Knowledge Base, or updates it. Your articles are kept.'
  Write-Host 'Sign in as a Global Administrator when a browser window opens.'
  Assert-PowerShell

  $tenant = Select-Tenant
  $entraTenant = if ($saved['EntraTenant']) { $saved['EntraTenant'] } else { "$tenant.onmicrosoft.com" }
  Save-Answers
  $hubUrl = "https://$tenant.sharepoint.com/sites/SupportHub"
  $portalUrl = "https://$tenant.sharepoint.com/sites/KnowledgeBase"
  $adminUrl = "https://$tenant-admin.sharepoint.com"

  Write-Step 'Step 1 of 6: Signing in'
  Install-PnP
  $clientId = Get-ClientId

  Write-Step 'Step 2 of 6: Looking for the Support Hub'
  Connect-Site $adminUrl
  $hub = $false
  $itStaff = @()
  if (Find-Site $hubUrl) {
    Connect-Site $hubUrl
    $settingsList = "$((Find-List 'Lists/SupportHubSettings').Id)"
    $hub = [bool] $settingsList
    if ($hub) {
      $itUrl = Get-PnPListItem -List $settingsList | Where-Object { $_['Title'] -eq 'ITSiteUrl' } | ForEach-Object { "$($_['SettingValue'])".TrimEnd('/') } | Select-Object -First 1
      if ($itUrl) { Connect-Site $itUrl }
      if (Test-Group 'IT Support Staff') { $itStaff = @(Get-PnPGroupMember -Group 'IT Support Staff' | ForEach-Object { "$($_.LoginName)" } | Where-Object { $_ -and $_ -ne 'SHAREPOINT\system' }) }
    }
  }
  if ($hub) { Write-Host '  Found it. The Knowledge Base uses its logo and colour, and shows in the Helpdesk and the side panel.' }
  else { Write-Host '  It is not here, so this sets the Knowledge Base up on its own. If you add the Support Hub later, run this again to connect them.' }

  Write-Step 'Step 3 of 6: Portal site'
  Open-Site 'Knowledge Base' $portalUrl
  Set-PnPWebPermission -User (Get-Everyone) -AddRole 'Read'
  $portalSettings = Get-OrAddList 'Knowledge Settings' 'Lists/KnowledgeSettings'
  Add-Columns $portalSettings ([ordered]@{ SettingValue = 'Text', 'Value', '' })
  Set-OwnersOnly $portalSettings
  $areasList = Get-OrAddList 'Knowledge Areas' 'Lists/KnowledgeAreas'
  Add-Columns $areasList ([ordered]@{
    Audience = 'Choice', 'Who can read it', '<Default>Only chosen people</Default><CHOICES><CHOICE>Everyone</CHOICE><CHOICE>Only chosen people</CHOICE></CHOICES>'
    Team = 'Choice', 'Support Hub team', '<CHOICES><CHOICE>IT Support</CHOICE><CHOICE>Site Team</CHOICE></CHOICES>'
    Welcome = 'Text', 'Welcome', ''; Intro = 'Text', 'Text under the welcome', ''; Colour = 'Text', 'Colour', ''; Contact = 'Text', 'Contact', ''
    EmailApprovers = 'Choice', 'Email approvers', '<Default>Yes</Default><CHOICES><CHOICE>Yes</CHOICE><CHOICE>No</CHOICE></CHOICES>'
    InUse = 'Choice', 'In use', '<Default>Yes</Default><CHOICES><CHOICE>Yes</CHOICE><CHOICE>No</CHOICE></CHOICES>'
    SortOrder = 'Number', 'Order', ''; SiteUrl = 'Text', 'Site address (filled in for you)', ''; SetUpAs = 'Text', 'Set up as (filled in for you)', ''
  })
  Set-OwnersOnly $areasList
  $settingsList = $portalSettings
  Set-HubSetting 'HubUrl' $(if ($hub) { $hubUrl } else { '' })
  foreach ($name in 'OrganisationName', 'LogoUrl', 'AccentColour') {
    if (-not (Get-PnPListItem -List $portalSettings | Where-Object { $_['Title'] -eq $name })) { Add-PnPListItem -List $portalSettings -Values @{ Title = $name } | Out-Null }
  }
  if (-not (Get-PnPListItem -List $areasList)) {
    $team = if ($hub) { 'IT Support' } else { $null }
    Add-PnPListItem -List $areasList -Values @{ Title = 'IT help'; Audience = 'Everyone'; Team = $team; Welcome = 'How can we help you, {first name}?'; EmailApprovers = 'Yes'; InUse = 'Yes'; SortOrder = 10 } | Out-Null
    Add-PnPListItem -List $areasList -Values @{ Title = 'Internal IT'; Audience = 'Only chosen people'; Team = $team; Welcome = 'What are you looking for, {first name}?'; EmailApprovers = 'Yes'; InUse = 'Yes'; SortOrder = 20 } | Out-Null
  }
  else {
    if ($hub -and -not (Get-PnPListItem -List $areasList | Where-Object { $_['Team'] })) {
      # The Support Hub was added after the Knowledge Base.
      Get-PnPListItem -List $areasList | Where-Object { $_['SetUpAs'] -in 'IT help', 'Internal IT' } |
        ForEach-Object { Set-PnPListItem -List $areasList -Identity ($_['ID'] ?? $_.Id) -Values @{ Team = 'IT Support' } | Out-Null }
    }
    while ($name = Read-Once 'Add another area, such as HR? Type its name, or press Enter to skip' '\w') {
      $open = Confirm-Yes "Can everyone in your organisation read $name? N means only the people you choose"
      Add-PnPListItem -List $areasList -Values @{ Title = $name; Audience = $(if ($open) { 'Everyone' } else { 'Only chosen people' }); EmailApprovers = 'Yes'; InUse = 'Yes'; SortOrder = 100 } | Out-Null
    }
  }

  Write-Step 'Step 4 of 6: Uploading the app'
  Publish-App 'support-hub-knowledge.sppkg'

  Write-Step 'Step 5 of 6: Areas and the page'
  Connect-Site $portalUrl
  $rows = @(Get-PnPListItem -List $areasList | ForEach-Object {
    @{ Id = $_['ID'] ?? $_.Id; Title = "$($_['Title'])".Trim(); SetUpAs = "$($_['SetUpAs'])".Trim(); SiteUrl = "$($_['SiteUrl'])".Trim(); Audience = "$($_['Audience'])" }
  } | Where-Object { $_.Title })
  $new = @($rows | Where-Object { -not $_.SetUpAs })
  $approvers = ''
  $writers = $itStaff
  if ($new) {
    Write-Host "  New: $(($new | ForEach-Object Title) -join ', ')"
    Write-Host '  You can change who writes and approves at any time, in the Knowledge Base under Settings.'
    if (-not $writers) { $writers = @((Read-Once 'Who can write articles? Email addresses, with commas between them (Enter to skip)' '@') -split '[,;]' | ForEach-Object Trim | Where-Object { $_ }) }
    $approvers = Read-Once 'Who can approve articles? Email addresses, with commas between them (Enter to skip)' '@'
  }
  $used = @($rows | Where-Object SetUpAs | ForEach-Object { Get-SiteKey $_.SetUpAs })
  foreach ($row in $rows) {
    if ($row.SetUpAs) { Set-Area $row.SetUpAs $row.SiteUrl $row.Audience $false @() ''; continue }
    $name = Get-AreaName $row.Title
    if (-not (Get-SiteKey $name)) { $name = "Area $($row.Id)" }
    if ($used -contains (Get-SiteKey $name)) { $name = "$name $($row.Id)" }
    $used += Get-SiteKey $name
    $url = "$portalUrl-$(Get-SiteKey $name)"
    Set-Area $name $url $row.Audience $true $writers $approvers
    # Only now does it show in the portal.
    Connect-Site $portalUrl
    Set-PnPListItem -List $areasList -Identity $row.Id -Values @{ SiteUrl = $url; SetUpAs = $name } | Out-Null
  }
  Connect-Site $portalUrl
  Add-PortalPage
  if ($hub) {
    Connect-Site $hubUrl
    $settingsList = "$((Find-List 'Lists/SupportHubSettings').Id)"
    Set-HubSetting 'KnowledgeUrl' '/sites/KnowledgeBase'
    if (-not (Get-PnPNavigationNode -Location TopNavigationBar | Where-Object Title -eq 'Knowledge Base')) {
      Add-PnPNavigationNode -Location TopNavigationBar -Title 'Knowledge Base' -Url $portalUrl | Out-Null
    }
    Write-Host '  Connected to the Helpdesk and the side panel.'
  }

  Write-Step 'Step 6 of 6: Permission to send email'
  Approve-Mail 'support-hub-knowledge.sppkg' @('Mail.Send')

  Write-Host "`nKNOWLEDGE BASE FINISHED" -ForegroundColor Green
  if ($todo.Count) {
    Write-Host 'Please do these by hand:' -ForegroundColor Yellow
    $todo | ForEach-Object { Write-Host "  - $_" }
  }
  Write-Host "Open it at: $portalUrl"
}
catch {
  $failed = $true
  Write-Host "`nSETUP STOPPED: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host "This happened at: $($_.InvocationInfo.MyCommand) (line $($_.InvocationInfo.ScriptLineNumber))"
  Write-Host 'Nothing you already had was removed. Fix the problem and run the installer again; it carries on from where it was.'
  Write-Host "Details are in Files\setup-log.txt."
}
finally {
  Clear-SignIn
  Stop-Transcript | Out-Null
}
# Tells the updater whether it worked.
if ($failed) { exit 1 }
