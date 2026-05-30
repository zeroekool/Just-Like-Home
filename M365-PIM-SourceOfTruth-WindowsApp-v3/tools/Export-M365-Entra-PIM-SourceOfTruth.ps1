# Run in PowerShell 7
# Microsoft 365 / Entra Official Role + PIM Source-of-Truth Export
# CSV + UI-ready JSON output
# No custom tiering. No local interpretation.

$ErrorActionPreference = "Stop"

$OutputRoot = "C:\Temp\M365-Entra-Role-Audit"
$DateStamp  = Get-Date -Format "yyyyMMdd-HHmmss"
$OutputPath = Join-Path $OutputRoot $DateStamp

New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null

$RequiredModules = @(
    "Microsoft.Graph.Authentication"
)

foreach ($Module in $RequiredModules) {
    if (-not (Get-Module -ListAvailable -Name $Module)) {
        Install-Module $Module -Scope CurrentUser -Force -AllowClobber
    }
}

Import-Module Microsoft.Graph.Authentication

$Scopes = @(
    "Directory.Read.All",
    "User.Read.All",
    "Group.Read.All",
    "RoleManagement.Read.Directory",
    "RoleAssignmentSchedule.Read.Directory",
    "RoleEligibilitySchedule.Read.Directory",
    "PrivilegedAssignmentSchedule.Read.AzureADGroup",
    "PrivilegedEligibilitySchedule.Read.AzureADGroup"
)

Connect-MgGraph -Scopes $Scopes -NoWelcome

function Get-GraphProp {
    param(
        [Parameter(Mandatory = $false)]
        $Object,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $Object) {
        return $null
    }

    if ($Object -is [hashtable]) {
        if ($Object.ContainsKey($Name)) {
            return $Object[$Name]
        }
        return $null
    }

    $Property = $Object.PSObject.Properties[$Name]

    if ($Property) {
        return $Property.Value
    }

    return $null
}

function Invoke-GraphPagedGet {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter(Mandatory = $false)]
        [hashtable]$Headers
    )

    $Results = @()
    $NextUri = $Uri

    do {
        if ($Headers) {
            $Response = Invoke-MgGraphRequest -Method GET -Uri $NextUri -Headers $Headers
        }
        else {
            $Response = Invoke-MgGraphRequest -Method GET -Uri $NextUri
        }

        $Values = Get-GraphProp -Object $Response -Name "value"

        if ($Values) {
            $Results += $Values
        }

        $NextUri = Get-GraphProp -Object $Response -Name "@odata.nextLink"
    }
    while ($NextUri)

    return $Results
}

function Get-DirectoryObjectSummary {
    param(
        [Parameter(Mandatory = $false)]
        $Object
    )

    if ($null -eq $Object) {
        return [PSCustomObject]@{
            ObjectId             = $null
            ObjectType           = $null
            DisplayName          = $null
            UserPrincipalName    = $null
            Mail                 = $null
            AppId                = $null
            ServicePrincipalType = $null
            IsAssignableToRole   = $null
        }
    }

    [PSCustomObject]@{
        ObjectId             = Get-GraphProp -Object $Object -Name "id"
        ObjectType           = Get-GraphProp -Object $Object -Name "@odata.type"
        DisplayName          = Get-GraphProp -Object $Object -Name "displayName"
        UserPrincipalName    = Get-GraphProp -Object $Object -Name "userPrincipalName"
        Mail                 = Get-GraphProp -Object $Object -Name "mail"
        AppId                = Get-GraphProp -Object $Object -Name "appId"
        ServicePrincipalType = Get-GraphProp -Object $Object -Name "servicePrincipalType"
        IsAssignableToRole   = Get-GraphProp -Object $Object -Name "isAssignableToRole"
    }
}

function Convert-DirectoryRoleScheduleInstance {
    param(
        [Parameter(Mandatory = $true)]
        $Instance,

        [Parameter(Mandatory = $true)]
        [string]$AssignmentState,

        [Parameter(Mandatory = $false)]
        [hashtable]$RoleAssignableGroupLookup
    )

    $Principal = Get-GraphProp -Object $Instance -Name "principal"
    $RoleDef   = Get-GraphProp -Object $Instance -Name "roleDefinition"
    $Scope     = Get-GraphProp -Object $Instance -Name "directoryScope"

    $PrincipalSummary = Get-DirectoryObjectSummary -Object $Principal

    $PrincipalIsRoleAssignableGroup = $null

    if ($RoleAssignableGroupLookup -and $PrincipalSummary.ObjectId) {
        $PrincipalIsRoleAssignableGroup = $RoleAssignableGroupLookup.ContainsKey($PrincipalSummary.ObjectId)
    }

    [PSCustomObject]@{
        SourceSystem                   = "Microsoft Entra Directory Roles"
        AssignmentState                = $AssignmentState
        RoleDisplayName                = Get-GraphProp -Object $RoleDef -Name "displayName"
        RoleDefinitionId               = Get-GraphProp -Object $Instance -Name "roleDefinitionId"
        RoleTemplateId                 = Get-GraphProp -Object $RoleDef -Name "templateId"
        RoleIsBuiltIn                  = Get-GraphProp -Object $RoleDef -Name "isBuiltIn"
        RoleIsEnabled                  = Get-GraphProp -Object $RoleDef -Name "isEnabled"
        PrincipalDisplayName           = $PrincipalSummary.DisplayName
        PrincipalUserPrincipalName     = $PrincipalSummary.UserPrincipalName
        PrincipalMail                  = $PrincipalSummary.Mail
        PrincipalType                  = $PrincipalSummary.ObjectType
        PrincipalId                    = Get-GraphProp -Object $Instance -Name "principalId"
        PrincipalIsRoleAssignableGroup = $PrincipalIsRoleAssignableGroup
        DirectoryScopeId               = Get-GraphProp -Object $Instance -Name "directoryScopeId"
        DirectoryScopeDisplayName      = Get-GraphProp -Object $Scope -Name "displayName"
        AppScopeId                     = Get-GraphProp -Object $Instance -Name "appScopeId"
        MemberType                     = Get-GraphProp -Object $Instance -Name "memberType"
        StartDateTime                  = Get-GraphProp -Object $Instance -Name "startDateTime"
        EndDateTime                    = Get-GraphProp -Object $Instance -Name "endDateTime"
        ScheduleInstanceId             = Get-GraphProp -Object $Instance -Name "id"
    }
}

function Convert-PimGroupScheduleInstance {
    param(
        [Parameter(Mandatory = $true)]
        $Instance,

        [Parameter(Mandatory = $true)]
        [string]$AssignmentState,

        [Parameter(Mandatory = $false)]
        [hashtable]$RoleAssignableGroupLookup
    )

    $Group     = Get-GraphProp -Object $Instance -Name "group"
    $Principal = Get-GraphProp -Object $Instance -Name "principal"

    $GroupSummary     = Get-DirectoryObjectSummary -Object $Group
    $PrincipalSummary = Get-DirectoryObjectSummary -Object $Principal

    $GroupIsRoleAssignable = $null

    if ($RoleAssignableGroupLookup -and $GroupSummary.ObjectId) {
        $GroupIsRoleAssignable = $RoleAssignableGroupLookup.ContainsKey($GroupSummary.ObjectId)
    }

    [PSCustomObject]@{
        SourceSystem               = "Microsoft Entra PIM for Groups"
        AssignmentState            = $AssignmentState
        GroupDisplayName           = $GroupSummary.DisplayName
        GroupId                    = Get-GraphProp -Object $Instance -Name "groupId"
        GroupMail                  = $GroupSummary.Mail
        GroupIsRoleAssignable      = $GroupIsRoleAssignable
        AccessId                   = Get-GraphProp -Object $Instance -Name "accessId"
        MemberType                 = Get-GraphProp -Object $Instance -Name "memberType"
        PrincipalDisplayName       = $PrincipalSummary.DisplayName
        PrincipalUserPrincipalName = $PrincipalSummary.UserPrincipalName
        PrincipalMail              = $PrincipalSummary.Mail
        PrincipalType              = $PrincipalSummary.ObjectType
        PrincipalId                = Get-GraphProp -Object $Instance -Name "principalId"
        StartDateTime              = Get-GraphProp -Object $Instance -Name "startDateTime"
        EndDateTime                = Get-GraphProp -Object $Instance -Name "endDateTime"
        ScheduleInstanceId         = Get-GraphProp -Object $Instance -Name "id"
    }
}

function Export-CsvSafe {
    param(
        [Parameter(Mandatory = $true)]
        $Data,

        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    @($Data) | Export-Csv -Path $Path -NoTypeInformation
}

function ConvertTo-UiRoleDefinition {
    param(
        [Parameter(Mandatory = $true)]
        $Role
    )

    [PSCustomObject]@{
        sourceSystem                = $Role.SourceSystem
        roleDefinitionId            = $Role.RoleDefinitionId
        displayName                 = $Role.DisplayName
        description                 = $Role.Description
        isBuiltIn                   = $Role.IsBuiltIn
        isEnabled                   = $Role.IsEnabled
        isPrivileged                = $Role.IsPrivileged
        templateId                  = $Role.TemplateId
        version                     = $Role.Version
        resourceScopes              = @($Role.ResourceScopes -split ";" | Where-Object { $_ })
        allowedResourceActionsCount = $Role.AllowedResourceActionsCount
        allowedResourceActions      = @($Role.AllowedResourceActions -split ";" | Where-Object { $_ })
        classificationSource        = $Role.ClassificationSource
        localInterpretationUsed     = $Role.LocalInterpretationUsed
    }
}

function ConvertTo-UiDirectoryRoleAssignment {
    param(
        [Parameter(Mandatory = $true)]
        $Assignment
    )

    [PSCustomObject]@{
        sourceSystem                   = $Assignment.SourceSystem
        assignmentState                = $Assignment.AssignmentState
        roleDisplayName                = $Assignment.RoleDisplayName
        roleDefinitionId               = $Assignment.RoleDefinitionId
        roleTemplateId                 = $Assignment.RoleTemplateId
        roleIsBuiltIn                  = $Assignment.RoleIsBuiltIn
        roleIsEnabled                  = $Assignment.RoleIsEnabled
        principalDisplayName           = $Assignment.PrincipalDisplayName
        principalUserPrincipalName     = $Assignment.PrincipalUserPrincipalName
        principalMail                  = $Assignment.PrincipalMail
        principalType                  = $Assignment.PrincipalType
        principalId                    = $Assignment.PrincipalId
        principalIsRoleAssignableGroup = $Assignment.PrincipalIsRoleAssignableGroup
        directoryScopeId               = $Assignment.DirectoryScopeId
        directoryScopeDisplayName      = $Assignment.DirectoryScopeDisplayName
        appScopeId                     = $Assignment.AppScopeId
        memberType                     = $Assignment.MemberType
        startDateTime                  = $Assignment.StartDateTime
        endDateTime                    = $Assignment.EndDateTime
        scheduleInstanceId             = $Assignment.ScheduleInstanceId
        localInterpretationUsed        = $false
    }
}

function ConvertTo-UiPimGroupAssignment {
    param(
        [Parameter(Mandatory = $true)]
        $Assignment
    )

    [PSCustomObject]@{
        sourceSystem               = $Assignment.SourceSystem
        assignmentState            = $Assignment.AssignmentState
        groupDisplayName           = $Assignment.GroupDisplayName
        groupId                    = $Assignment.GroupId
        groupMail                  = $Assignment.GroupMail
        groupIsRoleAssignable      = $Assignment.GroupIsRoleAssignable
        accessId                   = $Assignment.AccessId
        memberType                 = $Assignment.MemberType
        principalDisplayName       = $Assignment.PrincipalDisplayName
        principalUserPrincipalName = $Assignment.PrincipalUserPrincipalName
        principalMail              = $Assignment.PrincipalMail
        principalType              = $Assignment.PrincipalType
        principalId                = $Assignment.PrincipalId
        startDateTime              = $Assignment.StartDateTime
        endDateTime                = $Assignment.EndDateTime
        scheduleInstanceId         = $Assignment.ScheduleInstanceId
        localInterpretationUsed    = $false
    }
}

# --- Restrict script to active Global Administrators only ---

$GlobalAdminRoleDefinitionId = "62e90394-69f5-4237-9190-012177145e10"

$MgContext = Get-MgContext

if (-not $MgContext -or -not $MgContext.Account) {
    throw "No Microsoft Graph session found. Connect to Microsoft Graph first."
}

$CurrentUser = Invoke-MgGraphRequest `
    -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/me?`$select=id,displayName,userPrincipalName,mail"

$CurrentUserId = Get-GraphProp -Object $CurrentUser -Name "id"

$GlobalAdminAssignments = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignmentScheduleInstances?`$filter=roleDefinitionId eq '$GlobalAdminRoleDefinitionId'&`$expand=principal,roleDefinition&`$top=100"

$DirectGlobalAdmin = $GlobalAdminAssignments | Where-Object {
    (Get-GraphProp -Object $_ -Name "principalId") -eq $CurrentUserId
}

$CurrentUserGroups = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/me/transitiveMemberOf/microsoft.graph.group?`$select=id,displayName,isAssignableToRole&`$top=999"

$CurrentUserGroupIds = @(
    $CurrentUserGroups | ForEach-Object {
        Get-GraphProp -Object $_ -Name "id"
    }
)

$GroupBasedGlobalAdmin = $GlobalAdminAssignments | Where-Object {
    (Get-GraphProp -Object $_ -Name "principalId") -in $CurrentUserGroupIds
}

if (-not $DirectGlobalAdmin -and -not $GroupBasedGlobalAdmin) {
    throw "Access denied. This script can only be run by an active Global Administrator. If you are eligible through PIM, activate Global Administrator first, then rerun the script."
}

Write-Host "Global Administrator check passed for $($MgContext.Account)." -ForegroundColor Green

# --- Tenant export info ---

$Organization = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/organization?`$select=id,displayName,verifiedDomains"

$OrgObject = $Organization | Select-Object -First 1

$TenantInfo = [PSCustomObject]@{
    TenantId          = $MgContext.TenantId
    TenantName        = Get-GraphProp -Object $OrgObject -Name "displayName"
    Account           = $MgContext.Account
    Environment       = $MgContext.Environment
    ExportDate        = Get-Date
    OutputPath        = $OutputPath
    SourceOfTruth     = "Microsoft Graph"
    CustomTieringUsed = $false
}

Export-CsvSafe -Data $TenantInfo -Path (Join-Path $OutputPath "00-Tenant-Export-Info.csv")

# --- Microsoft official Entra role definitions ---

Write-Host "Exporting Microsoft-defined Entra role definitions..." -ForegroundColor Cyan

$RoleDefinitions = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/beta/roleManagement/directory/roleDefinitions?`$select=id,displayName,description,isBuiltIn,isEnabled,isPrivileged,templateId,version,resourceScopes,rolePermissions&`$top=100"

$RoleDefinitionsExport = foreach ($Role in $RoleDefinitions) {
    $RolePermissions = Get-GraphProp -Object $Role -Name "rolePermissions"
    $AllowedActions = @()

    foreach ($Permission in $RolePermissions) {
        $Actions = Get-GraphProp -Object $Permission -Name "allowedResourceActions"
        if ($Actions) {
            $AllowedActions += $Actions
        }
    }

    [PSCustomObject]@{
        SourceSystem                = "Microsoft Entra Directory Roles"
        RoleDefinitionId            = Get-GraphProp -Object $Role -Name "id"
        DisplayName                 = Get-GraphProp -Object $Role -Name "displayName"
        Description                 = Get-GraphProp -Object $Role -Name "description"
        IsBuiltIn                   = Get-GraphProp -Object $Role -Name "isBuiltIn"
        IsEnabled                   = Get-GraphProp -Object $Role -Name "isEnabled"
        IsPrivileged                = Get-GraphProp -Object $Role -Name "isPrivileged"
        TemplateId                  = Get-GraphProp -Object $Role -Name "templateId"
        Version                     = Get-GraphProp -Object $Role -Name "version"
        ResourceScopes              = ((Get-GraphProp -Object $Role -Name "resourceScopes") -join ";")
        AllowedResourceActionsCount = @($AllowedActions).Count
        AllowedResourceActions      = ($AllowedActions -join ";")
        ClassificationSource        = "Microsoft Graph unifiedRoleDefinition"
        LocalInterpretationUsed     = $false
    }
}

Export-CsvSafe -Data ($RoleDefinitionsExport | Sort-Object DisplayName) -Path (Join-Path $OutputPath "01-Microsoft-Entra-Official-Role-Definitions.csv")

# --- Role-assignable groups ---

Write-Host "Exporting Microsoft Entra role-assignable groups..." -ForegroundColor Cyan

$RoleAssignableGroups = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/groups?`$filter=isAssignableToRole eq true&`$select=id,displayName,description,mail,mailNickname,securityEnabled,mailEnabled,groupTypes,isAssignableToRole,onPremisesSyncEnabled,createdDateTime&`$top=999" `
    -Headers @{ ConsistencyLevel = "eventual" }

$RoleAssignableGroupsExport = foreach ($Group in $RoleAssignableGroups) {
    [PSCustomObject]@{
        SourceSystem          = "Microsoft Entra Groups"
        GroupId               = Get-GraphProp -Object $Group -Name "id"
        DisplayName           = Get-GraphProp -Object $Group -Name "displayName"
        Description           = Get-GraphProp -Object $Group -Name "description"
        Mail                  = Get-GraphProp -Object $Group -Name "mail"
        MailNickname          = Get-GraphProp -Object $Group -Name "mailNickname"
        SecurityEnabled       = Get-GraphProp -Object $Group -Name "securityEnabled"
        MailEnabled           = Get-GraphProp -Object $Group -Name "mailEnabled"
        GroupTypes            = ((Get-GraphProp -Object $Group -Name "groupTypes") -join ";")
        IsAssignableToRole    = Get-GraphProp -Object $Group -Name "isAssignableToRole"
        OnPremisesSyncEnabled = Get-GraphProp -Object $Group -Name "onPremisesSyncEnabled"
        CreatedDateTime       = Get-GraphProp -Object $Group -Name "createdDateTime"
    }
}

Export-CsvSafe -Data ($RoleAssignableGroupsExport | Sort-Object DisplayName) -Path (Join-Path $OutputPath "02-Microsoft-Entra-Role-Assignable-Groups.csv")

$RoleAssignableGroupLookup = @{}
foreach ($Group in $RoleAssignableGroupsExport) {
    if ($Group.GroupId) {
        $RoleAssignableGroupLookup[$Group.GroupId] = $true
    }
}

# --- Entra active role assignments ---

Write-Host "Exporting active Entra role assignments..." -ForegroundColor Cyan

$ActiveRoleAssignmentsRaw = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignmentScheduleInstances?`$expand=principal,roleDefinition,directoryScope&`$top=100"

$ActiveRoleAssignmentsExport = foreach ($Assignment in $ActiveRoleAssignmentsRaw) {
    Convert-DirectoryRoleScheduleInstance `
        -Instance $Assignment `
        -AssignmentState "Active" `
        -RoleAssignableGroupLookup $RoleAssignableGroupLookup
}

Export-CsvSafe -Data ($ActiveRoleAssignmentsExport | Sort-Object RoleDisplayName, PrincipalDisplayName) -Path (Join-Path $OutputPath "03-Entra-Active-Role-Assignments.csv")

# --- Entra eligible role assignments ---

Write-Host "Exporting eligible Entra role assignments..." -ForegroundColor Cyan

$EligibleRoleAssignmentsRaw = Invoke-GraphPagedGet `
    -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$expand=principal,roleDefinition,directoryScope&`$top=100"

$EligibleRoleAssignmentsExport = foreach ($Assignment in $EligibleRoleAssignmentsRaw) {
    Convert-DirectoryRoleScheduleInstance `
        -Instance $Assignment `
        -AssignmentState "Eligible" `
        -RoleAssignableGroupLookup $RoleAssignableGroupLookup
}

Export-CsvSafe -Data ($EligibleRoleAssignmentsExport | Sort-Object RoleDisplayName, PrincipalDisplayName) -Path (Join-Path $OutputPath "04-Entra-Eligible-Role-Assignments.csv")

# --- Combined Entra role assignments ---

Write-Host "Combining active and eligible Entra role assignments..." -ForegroundColor Cyan

$AllDirectoryRoleAssignments = @()
$AllDirectoryRoleAssignments += $ActiveRoleAssignmentsExport
$AllDirectoryRoleAssignments += $EligibleRoleAssignmentsExport

Export-CsvSafe -Data ($AllDirectoryRoleAssignments | Sort-Object RoleDisplayName, AssignmentState, PrincipalDisplayName) -Path (Join-Path $OutputPath "05-Entra-All-Role-Assignments-Combined.csv")

# --- Entra roles assigned to groups ---

Write-Host "Exporting Entra role assignments where the principal is a group..." -ForegroundColor Cyan

$RoleAssignmentsToGroups = $AllDirectoryRoleAssignments | Where-Object {
    $_.PrincipalType -eq "#microsoft.graph.group"
}

Export-CsvSafe -Data ($RoleAssignmentsToGroups | Sort-Object RoleDisplayName, AssignmentState, PrincipalDisplayName) -Path (Join-Path $OutputPath "06-Entra-Role-Assignments-To-Groups.csv")

# --- PIM for Groups active assignments ---

Write-Host "Exporting PIM for Groups active assignments..." -ForegroundColor Cyan

$PimGroupActiveAssignmentsExport = @()
$PimGroupEligibleAssignmentsExport = @()
$ExportErrors = @()

try {
    $PimGroupActiveAssignmentsRaw = Invoke-GraphPagedGet `
        -Uri "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/assignmentScheduleInstances?`$expand=group,principal&`$top=100"

    $PimGroupActiveAssignmentsExport = foreach ($Assignment in $PimGroupActiveAssignmentsRaw) {
        Convert-PimGroupScheduleInstance `
            -Instance $Assignment `
            -AssignmentState "Active" `
            -RoleAssignableGroupLookup $RoleAssignableGroupLookup
    }

    Export-CsvSafe -Data ($PimGroupActiveAssignmentsExport | Sort-Object GroupDisplayName, AccessId, PrincipalDisplayName) -Path (Join-Path $OutputPath "07-PIM-Groups-Active-Membership-Ownership.csv")
}
catch {
    $ExportErrors += [PSCustomObject]@{
        ExportName = "PIM for Groups Active Assignments"
        Status     = "Failed"
        Error      = $_.Exception.Message
        Note       = "Verify Graph permissions and tenant licensing for PIM for Groups."
    }

    Export-CsvSafe -Data $ExportErrors[-1] -Path (Join-Path $OutputPath "07-PIM-Groups-Active-Membership-Ownership-ERROR.csv")
    Write-Warning "PIM for Groups active assignment export failed: $($_.Exception.Message)"
}

# --- PIM for Groups eligible assignments ---

Write-Host "Exporting PIM for Groups eligible assignments..." -ForegroundColor Cyan

try {
    $PimGroupEligibleAssignmentsRaw = Invoke-GraphPagedGet `
        -Uri "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilityScheduleInstances?`$expand=group,principal&`$top=100"

    $PimGroupEligibleAssignmentsExport = foreach ($Assignment in $PimGroupEligibleAssignmentsRaw) {
        Convert-PimGroupScheduleInstance `
            -Instance $Assignment `
            -AssignmentState "Eligible" `
            -RoleAssignableGroupLookup $RoleAssignableGroupLookup
    }

    Export-CsvSafe -Data ($PimGroupEligibleAssignmentsExport | Sort-Object GroupDisplayName, AccessId, PrincipalDisplayName) -Path (Join-Path $OutputPath "08-PIM-Groups-Eligible-Membership-Ownership.csv")
}
catch {
    $ExportErrors += [PSCustomObject]@{
        ExportName = "PIM for Groups Eligible Assignments"
        Status     = "Failed"
        Error      = $_.Exception.Message
        Note       = "Verify Graph permissions and tenant licensing for PIM for Groups."
    }

    Export-CsvSafe -Data $ExportErrors[-1] -Path (Join-Path $OutputPath "08-PIM-Groups-Eligible-Membership-Ownership-ERROR.csv")
    Write-Warning "PIM for Groups eligible assignment export failed: $($_.Exception.Message)"
}

# --- Combined Microsoft privilege assignment view ---

Write-Host "Creating combined Microsoft privilege assignment view..." -ForegroundColor Cyan

$CombinedMicrosoftPrivilegeAssignments = @()

foreach ($Item in $AllDirectoryRoleAssignments) {
    $CombinedMicrosoftPrivilegeAssignments += [PSCustomObject]@{
        SourceSystem               = $Item.SourceSystem
        AssignmentState            = $Item.AssignmentState
        PrivilegedObjectType       = "Entra Directory Role"
        PrivilegedObjectName       = $Item.RoleDisplayName
        PrivilegedObjectId         = $Item.RoleDefinitionId
        AccessType                 = $Item.MemberType
        PrincipalDisplayName       = $Item.PrincipalDisplayName
        PrincipalUserPrincipalName = $Item.PrincipalUserPrincipalName
        PrincipalMail              = $Item.PrincipalMail
        PrincipalType              = $Item.PrincipalType
        PrincipalId                = $Item.PrincipalId
        Scope                      = $Item.DirectoryScopeId
        StartDateTime              = $Item.StartDateTime
        EndDateTime                = $Item.EndDateTime
        SourceScheduleInstanceId   = $Item.ScheduleInstanceId
        LocalInterpretationUsed    = $false
    }
}

foreach ($Item in $PimGroupActiveAssignmentsExport) {
    $CombinedMicrosoftPrivilegeAssignments += [PSCustomObject]@{
        SourceSystem               = $Item.SourceSystem
        AssignmentState            = $Item.AssignmentState
        PrivilegedObjectType       = "PIM for Groups"
        PrivilegedObjectName       = $Item.GroupDisplayName
        PrivilegedObjectId         = $Item.GroupId
        AccessType                 = $Item.AccessId
        PrincipalDisplayName       = $Item.PrincipalDisplayName
        PrincipalUserPrincipalName = $Item.PrincipalUserPrincipalName
        PrincipalMail              = $Item.PrincipalMail
        PrincipalType              = $Item.PrincipalType
        PrincipalId                = $Item.PrincipalId
        Scope                      = $Item.GroupId
        StartDateTime              = $Item.StartDateTime
        EndDateTime                = $Item.EndDateTime
        SourceScheduleInstanceId   = $Item.ScheduleInstanceId
        LocalInterpretationUsed    = $false
    }
}

foreach ($Item in $PimGroupEligibleAssignmentsExport) {
    $CombinedMicrosoftPrivilegeAssignments += [PSCustomObject]@{
        SourceSystem               = $Item.SourceSystem
        AssignmentState            = $Item.AssignmentState
        PrivilegedObjectType       = "PIM for Groups"
        PrivilegedObjectName       = $Item.GroupDisplayName
        PrivilegedObjectId         = $Item.GroupId
        AccessType                 = $Item.AccessId
        PrincipalDisplayName       = $Item.PrincipalDisplayName
        PrincipalUserPrincipalName = $Item.PrincipalUserPrincipalName
        PrincipalMail              = $Item.PrincipalMail
        PrincipalType              = $Item.PrincipalType
        PrincipalId                = $Item.PrincipalId
        Scope                      = $Item.GroupId
        StartDateTime              = $Item.StartDateTime
        EndDateTime                = $Item.EndDateTime
        SourceScheduleInstanceId   = $Item.ScheduleInstanceId
        LocalInterpretationUsed    = $false
    }
}

Export-CsvSafe -Data ($CombinedMicrosoftPrivilegeAssignments | Sort-Object SourceSystem, PrivilegedObjectName, AssignmentState, PrincipalDisplayName) -Path (Join-Path $OutputPath "09-Microsoft-Privilege-Assignments-Combined.csv")

# --- Most privileged principals, Microsoft-source-only ---
# This is not a custom Tier 0/Tier 1 model. It is a factual rollup of Microsoft-sourced assignments.

Write-Host "Creating Microsoft-source principal privilege rollup..." -ForegroundColor Cyan

$MostPrivilegedPrincipals = $CombinedMicrosoftPrivilegeAssignments |
    Where-Object { $_.PrincipalId } |
    Group-Object PrincipalId |
    ForEach-Object {
        $Assignments = @($_.Group)
        $First = $Assignments | Select-Object -First 1
        $ActiveCount = @($Assignments | Where-Object { $_.AssignmentState -eq "Active" }).Count
        $EligibleCount = @($Assignments | Where-Object { $_.AssignmentState -eq "Eligible" }).Count
        $DirectoryRoleCount = @($Assignments | Where-Object { $_.PrivilegedObjectType -eq "Entra Directory Role" }).Count
        $PimGroupCount = @($Assignments | Where-Object { $_.PrivilegedObjectType -eq "PIM for Groups" }).Count

        [PSCustomObject]@{
            PrincipalId                    = $_.Name
            PrincipalDisplayName           = $First.PrincipalDisplayName
            PrincipalUserPrincipalName     = $First.PrincipalUserPrincipalName
            PrincipalMail                  = $First.PrincipalMail
            PrincipalType                  = $First.PrincipalType
            TotalPrivilegeAssignments      = $Assignments.Count
            ActiveAssignments              = $ActiveCount
            EligibleAssignments            = $EligibleCount
            EntraDirectoryRoleAssignments  = $DirectoryRoleCount
            PimForGroupsAssignments        = $PimGroupCount
            PrivilegedObjects              = (($Assignments | ForEach-Object { "$($_.AssignmentState): $($_.PrivilegedObjectType): $($_.PrivilegedObjectName)" }) -join ";")
            RankingSource                  = "Microsoft Graph assignment counts only"
            LocalInterpretationUsed        = $false
        }
    } |
    Sort-Object ActiveAssignments, TotalPrivilegeAssignments, EntraDirectoryRoleAssignments -Descending

Export-CsvSafe -Data $MostPrivilegedPrincipals -Path (Join-Path $OutputPath "10-Most-Privileged-Principals-Microsoft-Source.csv")

# --- Summary file ---

$Summary = [PSCustomObject]@{
    ExportDate                         = Get-Date
    TenantId                           = $MgContext.TenantId
    TenantName                         = $TenantInfo.TenantName
    Account                            = $MgContext.Account
    OutputPath                         = $OutputPath
    RoleDefinitionsCount               = @($RoleDefinitionsExport).Count
    MicrosoftPrivilegedRolesCount      = @($RoleDefinitionsExport | Where-Object { $_.IsPrivileged -eq $true }).Count
    RoleAssignableGroupsCount          = @($RoleAssignableGroupsExport).Count
    ActiveEntraRoleAssignmentsCount    = @($ActiveRoleAssignmentsExport).Count
    EligibleEntraRoleAssignmentsCount  = @($EligibleRoleAssignmentsExport).Count
    EntraRoleAssignmentsToGroupsCount  = @($RoleAssignmentsToGroups).Count
    PimGroupActiveAssignmentsCount     = @($PimGroupActiveAssignmentsExport).Count
    PimGroupEligibleAssignmentsCount   = @($PimGroupEligibleAssignmentsExport).Count
    CombinedAssignmentsCount           = @($CombinedMicrosoftPrivilegeAssignments).Count
    MostPrivilegedPrincipalsCount      = @($MostPrivilegedPrincipals).Count
    ExportErrorsCount                  = @($ExportErrors).Count
    CustomTieringUsed                  = $false
    SourceOfTruth                      = "Microsoft Graph"
    UiReadyJsonFile                    = "M365-Entra-PIM-SourceOfTruth.json"
}

Export-CsvSafe -Data $Summary -Path (Join-Path $OutputPath "11-Export-Summary.csv")

# --- UI-ready JSON output ---

Write-Host "Creating UI-ready JSON source file..." -ForegroundColor Cyan

$UiReadyJson = [PSCustomObject]@{
    metadata = [PSCustomObject]@{
        schemaName               = "M365-Entra-PIM-SourceOfTruth"
        schemaVersion            = "1.0"
        generatedAt              = (Get-Date).ToString("o")
        sourceOfTruth            = "Microsoft Graph"
        localInterpretationUsed  = $false
        customTieringUsed        = $false
        tenantId                 = $MgContext.TenantId
        tenantName               = $TenantInfo.TenantName
        exportedBy               = $MgContext.Account
        outputPath               = $OutputPath
        notes                    = @(
            "Role definitions, role permissions, assignments, role-assignable groups, and PIM for Groups data are sourced from Microsoft Graph.",
            "No internal Tier 0/Tier 1/Tier 2/Tier 3 classification is included.",
            "Any future internal risk guidance should be stored in a separate object and labeled as internal guidance."
        )
    }
    summary = $Summary
    microsoftDefinedRoleDefinitions = @($RoleDefinitionsExport | Sort-Object DisplayName | ForEach-Object { ConvertTo-UiRoleDefinition -Role $_ })
    microsoftPrivilegedRoleDefinitions = @($RoleDefinitionsExport | Where-Object { $_.IsPrivileged -eq $true } | Sort-Object DisplayName | ForEach-Object { ConvertTo-UiRoleDefinition -Role $_ })
    roleAssignableGroups = @($RoleAssignableGroupsExport | Sort-Object DisplayName)
    directoryRoleAssignments = [PSCustomObject]@{
        active   = @($ActiveRoleAssignmentsExport | Sort-Object RoleDisplayName, PrincipalDisplayName | ForEach-Object { ConvertTo-UiDirectoryRoleAssignment -Assignment $_ })
        eligible = @($EligibleRoleAssignmentsExport | Sort-Object RoleDisplayName, PrincipalDisplayName | ForEach-Object { ConvertTo-UiDirectoryRoleAssignment -Assignment $_ })
        combined = @($AllDirectoryRoleAssignments | Sort-Object RoleDisplayName, AssignmentState, PrincipalDisplayName | ForEach-Object { ConvertTo-UiDirectoryRoleAssignment -Assignment $_ })
        assignedToGroups = @($RoleAssignmentsToGroups | Sort-Object RoleDisplayName, AssignmentState, PrincipalDisplayName | ForEach-Object { ConvertTo-UiDirectoryRoleAssignment -Assignment $_ })
    }
    pimForGroups = [PSCustomObject]@{
        active   = @($PimGroupActiveAssignmentsExport | Sort-Object GroupDisplayName, AccessId, PrincipalDisplayName | ForEach-Object { ConvertTo-UiPimGroupAssignment -Assignment $_ })
        eligible = @($PimGroupEligibleAssignmentsExport | Sort-Object GroupDisplayName, AccessId, PrincipalDisplayName | ForEach-Object { ConvertTo-UiPimGroupAssignment -Assignment $_ })
    }
    combinedPrivilegeAssignments = @($CombinedMicrosoftPrivilegeAssignments | Sort-Object SourceSystem, PrivilegedObjectName, AssignmentState, PrincipalDisplayName)
    mostPrivilegedPrincipals = @($MostPrivilegedPrincipals)
    exportErrors = @($ExportErrors)
    internalGuidance = [PSCustomObject]@{
        enabled = $false
        note    = "Reserved for optional internal security guidance. Keep this separate from Microsoft-sourced facts."
        items   = @()
    }
}

$JsonPath = Join-Path $OutputPath "M365-Entra-PIM-SourceOfTruth.json"
$UiReadyJson | ConvertTo-Json -Depth 100 | Out-File -FilePath $JsonPath -Encoding UTF8

Write-Host ""
Write-Host "Export complete." -ForegroundColor Green
Write-Host "Output folder:" -ForegroundColor Green
Write-Host $OutputPath -ForegroundColor Yellow
Write-Host ""
Write-Host "UI-ready JSON:" -ForegroundColor Green
Write-Host $JsonPath -ForegroundColor Yellow
Write-Host ""
Write-Host "Files created:" -ForegroundColor Cyan
Get-ChildItem -Path $OutputPath -File | Sort-Object Name | Select-Object Name
