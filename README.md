# M365PlannerPro

![PowerShell](https://img.shields.io/badge/PowerShell-7.0+-blue.svg)
![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-Planner-green.svg)
![License](https://img.shields.io/badge/License-MIT-yellow.svg)
![Version](https://img.shields.io/badge/Version-1.1.0-brightgreen.svg)

Professional PowerShell module for advanced **Microsoft Planner** management with automatic concurrency control via ETags.

> **Note**: Replace repository URLs in this README with your actual GitHub repository URL after creating it.

## 🚀 Key Features

- **Automatic Concurrency Control**: All update operations handle ETags automatically with retry logic
- **Bulk Operations**: Import tasks from CSV and clone complete plans
- **Export/Import Plans**: Backup and restore plans to JSON or XML format
- **Advanced Reporting**: User workload analysis across multiple plans
- **Pipeline Support**: All functions are optimized to work with PowerShell pipelines
- **Verbose Logging**: Complete traceability of all operations with Microsoft Graph API

## 📋 Requirements

- **PowerShell 7.0+** (Compatible with PowerShell Desktop and Core)
- **Microsoft.Graph.Planner** module (version 2.0.0+)
- Microsoft Graph Permissions:
  - `Group.Read.All`
  - `Tasks.ReadWrite`
  - `User.Read.All` (for user assignments)

## 📦 Installation

### Step 1: Install Microsoft Graph SDK

```powershell
Install-Module Microsoft.Graph.Planner -Scope CurrentUser
```

### Step 2: Install M365PlannerPro

```powershell
# Option 1: Import from local path
Import-Module ".\M365PlannerPro\M365PlannerPro.psd1"

# Option 2: Copy to PowerShell modules path
$modulePath = "$HOME\Documents\PowerShell\Modules\M365PlannerPro"
Copy-Item -Path ".\M365PlannerPro" -Destination $modulePath -Recurse
Import-Module M365PlannerPro
```

### Step 3: Connect to Microsoft Graph

```powershell
Connect-MgGraph -Scopes "Group.Read.All", "Tasks.ReadWrite", "User.Read.All"
```

## 🎯 Available Functions

### 1. Copy-M365PPlan

Clones a complete plan (including buckets and tasks) from one group to another.

**Syntax:**
```powershell
Copy-M365PPlan -SourceGroupId <String> -SourcePlanId <String> -DestinationGroupId <String> [-NewPlanTitle <String>]
```

**Examples:**
```powershell
# Clone a plan with automatic title
Copy-M365PPlan -SourceGroupId "abc-123" -SourcePlanId "plan-456" -DestinationGroupId "xyz-789"

# Clone with custom title
Copy-M365PPlan -SourceGroupId "abc-123" -SourcePlanId "plan-456" `
               -DestinationGroupId "xyz-789" -NewPlanTitle "Q1 2026 Project"

# With verbose logging
Copy-M365PPlan -SourceGroupId "abc-123" -SourcePlanId "plan-456" `
               -DestinationGroupId "xyz-789" -Verbose
```

---

### 2. Export-M365PPlan

Exports a complete Planner plan to JSON or XML format for backup, documentation, or migration purposes.

**Syntax:**
```powershell
Export-M365PPlan -PlanId <String> -OutputPath <String> [-Format <String>] [-IncludeCompleted] [-Force]
```

**Examples:**
```powershell
# Export to JSON (default)
Export-M365PPlan -PlanId "plan-123" -OutputPath ".\backup.json"

# Export to XML format
Export-M365PPlan -PlanId "plan-123" -OutputPath ".\backup.xml" -Format XML

# Include completed tasks
Export-M365PPlan -PlanId "plan-123" -OutputPath ".\backup.json" -IncludeCompleted

# Overwrite existing file
Export-M365PPlan -PlanId "plan-123" -OutputPath ".\backup.json" -Force

# Export all plans from a group
Get-MgGroupPlannerPlan -GroupId "group-123" | ForEach-Object {
    Export-M365PPlan -PlanId $_.Id -OutputPath ".\exports\$($_.Title).json"
}
```

---

### 3. Import-M365PPlan

Imports a previously exported Planner plan from JSON or XML file into a Microsoft 365 group.

**Syntax:**
```powershell
Import-M365PPlan -InputPath <String> -GroupId <String> [-PlanTitle <String>] [-SkipAssignments] [-SkipDates]
```

**Examples:**
```powershell
# Basic import
Import-M365PPlan -InputPath ".\backup.json" -GroupId "group-789"

# Import with custom title
Import-M365PPlan -InputPath ".\backup.json" -GroupId "group-789" -PlanTitle "Restored Plan 2026"

# Import structure only (no assignments or dates)
Import-M365PPlan -InputPath ".\backup.json" -GroupId "group-789" -SkipAssignments -SkipDates

# Import from XML
Import-M365PPlan -InputPath ".\backup.xml" -GroupId "group-789"

# Cross-tenant migration
Export-M365PPlan -PlanId "plan-123" -OutputPath ".\migration.json"
Import-M365PPlan -InputPath ".\migration.json" -GroupId "new-group-456" -SkipAssignments
```

---

### 4. Import-M365PTasksFromCsv

Imports tasks in bulk from a CSV file.

**Required CSV Format:**
```csv
Title,BucketName,StartDate,DueDate,AssignedUser
"Setup development environment","Sprint 1","2026-02-01","2026-02-05","developer@contoso.com"
"Code review","Sprint 1","2026-02-06","2026-02-10","reviewer@contoso.com"
"Documentation","Sprint 2","2026-02-11","2026-02-15",""
```

**Syntax:**
```powershell
Import-M365PTasksFromCsv -PlanId <String> -CsvPath <String> -GroupId <String>
```

**Examples:**
```powershell
# Basic import
Import-M365PTasksFromCsv -PlanId "plan-123" -CsvPath "C:\tasks.csv" -GroupId "group-456"

# With detailed logging
Import-M365PTasksFromCsv -PlanId "plan-123" -CsvPath "C:\tasks.csv" `
                         -GroupId "group-456" -Verbose

# View import summary
$result = Import-M365PTasksFromCsv -PlanId "plan-123" -CsvPath "C:\tasks.csv" -GroupId "group-456"
$result | Format-Table
```

---

### 5. Get-M365PUserWorkload

Generates a workload report showing pending tasks per user.

**Syntax:**
```powershell
Get-M365PUserWorkload [-GroupId <String>] [-PlanId <String>] [-IncludeCompletedTasks] [-Top <Int>]
```

**Examples:**
```powershell
# Report for all accessible plans
Get-M365PUserWorkload

# Report for a specific group
Get-M365PUserWorkload -GroupId "group-123"

# Report for a specific plan
Get-M365PUserWorkload -PlanId "plan-456"

# Include completed tasks
Get-M365PUserWorkload -IncludeCompletedTasks

# Limit analysis to first 10 plans
Get-M365PUserWorkload -Top 10

# Sort by workload and export
Get-M365PUserWorkload | Sort-Object TotalTasks -Descending | Export-Csv "workload-report.csv"

# Find overloaded users
Get-M365PUserWorkload | Where-Object { $_.TotalTasks -gt 20 } | Format-Table
```

---

### 6. Update-M365PTaskSmart

Updates tasks with automatic ETag handling and retry logic for concurrency conflicts.

**Syntax:**
```powershell
Update-M365PTaskSmart -TaskId <String> [-Title <String>] [-BucketId <String>] 
                      [-PercentComplete <Int>] [-StartDateTime <DateTime>] 
                      [-DueDateTime <DateTime>] [-Priority <Int>] [-MaxRetries <Int>]
```

**Examples:**
```powershell
# Update title
Update-M365PTaskSmart -TaskId "task-123" -Title "New Task Title"

# Mark task as complete
Update-M365PTaskSmart -TaskId "task-123" -PercentComplete 100

# Update multiple properties
Update-M365PTaskSmart -TaskId "task-123" -PercentComplete 50 -Priority 3 `
                      -DueDateTime "2026-03-15"

# Update with more retries for concurrent environments
Update-M365PTaskSmart -TaskId "task-123" -Title "Updated Title" -MaxRetries 3

# Pipeline usage: Mark all review tasks as complete
Get-MgPlannerPlanTask -PlannerPlanId "plan-123" -All | 
    Where-Object { $_.Title -like "*Review*" } | 
    ForEach-Object { Update-M365PTaskSmart -TaskId $_.Id -PercentComplete 100 }

# WhatIf support
Update-M365PTaskSmart -TaskId "task-123" -PercentComplete 100 -WhatIf
```

## 🔧 Advanced Technical Features

### Concurrency Control with ETags

All update functions automatically implement:

1. **Pre-fetch of ETag**: Retrieves the current state of the object before updating
2. **Automatic validation**: ETag is passed to the `-IfMatch` parameter of Graph API
3. **Retry Logic**: Automatic handling of 412 (Precondition Failed) errors
4. **Exponential Backoff**: Progressive wait between retries

**Internal example:**
```powershell
# The module does this automatically for you:
$task = Get-MgPlannerTask -TaskId $TaskId
$etag = $task.AdditionalProperties['@odata.etag']

try {
    Update-MgPlannerTask -TaskId $TaskId -Title "New Title" -IfMatch $etag
}
catch [Microsoft.Graph.PowerShell.Runtime.RestException] {
    if ($_.Exception.Response.StatusCode -eq 412) {
        # Retry logic automatically triggered
    }
}
```

### Verbose Logging

All functions support `-Verbose` for complete traceability:

```powershell
Update-M365PTaskSmart -TaskId "task-123" -Title "Test" -Verbose

# Output:
# VERBOSE: Starting Update-M365PTaskSmart
# VERBOSE: Processing task: task-123
# VERBOSE: Update parameters: Title
# VERBOSE: Update attempt 1 of 2
# VERBOSE: Attempt 1 : Retrieving current task state for ETag...
# VERBOSE: Current ETag: W/"JzEtVGFzayAgQEBAQEBAQEBAQEBAQEBAWCc="
# VERBOSE: Executing update operation...
# VERBOSE: Task updated successfully
```

## 📊 Use Cases

### Case 1: Project Migration Between Teams

```powershell
# Clone plan from one team to another
$newPlan = Copy-M365PPlan -SourceGroupId "team-dev" -SourcePlanId "sprint-1" `
                          -DestinationGroupId "team-qa" -NewPlanTitle "QA Sprint 1"

Write-Host "Plan migrated with ID: $($newPlan.Id)"
```

### Case 2: Bulk Task Onboarding

```powershell
# Prepare CSV with onboarding tasks
$csvContent = @"
Title,BucketName,StartDate,DueDate,AssignedUser
"Complete HR paperwork","Week 1","2026-02-03","2026-02-07","newhire@contoso.com"
"Setup workstation","Week 1","2026-02-03","2026-02-07","it@contoso.com"
"Security training","Week 2","2026-02-10","2026-02-14","newhire@contoso.com"
"Meet the team","Week 2","2026-02-10","2026-02-14","manager@contoso.com"
"@

$csvContent | Out-File "onboarding.csv"

# Import tasks
Import-M365PTasksFromCsv -PlanId "onboarding-plan" -CsvPath "onboarding.csv" `
                         -GroupId "hr-team" -Verbose
```

### Case 3: Workload Audit

```powershell
# Generate department workload report
$report = Get-M365PUserWorkload -GroupId "engineering-dept"

# Find overloaded users
$overloaded = $report | Where-Object { $_.TotalTasks -gt 15 }

# Export for review
$report | Export-Csv "workload-audit-$(Get-Date -Format 'yyyyMMdd').csv" -NoTypeInformation

# Send alert if overload detected
if ($overloaded) {
    Write-Warning "⚠️ $($overloaded.Count) overloaded users detected"
    $overloaded | Format-Table DisplayName, Email, TotalTasks, PlansCount
}
```

### Case 4: Bulk Update with Pipeline

```powershell
# Extend due date for all incomplete tasks in a plan
Get-MgPlannerPlanTask -PlannerPlanId "plan-123" -All | 
    Where-Object { $_.PercentComplete -lt 100 -and $_.DueDateTime } |
    ForEach-Object {
        $newDueDate = ([DateTime]$_.DueDateTime).AddDays(7)
        Update-M365PTaskSmart -TaskId $_.Id -DueDateTime $newDueDate -Verbose
    }
```

## 🛡️ Error Handling

The module implements robust error handling:

```powershell
# Functions return status objects
$result = Update-M365PTaskSmart -TaskId "task-123" -Title "Test"

if ($result.Status -eq 'Failed') {
    Write-Error "Update failed: $($result.Error)"
}
else {
    Write-Host "✅ Updated successfully in $($result.Attempts) attempt(s)"
}
```

## 📝 Important Notes

1. **Permissions**: Ensure you have the correct permissions before using the module
2. **API Limits**: Microsoft Graph has throttling limits. Use `-Verbose` to monitor calls
3. **ETags**: ETags change with each modification. Do not reuse old ETags
4. **Pipeline Performance**: For bulk operations, consider using `-Top` to limit results

## 🤝 Contributing

This is an MVP module. Areas for future improvement:

- Support for copying assignments and checklists in `Copy-M365PPlan`
- Bulk deletion functions with ETag handling
- Export plans to CSV
- Microsoft Teams integration for notifications
- Task dependency management

## 📄 License

© 2026 Sergio Cánovas Cardona. Licensed under the MIT License.

## 🔗 References

- [Microsoft Graph Planner API](https://learn.microsoft.com/graph/api/resources/planner-overview)
- [Microsoft.Graph.Planner PowerShell Module](https://learn.microsoft.com/powershell/module/microsoft.graph.planner/)
- [ETag and Concurrency Control](https://learn.microsoft.com/graph/api/resources/planner-order-hint-format)

---

**Need help?** Open an issue or check the built-in help:

```powershell
Get-Help Copy-M365PPlan -Full
Get-Help Export-M365PPlan -Full
Get-Help Import-M365PPlan -Full
Get-Help Import-M365PTasksFromCsv -Examples
Get-Help Get-M365PUserWorkload -Detailed
Get-Help Update-M365PTaskSmart -Full
```
