# Changelog

All notable changes to the M365PlannerPro project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/).

## [1.1.0] - 2026-01-26

[Full Changelog](https://github.com/sergio-canovas/M365PlannerPro/compare/v1.0.0...v1.1.0)

### ✨ Added

#### New Functions
- **Export-M365PPlan**: Export complete plans to JSON or XML format
  - Support for both JSON and XML output formats
  - Optional inclusion of completed tasks
  - Complete plan structure including buckets, tasks, assignments, and checklist items
  - Export statistics and metadata tracking
  - Force overwrite option for existing files
  - Ideal for backup, documentation, and migration scenarios

- **Import-M365PPlan**: Import plans from JSON or XML files
  - Automatic format detection (JSON/XML)
  - Full plan recreation with buckets and tasks
  - Optional skip for assignments and dates (useful for cross-tenant migration)
  - User lookup and caching for efficient assignment restoration
  - Automatic ETag handling with retry logic
  - Detailed import summary with statistics
  - WhatIf and Confirm support for safe operations

#### Use Cases Enabled
- ✅ Complete plan backup and restore
- ✅ Cross-tenant plan migration
- ✅ Plan templates and cloning
- ✅ Disaster recovery scenarios
- ✅ Plan documentation and archival
- ✅ Compliance and auditing

### 🔧 Technical Improvements
- Enhanced module structure with 6 core functions
- Consistent error handling across export/import operations
- XML serialization/deserialization support
- User caching for improved performance during imports

---

## [1.0.0] - 2026-01-26

[Full Changelog](https://github.com/sergio-canovas/M365PlannerPro/compare/v0.0.0...v1.0.0)

### ✨ Added

#### Core Functions
- **Copy-M365PPlan**: Function to clone complete plans between Microsoft 365 groups
  - Automatic copying of buckets and tasks
  - Preservation of start and due dates
  - Support for custom plan title
  - Complete verbose logging of all operations

- **Import-M365PTasksFromCsv**: Bulk task import from CSV files
  - Automatic CSV format validation
  - Automatic bucket creation if they don't exist
  - Support for user assignment by email
  - Intelligent caching of buckets and users for optimization
  - ISO 8601 date format handling
  - Summary report with import statistics

- **Get-M365PUserWorkload**: Workload report generation
  - Analysis of pending tasks per user
  - Filtering by group, plan, or all accessible plans
  - Support for including completed tasks
  - Configurable plan limit analysis (Top parameter)
  - CSV export for external analysis
  - User details caching for performance

- **Update-M365PTaskSmart**: Safe task updates with ETag control
  - Automatic ETag handling to prevent concurrency conflicts
  - Configurable retry logic for 412 (Precondition Failed) errors
  - Exponential backoff between retries
  - Support for updating multiple properties simultaneously
  - WhatIf and Confirm support
  - Pipeline compatible for bulk operations

#### Technical Features
- ✅ Automatic ETag concurrency control on all updates
- ✅ Retry logic for 412 conflict handling
- ✅ Comprehensive verbose logging for all operations
- ✅ Full PowerShell Pipeline support
- ✅ Detailed Comment-Based Help with examples
- ✅ Parameter validation with PowerShell attributes
- ✅ Robust error handling with descriptive messages

#### Documentation
- 📖 Complete README with usage examples
- 📝 CHANGELOG for version tracking
- 💡 Examples file (Examples.ps1) with real use cases
- 📊 Example CSV (example-tasks.csv) for testing
- 🔧 Configured .gitignore for development

#### Module Structure
- 📁 Standard PowerShell module organization
- 📄 Complete module manifest (.psd1) with metadata
- 🔌 Dynamic function loading from Public folder
- 🎯 Explicit dependency on Microsoft.Graph.Planner

### 🔒 Security
- Microsoft Graph required permissions validation
- Secure credential handling through Microsoft.Graph SDK
- Parameter input validation
- Prevention of injection in Graph commands

### 📊 Performance
- Bucket caching to reduce API calls in imports
- User caching to optimize assignments
- Batch operations where possible
- Efficient use of -All parameter for automatic pagination

### 🐛 Fixes
- N/A (initial version)

### 🗑️ Deprecated
- N/A (initial version)

### 🔥 Removed
- N/A (initial version)

---

## [Unreleased]

### 💭 Planned for Future Versions

#### v1.1.0 - Copy Enhancements
- [ ] Copy user assignments in Copy-M365PPlan
- [ ] Copy task checklists
- [ ] Copy complete task descriptions
- [ ] Copy task attachments
- [ ] Option to preserve or reset task progress

#### v1.2.0 - Deletion Functions
- [ ] Remove-M365PTaskSmart: Safe deletion with ETags
- [ ] Remove-M365PBucketSmart: Bucket deletion with validation
- [ ] Remove-M365PPlanSmart: Complete plan deletion
- [ ] Dry-run option for deletion previews

#### v1.3.0 - Export
- [ ] Export-M365PPlanToCsv: Export complete plan to CSV
- [ ] Export-M365PTasksToJson: Export in JSON format
- [ ] Backup-M365PPlan: Complete plan backup
- [ ] Restore-M365PPlan: Restore from backups

#### v1.4.0 - Integrations
- [ ] Microsoft Teams integration for notifications
- [ ] Webhooks for task events
- [ ] Azure DevOps integration
- [ ] Bidirectional sync with external tools

#### v1.5.0 - Advanced Management
- [ ] Set-M365PTaskDependency: Task dependency management
- [ ] Get-M365PPlanHealth: Plan health analysis
- [ ] Optimize-M365PPlan: Optimization suggestions
- [ ] New-M365PRecurringTask: Recurring task creation

#### v2.0.0 - Architecture
- [ ] Support for asynchronous operations
- [ ] Command pattern implementation for undo/redo
- [ ] Plugin system for extensibility
- [ ] Optional REST API for web integration
- [ ] Optional GUI (WPF/Windows Terminal UI)

---

## Migration Notes

### From No Previous Version (First Installation)
1. Install Microsoft.Graph.Planner: `Install-Module Microsoft.Graph.Planner`
2. Connect to Graph: `Connect-MgGraph -Scopes "Group.Read.All","Tasks.ReadWrite","User.Read.All"`
3. Import module: `Import-Module M365PlannerPro`

---

## Versioning Format

This project uses [Semantic Versioning](https://semver.org/):
- **MAJOR** version: Incompatible API changes
- **MINOR** version: Added functionality in a backwards compatible manner
- **PATCH** version: Backwards compatible bug fixes

---

## Links

- [Repository](TBD)
- [Issues](TBD)
- [Documentation](README.md)
- [Microsoft Graph API](https://learn.microsoft.com/graph/api/resources/planner-overview)
