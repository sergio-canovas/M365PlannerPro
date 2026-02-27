# Contributing to M365PlannerPro

First off, thank you for considering contributing to M365PlannerPro! It's people like you that make M365PlannerPro such a great tool.

## Table of Contents

- [Code of Conduct](#code-of-conduct)
- [How Can I Contribute?](#how-can-i-contribute)
- [Development Setup](#development-setup)
- [Coding Guidelines](#coding-guidelines)
- [Pull Request Process](#pull-request-process)

## Code of Conduct

This project and everyone participating in it is governed by respect and professionalism. By participating, you are expected to uphold this code.

## How Can I Contribute?

### Reporting Bugs

Before creating bug reports, please check existing issues as you might find out that you don't need to create one. When you are creating a bug report, please include as many details as possible:

- **Use a clear and descriptive title**
- **Describe the exact steps to reproduce the problem**
- **Provide specific examples**
- **Describe the behavior you observed and what you expected**
- **Include PowerShell version and module version**

### Suggesting Enhancements

Enhancement suggestions are tracked as GitHub issues. When creating an enhancement suggestion, please include:

- **Use a clear and descriptive title**
- **Provide a detailed description of the suggested enhancement**
- **Explain why this enhancement would be useful**
- **List any examples of where this enhancement exists elsewhere**

### Pull Requests

- Fill in the required template
- Follow the PowerShell coding conventions
- Include appropriate test coverage
- Update documentation as needed
- End all files with a newline

## Development Setup

1. **Clone the repository**
   ```powershell
   git clone https://github.com/sergio-canovas/M365PlannerPro.git
   cd M365PlannerPro
   ```

2. **Install dependencies**
   ```powershell
   Install-Module Microsoft.Graph.Planner -Scope CurrentUser
   Install-Module Pester -Scope CurrentUser -Force
   ```

3. **Import the module**
   ```powershell
   Import-Module .\M365PlannerPro\M365PlannerPro.psd1 -Force
   ```

4. **Run tests**
   ```powershell
   Invoke-Pester .\M365PlannerPro\Tests.ps1 -Output Detailed
   ```

## Coding Guidelines

### PowerShell Style Guide

- **Use approved verbs**: Get, Set, New, Remove, Update, etc.
- **Follow Verb-Noun naming**: `Get-M365PUserWorkload`, not `GetUserWorkload`
- **Use PascalCase for parameters**: `-SourceGroupId`, not `-sourcegroupid`
- **Include Comment-Based Help**: Every function must have `.SYNOPSIS`, `.DESCRIPTION`, `.PARAMETER`, `.EXAMPLE`, `.NOTES`
- **Use Write-Verbose**: For traceability of operations
- **Implement proper error handling**: Use try/catch blocks
- **Support pipeline input**: Where applicable, use `ValueFromPipeline`
- **Support WhatIf**: For operations that modify data

### Code Example

```powershell
function Get-M365PSomething {
    <#
    .SYNOPSIS
        Brief description of what the function does.

    .DESCRIPTION
        Detailed description of the function.

    .PARAMETER Name
        Description of the parameter.

    .EXAMPLE
        Get-M365PSomething -Name "Example"
        
        Description of what this example does.

    .NOTES
        Additional information about the function.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    begin {
        Write-Verbose "Starting Get-M365PSomething"
    }

    process {
        try {
            # Implementation here
            Write-Verbose "Processing: $Name"
        }
        catch {
            Write-Error "Failed to process: $_"
            throw
        }
    }

    end {
        Write-Verbose "Get-M365PSomething completed"
    }
}
```

### Testing

- Write Pester tests for all new functions
- Ensure existing tests pass before submitting PR
- Aim for good test coverage
- Include both unit tests and integration tests (when applicable)

### Documentation

- Update README.md if adding new features
- Update CHANGELOG.md following Keep a Changelog format
- Add examples to the Examples.ps1 file
- Update function help with relevant examples

## Pull Request Process

1. **Fork the repository** and create your branch from `main`
   ```powershell
   git checkout -b feature/amazing-feature
   ```

2. **Make your changes** following the coding guidelines

3. **Test your changes**
   ```powershell
   Invoke-Pester .\M365PlannerPro\Tests.ps1 -Output Detailed
   ```

4. **Update documentation**
   - Update README.md if needed
   - Add entry to CHANGELOG.md
   - Update function help

5. **Commit your changes**
   ```powershell
   git add .
   git commit -m "Add amazing feature"
   ```

6. **Push to your fork**
   ```powershell
   git push origin feature/amazing-feature
   ```

7. **Open a Pull Request** with a clear title and description

### Pull Request Checklist

- [ ] Code follows PowerShell best practices
- [ ] All tests pass
- [ ] New tests added for new functionality
- [ ] Documentation updated
- [ ] CHANGELOG.md updated
- [ ] No hardcoded paths or credentials
- [ ] Comment-Based Help is complete
- [ ] Examples provided

## Questions?

Feel free to open an issue with your question. We're here to help!

## License

By contributing, you agree that your contributions will be licensed under the same license as the project.

---

Thank you for contributing to M365PlannerPro! 🎉
