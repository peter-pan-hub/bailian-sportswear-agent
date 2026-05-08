---
name: "programming"
description: "Provides Python environment setup, dependency management, and code quality assurance. Invoke when coding, installing packages, or writing Python scripts in this project."
---

# Programming

This skill provides comprehensive guidance for Python programming in this project, including environment configuration, dependency management, and code quality assurance.

## When to Invoke

Invoke this skill when:
- Setting up or activating the Python development environment
- Installing or managing Python packages and dependencies
- Writing, testing, or reviewing Python code
- Running Python scripts that require specific environment configuration
- Ensuring code quality through self-inspection

## Core Features

### 1. Python Environment Configuration

#### Anaconda Setup
- **Anaconda Path**: `C:\Users\panze\anaconda3`
- **Python Version**: 3.13.5
- **Activation**: Add the following paths to the front of PATH:
  - `C:\Users\panze\anaconda3`
  - `C:\Users\panze\anaconda3\Scripts`
  - `C:\Users\panze\anaconda3\Library\bin`

#### Activation Command
```powershell
$env:PATH = 'C:\Users\panze\anaconda3;C:\Users\panze\anaconda3\Scripts;C:\Users\panze\anaconda3\Library\bin;' + $env:PATH
```

#### Verification
- `python --version` should show `Python 3.13.5`
- `conda --version` should show `conda 25.5.1`

#### Important Note
- **Activate the environment before every command execution**, as the Trae terminal does not persist environment variables
- Combine activation with the actual command:
  ```powershell
  $env:PATH = 'C:\Users\panze\anaconda3;C:\Users\panze\anaconda3\Scripts;C:\Users\panze\anaconda3\Library\bin;' + $env:PATH; python your_script.py
  ```

### 2. Automatic Dependency Management

#### Principles
- **Auto-detect dependencies**: Check for required components before execution
- **Silent installation**: Install necessary components without asking the user
- **Error handling**: Provide alternative solutions when installation fails
- **Environment compatibility**: Ensure installed components are compatible

#### Installation Priority
1. **Core dependencies**: Python packages, system tools, etc.
2. **Task-specific**: Professional tools needed for specific tasks
3. **Optional enhancements**: Auxiliary tools for efficiency

#### Installation Command Template
```powershell
# Basic Python package installation
$env:PATH = 'C:\Users\panze\anaconda3;C:\Users\panze\anaconda3\Scripts;C:\Users\panze\anaconda3\Library\bin;' + $env:PATH; pip install package_name

# System tools: auto-detect and install missing tools
# Environment config: auto-configure necessary environment variables and paths
```

### 3. Code Quality Assurance

#### Mandatory Self-Inspection
- **Inspect after every code change**: Ensure code has no issues
- **Confirm code runs correctly**: Only deliver code after successful testing
- **Never skip self-inspection**: This is a mandatory step

#### Self-Inspection Steps
1. **Syntax check**: Ensure correct syntax, no syntax errors
2. **Logic check**: Verify logic is correct and meets requirements
3. **Dependency check**: Confirm all dependencies are properly installed and imported
4. **Run test**: Execute code to ensure it runs successfully
5. **Error handling**: Check for appropriate error handling mechanisms
6. **Edge case testing**: Test boundary conditions and exceptional scenarios

#### Verification Criteria
- ✅ Code compiles/builds successfully
- ✅ Code runs successfully
- ✅ No runtime errors or exceptions
- ✅ Output matches expectations
- ✅ No warnings (unless ignorable)
- ✅ Code follows project standards and style

#### Prohibited Actions
- ❌ Delivering code without self-inspection
- ❌ Only performing syntax check without running code
- ❌ Ignoring errors or warnings
- ❌ Assuming code works without actual testing

#### Inspection Tools and Methods
- Run tests using the project's test framework
- Execute build commands (`python setup.py`, etc.)
- Run code and check output
- Use linting tools (Pylint, etc.)
- Check console for error messages
