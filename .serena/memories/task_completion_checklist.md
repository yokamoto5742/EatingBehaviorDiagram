# Task Completion Checklist

## When a development task is completed, perform these steps:

### 1. Build Verification
```cmd
# Always build the solution to check for compilation errors
msbuild EatingBehaviorDiagram.sln /p:Configuration=Debug

# For release builds
msbuild EatingBehaviorDiagram.sln /p:Configuration=Release
```

### 2. No Automated Testing Framework
- **No unit tests** are currently present in the project
- **Manual testing** is required by running the application
- Test the main workflow: CSV reading → Excel processing → file generation

### 3. Code Quality Checks
- **No linting tools** configured (no StyleCop, FxCop, or similar)
- **No formatting tools** configured  
- **Manual code review** against established conventions
- Ensure proper COM object cleanup for Excel interop

### 4. Manual Testing Steps
```cmd
# Run the application
bin\Debug\EatingBehaviorDiagram.exe
```

Test scenarios:
1. Valid CSV file exists at `C:\InnoKarte\pat.csv`
2. Excel template exists at source path
3. Output directory is writable
4. Various department codes and doctor IDs
5. Error handling for missing files

### 5. File and Resource Verification
- Ensure Excel COM objects are properly released
- Check that output directory is created if missing
- Verify file naming convention follows pattern
- Test with Japanese characters in file paths

### 6. Deployment Preparation
- Ensure target machine has Excel installed (required for COM interop)
- Verify .NET Framework 4.7.2 availability on target systems
- Check that required directories and template files exist

### 7. Documentation Updates
- Update CLAUDE.md if new commands or processes are added
- Document any new constants or configuration paths
- Update PROGRESS.md or CHANGELOG.md if present