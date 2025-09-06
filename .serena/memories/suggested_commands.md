# Suggested Commands for EatingBehaviorDiagram Project

## Build Commands
```cmd
# Build the solution (Debug configuration)
msbuild EatingBehaviorDiagram.sln /p:Configuration=Debug

# Build the solution (Release configuration)  
msbuild EatingBehaviorDiagram.sln /p:Configuration=Release

# Alternative: Use Visual Studio Developer Command Prompt
msbuild EatingBehaviorDiagram.sln
```

## Run Commands
```cmd
# Run the debug build
bin\Debug\EatingBehaviorDiagram.exe

# Run the release build
bin\Release\EatingBehaviorDiagram.exe
```

## Development Commands
```cmd
# List directory contents
dir

# List subdirectory contents
dir [directory_name]

# View file contents
type [filename]

# Search for text in files
findstr /s /i "search_term" *.cs

# Git commands (standard)
git status
git add .
git commit -m "message"
git push
git pull
```

## Windows-Specific Utilities
```cmd
# PowerShell commands
powershell -Command "command_here"

# Copy files/directories
copy source destination
xcopy source destination /E /I

# Move files/directories
move source destination

# Create directory
mkdir directory_name

# Remove directory
rmdir /s directory_name
```

## Project-Specific Paths
- Source template: `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm`
- Patient data: `C:\InnoKarte\pat.csv`
- Output directory: `C:\Shinseikai\EatingBehaviorDiagram\temp`