# Code Style and Conventions

## Language and Framework
- **C# with .NET Framework 4.7.2**
- **Windows Forms application**

## Naming Conventions
Based on the existing code analysis:

### Classes
- **PascalCase**: `Form1`, `Program`
- Internal static classes for entry points: `internal static class Program`

### Methods
- **PascalCase**: `ReadPatientIdFromCsv`, `ProcessExcelFile`, `GenerateFileName`
- Event handlers follow pattern: `[controlName]_[eventName]` (e.g., `btnProcess_Click`)

### Constants
- **UPPER_SNAKE_CASE**: `CSV_PATH`, `EXCEL_SOURCE_PATH`, `OUTPUT_DIR`, `DOCUMENT_NUMBER`
- Declared as `private const string`

### Variables
- **camelCase** for local variables (inferred from standard C# conventions)
- Hungarian notation not used

## Code Structure
- **Single responsibility**: Each method has a clear, specific purpose
- **Error handling**: Comprehensive try-catch blocks for file operations and COM interop
- **Resource cleanup**: Proper disposal of Excel COM objects to prevent memory leaks

## Comments and Documentation
- **XML documentation comments**: Used for main entry points
- **Japanese comments**: Some comments in Japanese (業務固有の内容)
- **Inline comments**: Used to explain complex business logic

## File Organization
- **Partial classes**: Form1.Designer.cs for auto-generated UI code
- **Separation of concerns**: Business logic in Form1.cs, UI layout in Designer file
- **Standard .NET project structure**: Properties folder for assembly info and resources

## Windows Forms Patterns
- **Event-driven**: Button click handlers for user interactions  
- **Status updates**: UpdateStatus method for UI feedback
- **Modal dialogs**: MessageBox for error reporting and user communication

## COM Interop Best Practices
- **Explicit cleanup**: Marshal.ReleaseComObject for Excel objects
- **Exception handling**: Specific handling for Excel COM exceptions
- **Resource management**: Proper disposal of Excel application, workbooks, and worksheets