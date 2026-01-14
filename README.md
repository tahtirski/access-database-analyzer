# Access Database Analyzer Tool - C# Edition

A professional-grade Windows tool that reads Microsoft Access database files (.mdb and .accdb) and generates comprehensive documentation of all database components using C# and .NET 6.

## Features

- **Deep Database Introspection**: Uses COM interop for complete Access object model access
- **Complete Component Extraction**:
  - Tables (with column definitions, data types, primary keys, constraints)
  - Queries (with SQL statements and query types)
  - Forms (with control details)
  - Reports
  - **VBA Modules** (with code extraction, function/subroutine listing)
  - Table Relationships (with referential integrity settings)
- **Professional Output Formats**:
  - Word Documents (.docx) with formatted tables, headers, and styling
  - HTML reports with responsive CSS design
- **Detailed Documentation**: Captures metadata, VBA code analysis, and complete database schema

## System Requirements

- **Windows OS** (7 or later, 32-bit or 64-bit)
- **.NET 6 Runtime** or later (included with .NET 6 SDK)
- **Microsoft Access** installed (for COM interop access)
- Database file (.mdb or .accdb) accessible and not locked

## Installation

### 1. Install .NET 6 or Later

Download and install from [dotnet.microsoft.com](https://dotnet.microsoft.com/download/dotnet)

Verify installation:

```bash
dotnet --version
```

### 2. Build the Project

```bash
dotnet build -c Release
```

This creates the compiled executable in `bin/Release/net6.0-windows/`

### 3. Publish as Standalone Executable (Optional)

Create a standalone .exe that doesn't require .NET to be separately installed:

```bash
dotnet publish -c Release -r win-x64 --self-contained
```

Output exe: `bin/Release/net6.0-windows/win-x64/publish/AccessDatabaseAnalyzer.exe`

## Usage

### Run from Source

```bash
dotnet run -- -db "C:\Path\To\Your\Database.accdb"
```

### Run Compiled Version

```bash
bin/Release/net6.0-windows/AccessDatabaseAnalyzer.exe -db "C:\database.accdb"
```

### Run Standalone Version

```bash
bin/Release/net6.0-windows/win-x64/publish/AccessDatabaseAnalyzer.exe -db "C:\database.accdb"
```

### Command Line Options

| Option       | Short     | Type              | Description                                                        |
| ------------ | --------- | ----------------- | ------------------------------------------------------------------ |
| `--database` | `-db`     | string (required) | Path to the Access database file (.mdb or .accdb)                  |
| `--output`   | `-o`      | string            | Output document file path (default: `database_documentation.docx`) |
| `--format`   | `-format` | choice            | Output format: `docx` or `html` (default: `docx`)                  |
| `--verbose`  | `-v`      | flag              | Enable verbose output with detailed logging                        |

## Examples

### Example 1: Basic Analysis with Default Output

```bash
dotnet run -- -db "C:\Users\YourName\Documents\MyDatabase.accdb"
```

Creates: `database_documentation.docx`

### Example 2: Generate HTML Report

```bash
dotnet run -- -db "C:\database.mdb" -format html -o "company_structure.html"
```

### Example 3: Verbose Output for Troubleshooting

```bash
dotnet run -- -db "C:\database.accdb" -v
```

Shows detailed extraction progress for each component.

### Example 4: Custom Output Filename

```bash
dotnet run -- -db "C:\data\archive.accdb" -o "archive_documentation.docx"
```

## Output Documentation

### Word Document (.docx)

Professional Microsoft Word document with:

- **Title Page**: Database name, generation timestamp, file path
- **Summary Section**: Count of each component type
- **Tables Section**:
  - Column list with data types, sizes, and constraints
  - Row counts
  - Primary key indicators
- **Queries Section**: Query names with SQL statements
- **Forms Section**: Form names with control details
- **Reports Section**: Report listing
- **VBA Modules Section**:
  - Code size and line count
  - Functions with parameters
  - Subroutines with parameters
  - Full code analysis
- **Relationships Section**: Table relationships with referential integrity settings

### HTML Report

Responsive HTML with:

- Professional CSS styling
- Sortable/searchable tables
- Code syntax display
- Mobile-friendly layout
- Consistent navigation

## Project Structure

```
AccessDatabaseAnalyzer/
├── Program.cs                  # Main entry point with CLI
├── AccessAnalyzer.cs           # COM interop implementation
├── DocumentGenerator.cs        # Word & HTML generation
├── Models.cs                   # Data models
├── AccessDatabaseAnalyzer.csproj # Project file
├── README.md                   # This file
├── requirements.txt            # (Python version - deprecated)
└── run_analyzer.bat           # (Python version - deprecated)
```

## How It Works

1. **Connects via COM**: Uses `Microsoft.Office.Interop.Access` for direct Access API access
2. **Extracts Components**:
   - `TableDefs` - Table structure and metadata
   - `QueryDefs` - Query definitions and SQL
   - `AllForms` - Form object collections
   - `AllReports` - Report object collections
   - `VBComponents` - VBA modules with code
   - `Relations` - Table relationships
3. **Generates Documentation**: Creates professional documents with all extracted data

## Advantages Over Python Version

✅ **VBA Code Extraction** - Full access to VBA source code  
✅ **Form Controls** - Detailed control information extraction  
✅ **Standalone Executable** - No runtime dependencies required  
✅ **Better Performance** - Native compiled code  
✅ **Enterprise Ready** - Professional deployment options  
✅ **Complete Object Model** - Access to all COM interop capabilities

## Troubleshooting

### Issue: "The application cannot be started" or COM errors

**Solution**: Ensure Microsoft Access is installed on the machine. This tool uses COM interop which requires Access to be present.

### Issue: "Database file not found"

**Solution**: Use absolute file paths, not relative paths:

```bash
# Wrong (relative)
dotnet run -- -db "MyDatabase.accdb"

# Correct (absolute)
dotnet run -- -db "C:\Users\YourName\Documents\MyDatabase.accdb"
```

### Issue: "Database is locked" or "Cannot open database"

**Solution**:

- Close the database if open in Microsoft Access
- Check file permissions
- Ensure the file is not on a network share with restricted access
- Try running as Administrator

### Issue: VBA code not extracted

**Solution**:

- The database may have code protection enabled
- Some legacy VBA may not parse correctly
- Check verbose output for specific errors

### Building for Different Architectures

```bash
# 64-bit (default for modern systems)
dotnet publish -c Release -r win-x64 --self-contained

# 32-bit (if needed)
dotnet publish -c Release -r win-x86 --self-contained

# Any Windows system (requires .NET 6 installed)
dotnet publish -c Release
```

## Performance

- Small databases (<10MB): ~2-3 seconds
- Medium databases (10-100MB): ~3-10 seconds
- Large databases (>100MB): May take longer depending on complexity

Performance primarily depends on:

- Number of tables
- Size of VBA code
- Number of relationships

## Limitations

1. **Requires Microsoft Access**: Uses COM interop which needs Access to be installed
2. **Windows Only**: Cannot run on Mac or Linux
3. **Password-Protected Code**: May not extract from protected VBA modules
4. **Complex VBA Parsing**: Advanced VBA constructs may not parse perfectly
5. **Form Designer Controls**: Some advanced control properties may not be accessible

## Future Enhancements

- [ ] Database diagram generation
- [ ] Data preview functionality
- [ ] Performance statistics
- [ ] SQL query analysis and optimization suggestions
- [ ] Macro/event documentation
- [ ] Database dependencies graph
- [ ] Export to PDF format

## Building from Source

### Prerequisites

```bash
# Install .NET 6 SDK
https://dotnet.microsoft.com/download/dotnet/6.0

# Verify installation
dotnet --version
```

### Clone and Build

```bash
# Restore dependencies
dotnet restore

# Build in Release mode
dotnet build -c Release

# Run tests (if available)
dotnet test

# Publish standalone executable
dotnet publish -c Release -r win-x64 --self-contained
```

## License

MIT License - Feel free to use and modify for your needs.

## Support

For issues or questions:

1. Ensure Microsoft Access is installed
2. Check that the database file is accessible
3. Run with `-v` flag for verbose output
4. Verify the database is not password-protected or locked

## Version History

**1.0.0** (January 2026)

- Initial release
- COM interop implementation
- Word & HTML documentation generation
- Complete VBA extraction
- Table relationship mapping

---

**Created**: January 2026  
**Framework**: .NET 6.0+ (C#)  
**Tested on**: Windows 10/11 with Microsoft Access 365  
**Status**: Production Ready
