# Contributing to Access Database Analyzer

Thank you for your interest in contributing to the Access Database Analyzer project!

## Getting Started

1. **Fork the repository** on GitHub
2. **Clone your fork** locally
3. **Create a branch** for your changes (`git checkout -b feature/your-feature`)
4. **Make your changes** and test thoroughly
5. **Commit with clear messages** (`git commit -m "Add feature description"`)
6. **Push to your fork** (`git push origin feature/your-feature`)
7. **Create a Pull Request** with a detailed description

## Development Setup

```bash
# Install .NET 6 SDK
https://dotnet.microsoft.com/download/dotnet/6.0

# Clone and build
git clone <your-fork-url>
cd AccessDBConvertion
dotnet build -c Release
```

## Code Standards

- Use C# naming conventions (PascalCase for classes/methods, camelCase for variables)
- Add XML documentation comments for public classes and methods
- Include unit tests for new features
- Keep methods focused and single-responsibility

## Testing

```bash
# Build and run
dotnet build -c Debug
dotnet run -- -db "path/to/test.accdb" -v
```

## Reporting Issues

When reporting bugs, please include:

- Windows version and .NET version (`dotnet --version`)
- Access database file format (.mdb or .accdb)
- Complete error message and stack trace (use `-v` flag)
- Steps to reproduce the issue

## Feature Requests

Feel free to suggest improvements:

- Database schema visualization
- PDF export support
- Performance optimizations
- Additional metadata extraction

## Code Review

All contributions will be reviewed for:

- Code quality and style
- Test coverage
- Documentation
- Compatibility with Windows/.NET ecosystem

## Questions?

Open an issue on GitHub or check the README for more information.

Thank you for contributing! 🙏
