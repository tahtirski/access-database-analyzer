using System;
using System.CommandLine;
using System.CommandLine.Invocation;
using System.IO;
using AccessDatabaseAnalyzer;

var dbOption = new Option<string>(
    new[] { "-db", "--database" },
    "Path to the Access database file (.mdb or .accdb)")
{ IsRequired = true };

var outputOption = new Option<string>(
    new[] { "-o", "--output" },
    () => "database_documentation.docx",
    "Output document file path");

var formatOption = new Option<string>(
    new[] { "-format", "--format" },
    () => "docx",
    "Output format (docx or html)");

var verboseOption = new Option<bool>(
    new[] { "-v", "--verbose" },
    "Enable verbose output");

var rootCommand = new RootCommand("Access Database Analyzer - Extract and document Access database components")
{
    dbOption,
    outputOption,
    formatOption,
    verboseOption
};

rootCommand.SetHandler((database, output, format, verbose) =>
{
  try
  {
    // Validate inputs
    if (!File.Exists(database))
    {
      Console.WriteLine($"Error: Database file not found: {database}");
      Environment.Exit(1);
    }

    var ext = Path.GetExtension(database).ToLower();
    if (ext is not ".mdb" and not ".accdb")
    {
      Console.WriteLine("Error: File must be an Access database (.mdb or .accdb)");
      Environment.Exit(1);
    }

    if (!format.Equals("docx", StringComparison.OrdinalIgnoreCase) &&
        !format.Equals("html", StringComparison.OrdinalIgnoreCase))
    {
      Console.WriteLine("Error: Format must be 'docx' or 'html'");
      Environment.Exit(1);
    }

    Console.WriteLine("╔════════════════════════════════════════════════════════════╗");
    Console.WriteLine("║       Access Database Analyzer - C# Edition                  ║");
    Console.WriteLine("╚════════════════════════════════════════════════════════════╝");
    Console.WriteLine();
    Console.WriteLine($"Analyzing Access Database: {Path.GetFileName(database)}");
    Console.WriteLine("─".PadRight(60, '─'));
    Console.WriteLine();

    // Analyze database
    Console.WriteLine("Extracting database components...");
    using (var analyzer = new AccessAnalyzer(database, verbose))
    {
      var analysis = analyzer.Analyze();

      if (verbose)
      {
        Console.WriteLine();
        Console.WriteLine("Analysis Results Summary:");
        Console.WriteLine($"  Tables:         {analysis.Tables.Count}");
        Console.WriteLine($"  Queries:        {analysis.Queries.Count}");
        Console.WriteLine($"  Forms:          {analysis.Forms.Count}");
        Console.WriteLine($"  Reports:        {analysis.Reports.Count}");
        Console.WriteLine($"  VBA Modules:    {analysis.Modules.Count}");
        Console.WriteLine($"  Relationships:  {analysis.Relationships.Count}");
        Console.WriteLine($"  Total Rows:     {analysis.TotalTableRows:N0}");
      }

      // Generate documentation
      Console.WriteLine();
      Console.WriteLine($"Generating {format.ToUpper()} documentation...");
      var generator = new DocumentGenerator(analysis);

      if (format.Equals("docx", StringComparison.OrdinalIgnoreCase))
      {
        generator.GenerateDocx(output);
      }
      else
      {
        generator.GenerateHtml(output);
      }

      Console.WriteLine();
      Console.WriteLine("✓ Documentation generated successfully!");
      Console.WriteLine($"  Output file: {output}");
      Console.WriteLine($"  File size: {new FileInfo(output).Length:N0} bytes");
      Console.WriteLine();
    }
  }
  catch (Exception ex)
  {
    Console.WriteLine();
    Console.WriteLine($"✗ Error: {ex.Message}");

    if (verbose)
    {
      Console.WriteLine();
      Console.WriteLine("Stack Trace:");
      Console.WriteLine(ex.StackTrace);
    }

    Environment.Exit(1);
  }
},
dbOption, outputOption, formatOption, verboseOption);

return await rootCommand.InvokeAsync(args);
