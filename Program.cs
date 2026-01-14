using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using AccessDatabaseAnalyzer;

class Program
{
  static int Main(string[] args)
  {
    try
    {
      // Parse command-line arguments
      var options = ParseArguments(args);

      if (options == null || options.ContainsKey("help"))
      {
        PrintUsage();
        return 0;
      }

      // Get required arguments
      if (!options.ContainsKey("db"))
      {
        Console.WriteLine("Error: Database path is required (-db <path>)");
        PrintUsage();
        return 1;
      }

      string databasePath = options["db"];
      string outputPath = options.ContainsKey("o") ? options["o"] : "database_documentation.html";
      string format = options.ContainsKey("format") ? options["format"].ToLower() : "html";
      bool verbose = options.ContainsKey("v");

      // Validate inputs
      if (!File.Exists(databasePath))
      {
        Console.WriteLine($"Error: Database file not found: {databasePath}");
        return 1;
      }

      string ext = Path.GetExtension(databasePath).ToLower();
      if (ext != ".mdb" && ext != ".accdb")
      {
        Console.WriteLine("Error: File must be an Access database (.mdb or .accdb)");
        return 1;
      }

      if (format != "docx" && format != "html")
      {
        Console.WriteLine("Error: Format must be 'docx' or 'html'");
        return 1;
      }

      Console.WriteLine("╔════════════════════════════════════════════════════════════╗");
      Console.WriteLine("║       Access Database Analyzer - C# Edition                  ║");
      Console.WriteLine("╚════════════════════════════════════════════════════════════╝");
      Console.WriteLine();
      Console.WriteLine($"Analyzing Access Database: {Path.GetFileName(databasePath)}");
      Console.WriteLine("─".PadRight(60, '─'));
      Console.WriteLine();

      // Analyze database
      Console.WriteLine("Extracting database components...");
      using (var analyzer = new AccessAnalyzer(databasePath, verbose))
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

        if (format == "docx")
        {
          generator.GenerateDocx(outputPath);
        }
        else
        {
          generator.GenerateHtml(outputPath);
        }

        Console.WriteLine();
        Console.WriteLine("✓ Documentation generated successfully!");
        Console.WriteLine($"  Output file: {outputPath}");
        
        if (File.Exists(outputPath))
        {
          Console.WriteLine($"  File size: {new FileInfo(outputPath).Length:N0} bytes");
        }
        
        Console.WriteLine();
      }

      return 0;
    }
    catch (Exception ex)
    {
      Console.WriteLine();
      Console.WriteLine($"✗ Error: {ex.Message}");

      if (args.Contains("-v") || args.Contains("--verbose"))
      {
        Console.WriteLine();
        Console.WriteLine("Stack Trace:");
        Console.WriteLine(ex.StackTrace);
      }

      return 1;
    }
  }

  static Dictionary<string, string> ParseArguments(string[] args)
  {
    var options = new Dictionary<string, string>();

    for (int i = 0; i < args.Length; i++)
    {
      string arg = args[i];

      if (arg == "-h" || arg == "--help")
      {
        options["help"] = "true";
      }
      else if (arg == "-db" || arg == "--database")
      {
        if (i + 1 < args.Length)
          options["db"] = args[++i];
      }
      else if (arg == "-o" || arg == "--output")
      {
        if (i + 1 < args.Length)
          options["o"] = args[++i];
      }
      else if (arg == "-format" || arg == "--format")
      {
        if (i + 1 < args.Length)
          options["format"] = args[++i];
      }
      else if (arg == "-v" || arg == "--verbose")
      {
        options["v"] = "true";
      }
    }

    return options;
  }

  static void PrintUsage()
  {
    Console.WriteLine("Usage: AccessDatabaseAnalyzer [options]");
    Console.WriteLine();
    Console.WriteLine("Options:");
    Console.WriteLine("  -db, --database <path>    Path to Access database (.mdb or .accdb) [REQUIRED]");
    Console.WriteLine("  -o, --output <path>       Output file path (default: database_documentation.html)");
    Console.WriteLine("  -format <format>          Output format: docx or html (default: html)");
    Console.WriteLine("  -v, --verbose             Enable verbose output");
    Console.WriteLine("  -h, --help                Show this help message");
    Console.WriteLine();
    Console.WriteLine("Examples:");
    Console.WriteLine("  AccessDatabaseAnalyzer -db mydb.accdb");
    Console.WriteLine("  AccessDatabaseAnalyzer -db mydb.mdb -o report.html -format html -v");
  }
}
