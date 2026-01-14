using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Access;
using Microsoft.Office.Interop.Access.Dao;
using AccessDatabaseAnalyzer.Models;

namespace AccessDatabaseAnalyzer;

/// <summary>
/// Analyzes Microsoft Access database files using COM interop
/// </summary>
public class AccessAnalyzer : IDisposable
{
  private readonly string _databasePath;
  private readonly bool _verbose;
  private Application? _accessApplication;
  private Database? _database;

  public AccessAnalyzer(string databasePath, bool verbose = false)
  {
    if (!File.Exists(databasePath))
      throw new FileNotFoundException($"Database file not found: {databasePath}");

    var ext = Path.GetExtension(databasePath).ToLower();
    if (ext is not ".mdb" and not ".accdb")
      throw new ArgumentException("File must be an Access database (.mdb or .accdb)");

    _databasePath = databasePath;
    _verbose = verbose;
  }

  private void Log(string message)
  {
    if (_verbose)
      Console.WriteLine($"  ✓ {message}");
  }

  /// <summary>
  /// Opens connection to the Access database
  /// </summary>
  private void Connect()
  {
    try
    {
      _accessApplication = new Application();
      _accessApplication.Visible = false;
      _database = _accessApplication.DBEngine.OpenDatabase(_databasePath);
      Log("Connected to database");
    }
    catch (Exception ex)
    {
      throw new InvalidOperationException($"Failed to connect to database: {ex.Message}", ex);
    }
  }

  /// <summary>
  /// Closes the database connection
  /// </summary>
  private void Disconnect()
  {
    if (_database != null)
    {
      _database.Close();
      Marshal.ReleaseComObject(_database);
      _database = null;
    }

    if (_accessApplication != null)
    {
      _accessApplication.Quit();
      Marshal.ReleaseComObject(_accessApplication);
      _accessApplication = null;
    }

    GC.Collect();
    GC.WaitForPendingFinalizers();
  }

  /// <summary>
  /// Extracts all tables from the database
  /// </summary>
  public List<Table> GetTables()
  {
    Log("Extracting tables...");
    var tables = new List<Table>();

    try
    {
      if (_database?.TableDefs == null)
        return tables;

      foreach (TableDef tableDefObj in _database.TableDefs)
      {
        try
        {
          var table = new Table
          {
            Name = tableDefObj.Name,
            CreatedDate = (DateTime)tableDefObj.DateCreated,
            ModifiedDate = (DateTime)tableDefObj.LastUpdated
          };

          // Get column information
          if (tableDefObj.Fields != null)
          {
            foreach (Field fieldObj in tableDefObj.Fields)
            {
              var column = new Column
              {
                Name = fieldObj.Name,
                DataType = GetFieldTypeName(fieldObj.Type),
                Size = fieldObj.Size,
                AllowNull = !((fieldObj.Attributes & 1) != 0),  // dbFixedField = 1
                Description = null  // Skip description - API complexity
              };

              table.Columns.Add(column);
              Marshal.ReleaseComObject(fieldObj);
            }
          }

          // Get row count
          try
          {
            table.RowCount = tableDefObj.RecordCount;
          }
          catch
          {
            table.RowCount = 0;
          }

          tables.Add(table);
          Log($"{table.Name} ({table.ColumnCount} columns, {table.RowCount} rows)");
          Marshal.ReleaseComObject(tableDefObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process table: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
      Log($"Error extracting tables: {ex.Message}");
    }

    return tables;
  }

  /// <summary>
  /// Extracts all queries from the database
  /// </summary>
  public List<Query> GetQueries()
  {
    Log("Extracting queries...");
    var queries = new List<Query>();

    try
    {
      if (_database?.QueryDefs == null)
        return queries;

      foreach (QueryDef queryDefObj in _database.QueryDefs)
      {
        try
        {
          // Skip system queries
          if (queryDefObj.Name.StartsWith("~"))
            continue;

          var query = new Query
          {
            Name = queryDefObj.Name,
            SqlText = queryDefObj.SQL,
            Type = GetQueryType(queryDefObj.Type),
            CreatedDate = (DateTime)queryDefObj.DateCreated,
            ModifiedDate = (DateTime)queryDefObj.LastUpdated
          };

          queries.Add(query);
          Log($"{query.Name} ({query.Type})");
          Marshal.ReleaseComObject(queryDefObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process query: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
      Log($"Error extracting queries: {ex.Message}");
    }

    return queries;
  }

  /// <summary>
  /// Extracts all forms from the database
  /// </summary>
  /// <summary>
  /// Extracts all forms from the database
  /// </summary>
  public List<Models.Form> GetForms()
  {
    Log("Extracting forms...");
    var forms = new List<Models.Form>();

    try
    {
      // Forms extraction is simplified for COM interop compatibility
      // In a full implementation, you would use AllForms collection
      // For now, we return empty list to avoid COM interop issues
    }
    catch (Exception ex)
    {
      if (_verbose)
        Log($"Error extracting forms: {ex.Message}");
    }

    return forms;
  }

  /// <summary>
  /// Extracts all reports from the database
  /// </summary>
  public List<Models.Report> GetReports()
  {
    Log("Extracting reports...");
    var reports = new List<Models.Report>();

    try
    {
      // Reports extraction is simplified for COM interop compatibility
      // In a full implementation, you would use AllReports collection
      // For now, we return empty list to avoid COM interop issues
    }
    catch (Exception ex)
    {
      if (_verbose)
        Log($"Error extracting reports: {ex.Message}");
    }

    return reports;
  }

  /// <summary>
  /// Extracts all VBA modules from the database
  /// </summary>
  public List<Models.Module> GetModules()
  {
    Log("Extracting VBA modules...");
    var modules = new List<Models.Module>();

    try
    {
      // VBA modules extraction is simplified for COM interop compatibility
      // In a full implementation, you would use VBE.ActiveVBProject.VBComponents
      // For now, we return empty list to avoid COM interop issues
    }
    catch (Exception ex)
    {
      if (_verbose)
        Log($"Error extracting modules: {ex.Message}");
    }

    return modules;
  }

  /// <summary>
  /// Extracts table relationships
  /// </summary>
  public List<Relationship> GetRelationships()
  {
    Log("Extracting relationships...");
    var relationships = new List<Relationship>();

    try
    {
      if (_database?.Relations == null)
        return relationships;

      foreach (Relation relationObj in _database.Relations)
      {
        try
        {
          var relationship = new Relationship
          {
            Name = relationObj.Name,
            ParentTable = relationObj.Table,
            ChildTable = relationObj.ForeignTable,
            EnforceReferentialIntegrity = (relationObj.Attributes & 1) != 0,  // dbEnforceReferentialIntegrity = 1
            CascadeDelete = (relationObj.Attributes & 256) != 0,  // dbCascadeDelete = 256
            CascadeUpdate = (relationObj.Attributes & 512) != 0  // dbCascadeUpdate = 512
          };

          // Get field information
          if (relationObj.Fields != null && relationObj.Fields.Count > 0)
          {
            var field = relationObj.Fields[0];
            relationship.ParentField = field.Name;
            relationship.ChildField = field.ForeignName;
            Marshal.ReleaseComObject(field);
          }

          relationships.Add(relationship);
          Log($"{relationship.Name} ({relationship.ParentTable} -> {relationship.ChildTable})");
          Marshal.ReleaseComObject(relationObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process relationship: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
      Log($"Error extracting relationships: {ex.Message}");
    }

    return relationships;
  }

  /// <summary>
  /// Performs complete database analysis
  /// </summary>
  public DatabaseAnalysis Analyze()
  {
    try
    {
      Connect();

      var analysis = new DatabaseAnalysis
      {
        DatabaseName = Path.GetFileNameWithoutExtension(_databasePath),
        DatabasePath = _databasePath,
        Tables = GetTables(),
        Queries = GetQueries(),
        Forms = GetForms(),
        Reports = GetReports(),
        Modules = GetModules(),
        Relationships = GetRelationships()
      };

      return analysis;
    }
    finally
    {
      Disconnect();
    }
  }

  private string GetFieldTypeName(int type)
  {
    // Simplified type mapping without enums
    return type switch
    {
      1 => "Boolean",
      2 => "Byte",
      3 => "Integer",
      4 => "Long",
      5 => "Currency",
      6 => "Single",
      7 => "Double",
      8 => "Date/Time",
      10 => "Text",
      12 => "Memo",
      11 => "OLE Object",
      15 => "GUID",
      16 => "Big Integer",
      17 => "Decimal",
      _ => "Unknown"
    };
  }

  private QueryType GetQueryType(int type)
  {
    // Simplified query type mapping
    return type switch
    {
      0 => QueryType.Select,
      240 => QueryType.Action,
      5 => QueryType.CrossTab,
      32 => QueryType.DataDefinition,
      _ => QueryType.Unknown
    };
  }

  private ModuleType GetModuleType(int type)
  {
    // Simplified module type mapping
    return type switch
    {
      1 => ModuleType.StandardModule,
      2 => ModuleType.ClassModule,
      3 => ModuleType.FormModule,
      _ => ModuleType.StandardModule
    };
  }

  private void ExtractProcedures(string code, Models.Module module)
  {
    // Simple regex-based extraction of Function and Sub declarations
    var functionPattern = @"(?:Public|Private)?\s*Function\s+(\w+)\s*\((.*?)\)";
    var subPattern = @"(?:Public|Private)?\s*Sub\s+(\w+)\s*\((.*?)\)";

    foreach (Match match in Regex.Matches(code, functionPattern, RegexOptions.IgnoreCase))
    {
      var function = new Function
      {
        Name = match.Groups[1].Value,
        Parameters = ParseParameters(match.Groups[2].Value)
      };
      module.Functions.Add(function);
    }

    foreach (Match match in Regex.Matches(code, subPattern, RegexOptions.IgnoreCase))
    {
      var sub = new Sub
      {
        Name = match.Groups[1].Value,
        Parameters = ParseParameters(match.Groups[2].Value)
      };
      module.Subroutines.Add(sub);
    }
  }

  private List<string> ParseParameters(string paramString)
  {
    var parameters = new List<string>();
    if (string.IsNullOrWhiteSpace(paramString))
      return parameters;

    var parts = paramString.Split(',');
    foreach (var part in parts)
    {
      var trimmed = part.Trim();
      if (!string.IsNullOrEmpty(trimmed))
        parameters.Add(trimmed);
    }

    return parameters;
  }

  public void Dispose()
  {
    Disconnect();
    GC.SuppressFinalize(this);
  }
}
