using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Access;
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
            CreatedDate = tableDefObj.DateCreated,
            ModifiedDate = tableDefObj.LastUpdated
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
                AllowNull = !((fieldObj.Attributes & (int)FieldAttributeEnum.dbFixedField) != 0),
                Description = fieldObj.Properties.TryGetPropertyValue("Description", out var desc) ? desc?.ToString() : null
              };

              // Check if it's a primary key
              if (tableDefObj.PrimaryKey != null &&
                  tableDefObj.PrimaryKey.Fields.Cast<Field>().Any(f => f.Name == fieldObj.Name))
              {
                column.IsPrimaryKey = true;
              }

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
            CreatedDate = queryDefObj.DateCreated,
            ModifiedDate = queryDefObj.LastUpdated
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
  public List<Form> GetForms()
  {
    Log("Extracting forms...");
    var forms = new List<Form>();

    try
    {
      if (_accessApplication?.CurrentProject == null)
        return forms;

      var allForms = _accessApplication.CurrentProject.AllForms;

      foreach (AccessObject formObj in allForms)
      {
        try
        {
          var form = new Form { Name = formObj.Name };

          // Try to get form details
          try
          {
            _accessApplication.OpenForm(formObj.Name, FormView.acFormDesignView, , , DataMode.acFormPropertySettings);

            var accessForm = _accessApplication.ActiveForm;
            if (accessForm?.Controls != null)
            {
              foreach (Control controlObj in accessForm.Controls)
              {
                try
                {
                  var control = new Control
                  {
                    Name = controlObj.Name,
                    Type = controlObj.ControlType.ToString(),
                    ControlSource = controlObj.ControlSource?.ToString(),
                    Visible = controlObj.Visible
                  };
                  form.Controls.Add(control);
                }
                catch { }
              }
            }

            _accessApplication.CloseCurrentDatabase();
          }
          catch { }

          forms.Add(form);
          Log($"{form.Name} ({form.Controls.Count} controls)");
          Marshal.ReleaseComObject(formObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process form: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
      Log($"Error extracting forms: {ex.Message}");
    }

    return forms;
  }

  /// <summary>
  /// Extracts all reports from the database
  /// </summary>
  public List<Report> GetReports()
  {
    Log("Extracting reports...");
    var reports = new List<Report>();

    try
    {
      if (_accessApplication?.CurrentProject == null)
        return reports;

      var allReports = _accessApplication.CurrentProject.AllReports;

      foreach (AccessObject reportObj in allReports)
      {
        try
        {
          var report = new Report { Name = reportObj.Name };
          reports.Add(report);
          Log($"{report.Name}");
          Marshal.ReleaseComObject(reportObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process report: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
      Log($"Error extracting reports: {ex.Message}");
    }

    return reports;
  }

  /// <summary>
  /// Extracts all VBA modules from the database
  /// </summary>
  public List<Module> GetModules()
  {
    Log("Extracting VBA modules...");
    var modules = new List<Module>();

    try
    {
      if (_accessApplication?.VBE == null)
        return modules;

      var vbProject = _accessApplication.VBE.ActiveVBProject;
      if (vbProject?.VBComponents == null)
        return modules;

      foreach (VBComponent componentObj in vbProject.VBComponents)
      {
        try
        {
          var module = new Module
          {
            Name = componentObj.Name,
            ModuleType = GetModuleType(componentObj.Type)
          };

          // Extract code
          try
          {
            var codeModule = componentObj.CodeModule;
            if (codeModule?.CountOfLines > 0)
            {
              module.Code = codeModule.Lines[1, codeModule.CountOfLines];

              // Parse functions and subs
              ExtractProcedures(module.Code, module);
            }
          }
          catch { }

          modules.Add(module);
          Log($"{module.Name} ({module.CodeSize} bytes, {module.LineCount} lines)");
          Marshal.ReleaseComObject(componentObj);
        }
        catch (Exception ex)
        {
          Log($"Warning: Could not process module: {ex.Message}");
        }
      }
    }
    catch (Exception ex)
    {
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
            EnforceReferentialIntegrity = (relationObj.Attributes & (int)RelationAttributeEnum.dbEnforceReferentialIntegrity) != 0,
            CascadeDelete = (relationObj.Attributes & (int)RelationAttributeEnum.dbCascadeDelete) != 0,
            CascadeUpdate = (relationObj.Attributes & (int)RelationAttributeEnum.dbCascadeUpdate) != 0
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

  private string GetFieldTypeName(DataTypeEnum type) => type switch
  {
    DataTypeEnum.dbBoolean => "Boolean",
    DataTypeEnum.dbByte => "Byte",
    DataTypeEnum.dbInteger => "Integer",
    DataTypeEnum.dbLong => "Long",
    DataTypeEnum.dbCurrency => "Currency",
    DataTypeEnum.dbSingle => "Single",
    DataTypeEnum.dbDouble => "Double",
    DataTypeEnum.dbDate => "Date/Time",
    DataTypeEnum.dbText => "Text",
    DataTypeEnum.dbMemo => "Memo",
    DataTypeEnum.dbLongBinary => "OLE Object",
    DataTypeEnum.dbGUID => "GUID",
    DataTypeEnum.dbBigInt => "Big Integer",
    DataTypeEnum.dbDecimal => "Decimal",
    _ => "Unknown"
  };

  private QueryType GetQueryType(QueryTypeEnum type) => type switch
  {
    QueryTypeEnum.dbQSelect => QueryType.Select,
    QueryTypeEnum.dbQAction => QueryType.Action,
    QueryTypeEnum.dbQCrosstab => QueryType.CrossTab,
    QueryTypeEnum.dbQDDL => QueryType.DataDefinition,
    _ => QueryType.Unknown
  };

  private ModuleType GetModuleType(vbext_ComponentType type) => type switch
  {
    vbext_ComponentType.vbext_ct_StdModule => ModuleType.StandardModule,
    vbext_ComponentType.vbext_ct_ClassModule => ModuleType.ClassModule,
    vbext_ComponentType.vbext_ct_MSForm => ModuleType.FormModule,
    _ => ModuleType.StandardModule
  };

  private void ExtractProcedures(string code, Module module)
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
