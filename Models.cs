using System;
using System.Collections.Generic;
using System.Linq;

namespace AccessDatabaseAnalyzer.Models;

/// <summary>
/// Represents a column in a database table
/// </summary>
public class Column
{
  public string Name { get; set; } = string.Empty;
  public string DataType { get; set; } = string.Empty;
  public int Size { get; set; }
  public bool AllowNull { get; set; }
  public bool IsPrimaryKey { get; set; }
  public string? Description { get; set; }
}

/// <summary>
/// Represents a database table
/// </summary>
public class Table
{
  public string Name { get; set; } = string.Empty;
  public List<Column> Columns { get; set; } = new();
  public int RowCount { get; set; }
  public DateTime CreatedDate { get; set; }
  public DateTime ModifiedDate { get; set; }
  public string? Description { get; set; }

  public int ColumnCount => Columns.Count;
}

/// <summary>
/// Represents a database query
/// </summary>
public class Query
{
  public string Name { get; set; } = string.Empty;
  public string? SqlText { get; set; }
  public QueryType Type { get; set; }
  public DateTime CreatedDate { get; set; }
  public DateTime ModifiedDate { get; set; }
  public string? Description { get; set; }
}

public enum QueryType
{
  Select,
  Action,
  CrossTab,
  DataDefinition,
  Unknown
}

/// <summary>
/// Represents a form
/// </summary>
public class Form
{
  public string Name { get; set; } = string.Empty;
  public List<Control> Controls { get; set; } = new();
  public string? RecordSource { get; set; }
  public DateTime CreatedDate { get; set; }
  public DateTime ModifiedDate { get; set; }
  public string? Description { get; set; }
}

/// <summary>
/// Represents a control on a form or report
/// </summary>
public class Control
{
  public string Name { get; set; } = string.Empty;
  public string Type { get; set; } = string.Empty;
  public string? ControlSource { get; set; }
  public bool Visible { get; set; } = true;
}

/// <summary>
/// Represents a report
/// </summary>
public class Report
{
  public string Name { get; set; } = string.Empty;
  public List<Control> Controls { get; set; } = new();
  public string? RecordSource { get; set; }
  public DateTime CreatedDate { get; set; }
  public DateTime ModifiedDate { get; set; }
  public string? Description { get; set; }
}

/// <summary>
/// Represents a VBA module
/// </summary>
public class Module
{
  public string Name { get; set; } = string.Empty;
  public ModuleType ModuleType { get; set; }
  public string? Code { get; set; }
  public int CodeSize => Code?.Length ?? 0;
  public int LineCount => Code?.Split(new[] { Environment.NewLine }, StringSplitOptions.None).Length ?? 0;
  public List<Function> Functions { get; set; } = new();
  public List<Sub> Subroutines { get; set; } = new();
}

public enum ModuleType
{
  StandardModule,
  ClassModule,
  FormModule,
  ReportModule
}

/// <summary>
/// Represents a VBA function
/// </summary>
public class Function
{
  public string Name { get; set; } = string.Empty;
  public string? ReturnType { get; set; }
  public List<string> Parameters { get; set; } = new();
}

/// <summary>
/// Represents a VBA subroutine
/// </summary>
public class Sub
{
  public string Name { get; set; } = string.Empty;
  public List<string> Parameters { get; set; } = new();
}

/// <summary>
/// Represents a table relationship
/// </summary>
public class Relationship
{
  public string Name { get; set; } = string.Empty;
  public string ParentTable { get; set; } = string.Empty;
  public string ChildTable { get; set; } = string.Empty;
  public string ParentField { get; set; } = string.Empty;
  public string ChildField { get; set; } = string.Empty;
  public RelationshipType Type { get; set; }
  public bool EnforceReferentialIntegrity { get; set; }
  public bool CascadeDelete { get; set; }
  public bool CascadeUpdate { get; set; }
}

public enum RelationshipType
{
  OneToOne,
  OneToMany,
  ManyToOne,
  ManyToMany
}

/// <summary>
/// Represents the complete database analysis
/// </summary>
public class DatabaseAnalysis
{
  public string DatabaseName { get; set; } = string.Empty;
  public string DatabasePath { get; set; } = string.Empty;
  public DateTime AnalysisDate { get; set; } = DateTime.Now;
  public List<Table> Tables { get; set; } = new();
  public List<Query> Queries { get; set; } = new();
  public List<Form> Forms { get; set; } = new();
  public List<Report> Reports { get; set; } = new();
  public List<Module> Modules { get; set; } = new();
  public List<Relationship> Relationships { get; set; } = new();

  public int TotalTableRows => Tables.Sum(t => t.RowCount);
}
