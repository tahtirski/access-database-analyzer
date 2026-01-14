using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using AccessDatabaseAnalyzer.Models;

namespace AccessDatabaseAnalyzer;

/// <summary>
/// Generates professional documentation from database analysis
/// </summary>
public class DocumentGenerator
{
  private readonly DatabaseAnalysis _analysis;

  public DocumentGenerator(DatabaseAnalysis analysis)
  {
    _analysis = analysis;
  }

  /// <summary>
  /// Generates a Word document (.docx)
  /// </summary>
  public void GenerateDocx(string outputPath)
  {
    using (var document = WordprocessingDocument.Create(outputPath, WordprocessingMLDocumentType.Document))
    {
      var mainPart = document.AddMainDocumentPart();
      var doc = new Document();
      var body = new Body();

      // Add title
      AddHeading(body, $"{_analysis.DatabaseName} - Database Documentation", 1);

      // Add metadata
      AddMetadata(body);

      // Add summary
      AddSummarySection(body);

      // Add sections
      AddTablesSection(body);
      AddQueriesSection(body);
      AddFormsSection(body);
      AddReportsSection(body);
      AddModulesSection(body);
      AddRelationshipsSection(body);

      doc.Append(body);
      mainPart.Document = doc;
      document.Save();
    }
  }

  /// <summary>
  /// Generates an HTML report
  /// </summary>
  public void GenerateHtml(string outputPath)
  {
    var html = GenerateHtmlContent();
    File.WriteAllText(outputPath, html, Encoding.UTF8);
  }

  private void AddHeading(Body body, string text, int level)
  {
    var paragraph = new Paragraph();
    var pPr = new ParagraphProperties();

    var pStyle = new ParagraphStyleId { Val = $"Heading{level}" };
    pPr.Append(pStyle);
    paragraph.Append(pPr);

    var run = new Run();
    var runProperties = new RunProperties();

    if (level == 1)
    {
      runProperties.Append(new FontSize { Val = "48" });
      runProperties.Append(new Bold());
    }
    else if (level == 2)
    {
      runProperties.Append(new FontSize { Val = "32" });
      runProperties.Append(new Bold());
    }

    run.Append(runProperties);
    run.Append(new Text(text));
    paragraph.Append(run);
    body.Append(paragraph);
  }

  private void AddMetadata(Body body)
  {
    var metaPara = new Paragraph();
    var metaRun = new Run();
    var metaProps = new RunProperties { Italic = new Italic() };
    metaRun.Append(metaProps);
    metaRun.Append(new Text($"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | Database Path: {_analysis.DatabasePath}"));
    metaPara.Append(metaRun);
    body.Append(metaPara);
    body.Append(new Paragraph());
  }

  private void AddSummarySection(Body body)
  {
    AddHeading(body, "Summary", 2);

    var summaryData = new[]
    {
            ("Tables", _analysis.Tables.Count),
            ("Queries", _analysis.Queries.Count),
            ("Forms", _analysis.Forms.Count),
            ("Reports", _analysis.Reports.Count),
            ("VBA Modules", _analysis.Modules.Count),
            ("Relationships", _analysis.Relationships.Count)
        };

    foreach (var (name, count) in summaryData)
    {
      var para = new Paragraph();
      var run = new Run();
      run.Append(new Text($"{name}: {count}"));
      para.Append(run);
      body.Append(para);
    }

    body.Append(new Paragraph());
  }

  private void AddTablesSection(Body body)
  {
    AddHeading(body, "Tables", 2);

    if (!_analysis.Tables.Any())
    {
      var para = new Paragraph(new Run(new Text("No tables found.")));
      body.Append(para);
      return;
    }

    foreach (var table in _analysis.Tables)
    {
      AddHeading(body, $"Table: {table.Name}", 3);

      // Table info
      var infoPara = new Paragraph();
      infoPara.Append(new Run(new RunProperties { Bold = new Bold() }, new Text("Columns: ")));
      infoPara.Append(new Run(new Text($"{table.ColumnCount} | ")));
      infoPara.Append(new Run(new RunProperties { Bold = new Bold() }, new Text("Rows: ")));
      infoPara.Append(new Run(new Text($"{table.RowCount}")));
      body.Append(infoPara);

      // Add table with columns
      if (table.Columns.Any())
      {
        var tableElement = CreateTable(new[] { "Column Name", "Data Type", "Size", "Primary Key", "Allow Null" },
            table.Columns.Select(c => new[]
            {
                        c.Name,
                        c.DataType,
                        c.Size.ToString(),
                        c.IsPrimaryKey ? "Yes" : "No",
                        c.AllowNull ? "Yes" : "No"
            }).ToList());

        body.Append(tableElement);
      }

      body.Append(new Paragraph());
    }
  }

  private void AddQueriesSection(Body body)
  {
    AddHeading(body, "Queries", 2);

    if (!_analysis.Queries.Any())
    {
      var para = new Paragraph(new Run(new Text("No queries found.")));
      body.Append(para);
      return;
    }

    foreach (var query in _analysis.Queries)
    {
      AddHeading(body, $"Query: {query.Name}", 3);

      var infoPara = new Paragraph();
      infoPara.Append(new Run(new RunProperties { Bold = new Bold() }, new Text("Type: ")));
      infoPara.Append(new Run(new Text(query.Type.ToString())));
      body.Append(infoPara);

      if (!string.IsNullOrEmpty(query.SqlText))
      {
        var sqlPara = new Paragraph();
        sqlPara.Append(new Run(new RunProperties { Bold = new Bold() }, new Text("SQL: ")));
        body.Append(sqlPara);

        var codePara = new Paragraph(new Run(new Text(query.SqlText)) { RunProperties = new RunProperties { Rfc822CellCharacterSet = new Rfc822CellCharacterSet() } });
        body.Append(codePara);
      }

      body.Append(new Paragraph());
    }
  }

  private void AddFormsSection(Body body)
  {
    AddHeading(body, "Forms", 2);

    if (!_analysis.Forms.Any())
    {
      var para = new Paragraph(new Run(new Text("No forms found.")));
      body.Append(para);
      return;
    }

    foreach (var form in _analysis.Forms)
    {
      AddHeading(body, $"Form: {form.Name}", 3);

      if (form.Controls.Any())
      {
        var para = new Paragraph();
        para.Append(new Run(new RunProperties { Bold = new Bold() }, new Text($"Controls ({form.Controls.Count}): ")));
        body.Append(para);

        var tableElement = CreateTable(new[] { "Control Name", "Type", "Control Source", "Visible" },
            form.Controls.Select(c => new[]
            {
                        c.Name,
                        c.Type,
                        c.ControlSource ?? "-",
                        c.Visible ? "Yes" : "No"
            }).ToList());

        body.Append(tableElement);
      }

      body.Append(new Paragraph());
    }
  }

  private void AddReportsSection(Body body)
  {
    AddHeading(body, "Reports", 2);

    if (!_analysis.Reports.Any())
    {
      var para = new Paragraph(new Run(new Text("No reports found.")));
      body.Append(para);
      return;
    }

    foreach (var report in _analysis.Reports)
    {
      AddHeading(body, $"Report: {report.Name}", 3);

      if (!string.IsNullOrEmpty(report.RecordSource))
      {
        var para = new Paragraph();
        para.Append(new Run(new RunProperties { Bold = new Bold() }, new Text("Record Source: ")));
        para.Append(new Run(new Text(report.RecordSource)));
        body.Append(para);
      }

      body.Append(new Paragraph());
    }
  }

  private void AddModulesSection(Body body)
  {
    AddHeading(body, "VBA Modules", 2);

    if (!_analysis.Modules.Any())
    {
      var para = new Paragraph(new Run(new Text("No modules found.")));
      body.Append(para);
      return;
    }

    var tableElement = CreateTable(
        new[] { "Module Name", "Type", "Lines", "Functions", "Subs" },
        _analysis.Modules.Select(m => new[]
        {
                m.Name,
                m.ModuleType.ToString(),
                m.LineCount.ToString(),
                m.Functions.Count.ToString(),
                m.Subroutines.Count.ToString()
        }).ToList());

    body.Append(tableElement);

    // Detailed module info
    foreach (var module in _analysis.Modules)
    {
      AddHeading(body, $"Module: {module.Name}", 3);

      if (module.Functions.Any())
      {
        var funcPara = new Paragraph(new Run(new RunProperties { Bold = new Bold() }, new Text("Functions:")));
        body.Append(funcPara);

        foreach (var func in module.Functions)
        {
          var itemPara = new Paragraph(new Run(new Text($"{func.Name}({string.Join(", ", func.Parameters)})")));
          body.Append(itemPara);
        }
      }

      if (module.Subroutines.Any())
      {
        var subPara = new Paragraph(new Run(new RunProperties { Bold = new Bold() }, new Text("Subroutines:")));
        body.Append(subPara);

        foreach (var sub in module.Subroutines)
        {
          var itemPara = new Paragraph(new Run(new Text($"{sub.Name}({string.Join(", ", sub.Parameters)})")));
          body.Append(itemPara);
        }
      }

      body.Append(new Paragraph());
    }
  }

  private void AddRelationshipsSection(Body body)
  {
    AddHeading(body, "Relationships", 2);

    if (!_analysis.Relationships.Any())
    {
      var para = new Paragraph(new Run(new Text("No relationships found.")));
      body.Append(para);
      return;
    }

    var tableElement = CreateTable(
        new[] { "Name", "Parent Table", "Child Table", "Referential Integrity", "Cascade Delete" },
        _analysis.Relationships.Select(r => new[]
        {
                r.Name,
                r.ParentTable,
                r.ChildTable,
                r.EnforceReferentialIntegrity ? "Yes" : "No",
                r.CascadeDelete ? "Yes" : "No"
        }).ToList());

    body.Append(tableElement);
    body.Append(new Paragraph());
  }

  private Table CreateTable(string[] headers, List<string[]> rows)
  {
    var table = new Table();

    // Table properties
    var tblPr = new TableProperties();
    var tblW = new TableWidth { W = "5000", Type = TableWidthUnitValues.Pct };
    var tblBorders = new TableBorders();
    var borderStyle = new TopBorder { Val = BorderValues.Single, Size = 4, Space = 0, Color = "auto" };
    tblBorders.InsideHorizontalBorder = borderStyle;
    tblBorders.InsideVerticalBorder = borderStyle;
    tblBorders.TopBorder = borderStyle;
    tblBorders.BottomBorder = borderStyle;
    tblBorders.LeftBorder = borderStyle;
    tblBorders.RightBorder = borderStyle;
    tblPr.Append(tblW);
    tblPr.Append(tblBorders);
    table.Append(tblPr);

    // Header row
    var headerRow = new TableRow();
    foreach (var header in headers)
    {
      var cell = new TableCell();
      var tcPr = new TableCellProperties { Shading = new Shading { Fill = "366092" } };
      cell.Append(tcPr);
      var para = new Paragraph(new Run(new RunProperties { Bold = new Bold(), Color = new Color { Val = "FFFFFF" } }, new Text(header)));
      cell.Append(para);
      headerRow.Append(cell);
    }
    table.Append(headerRow);

    // Data rows
    foreach (var rowData in rows)
    {
      var row = new TableRow();
      foreach (var cellData in rowData)
      {
        var cell = new TableCell();
        var para = new Paragraph(new Run(new Text(cellData ?? "-")));
        cell.Append(para);
        row.Append(cell);
      }
      table.Append(row);
    }

    return table;
  }

  private string GenerateHtmlContent()
  {
    var html = new StringBuilder();
    html.AppendLine("<!DOCTYPE html>");
    html.AppendLine("<html>");
    html.AppendLine("<head>");
    html.AppendLine("    <meta charset=\"UTF-8\">");
    html.AppendLine($"    <title>{_analysis.DatabaseName} - Database Documentation</title>");
    html.AppendLine("    <style>");
    html.AppendLine(GetCssStyles());
    html.AppendLine("    </style>");
    html.AppendLine("</head>");
    html.AppendLine("<body>");
    html.AppendLine("    <div class=\"container\">");
    html.AppendLine($"        <h1>{_analysis.DatabaseName} - Database Documentation</h1>");
    html.AppendLine("        <div class=\"metadata\">");
    html.AppendLine($"            <p>Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss}</p>");
    html.AppendLine($"            <p>Database Path: {_analysis.DatabasePath}</p>");
    html.AppendLine("        </div>");

    // Summary
    html.AppendLine("        <div class=\"summary\">");
    html.AppendLine("            <h2>Summary</h2>");
    html.AppendLine("            <ul>");
    html.AppendLine($"                <li><strong>Tables:</strong> {_analysis.Tables.Count}</li>");
    html.AppendLine($"                <li><strong>Queries:</strong> {_analysis.Queries.Count}</li>");
    html.AppendLine($"                <li><strong>Forms:</strong> {_analysis.Forms.Count}</li>");
    html.AppendLine($"                <li><strong>Reports:</strong> {_analysis.Reports.Count}</li>");
    html.AppendLine($"                <li><strong>VBA Modules:</strong> {_analysis.Modules.Count}</li>");
    html.AppendLine($"                <li><strong>Relationships:</strong> {_analysis.Relationships.Count}</li>");
    html.AppendLine("            </ul>");
    html.AppendLine("        </div>");

    // Tables Section
    html.AppendLine(GenerateHtmlTablesSection());

    // Queries Section
    html.AppendLine(GenerateHtmlQueriesSection());

    // Forms Section
    html.AppendLine(GenerateHtmlFormsSection());

    // Reports Section
    html.AppendLine(GenerateHtmlReportsSection());

    // Modules Section
    html.AppendLine(GenerateHtmlModulesSection());

    // Relationships Section
    html.AppendLine(GenerateHtmlRelationshipsSection());

    html.AppendLine("    </div>");
    html.AppendLine("</body>");
    html.AppendLine("</html>");

    return html.ToString();
  }

  private string GenerateHtmlTablesSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>Tables</h2>");

    if (!_analysis.Tables.Any())
    {
      html.AppendLine("            <p>No tables found.</p>");
    }
    else
    {
      foreach (var table in _analysis.Tables)
      {
        html.AppendLine($"            <h3>Table: {table.Name}</h3>");
        html.AppendLine($"            <p><strong>Columns:</strong> {table.ColumnCount} | <strong>Rows:</strong> {table.RowCount}</p>");

        if (table.Columns.Any())
        {
          html.AppendLine("            <table>");
          html.AppendLine("                <thead><tr><th>Column Name</th><th>Data Type</th><th>Size</th><th>Primary Key</th><th>Allow Null</th></tr></thead>");
          html.AppendLine("                <tbody>");

          foreach (var col in table.Columns)
          {
            html.AppendLine($"                    <tr><td>{col.Name}</td><td>{col.DataType}</td><td>{col.Size}</td><td>{(col.IsPrimaryKey ? "Yes" : "No")}</td><td>{(col.AllowNull ? "Yes" : "No")}</td></tr>");
          }

          html.AppendLine("                </tbody>");
          html.AppendLine("            </table>");
        }
      }
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GenerateHtmlQueriesSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>Queries</h2>");

    if (!_analysis.Queries.Any())
    {
      html.AppendLine("            <p>No queries found.</p>");
    }
    else
    {
      foreach (var query in _analysis.Queries)
      {
        html.AppendLine($"            <h3>Query: {query.Name}</h3>");
        html.AppendLine($"            <p><strong>Type:</strong> {query.Type}</p>");

        if (!string.IsNullOrEmpty(query.SqlText))
        {
          html.AppendLine("            <pre><code>");
          html.AppendLine(System.Net.WebUtility.HtmlEncode(query.SqlText));
          html.AppendLine("            </code></pre>");
        }
      }
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GenerateHtmlFormsSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>Forms</h2>");

    if (!_analysis.Forms.Any())
    {
      html.AppendLine("            <p>No forms found.</p>");
    }
    else
    {
      foreach (var form in _analysis.Forms)
      {
        html.AppendLine($"            <h3>Form: {form.Name}</h3>");

        if (form.Controls.Any())
        {
          html.AppendLine($"            <p><strong>Controls: {form.Controls.Count}</strong></p>");
          html.AppendLine("            <table>");
          html.AppendLine("                <thead><tr><th>Control Name</th><th>Type</th><th>Control Source</th><th>Visible</th></tr></thead>");
          html.AppendLine("                <tbody>");

          foreach (var control in form.Controls)
          {
            html.AppendLine($"                    <tr><td>{control.Name}</td><td>{control.Type}</td><td>{control.ControlSource ?? "-"}</td><td>{(control.Visible ? "Yes" : "No")}</td></tr>");
          }

          html.AppendLine("                </tbody>");
          html.AppendLine("            </table>");
        }
      }
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GenerateHtmlReportsSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>Reports</h2>");

    if (!_analysis.Reports.Any())
    {
      html.AppendLine("            <p>No reports found.</p>");
    }
    else
    {
      foreach (var report in _analysis.Reports)
      {
        html.AppendLine($"            <h3>Report: {report.Name}</h3>");

        if (!string.IsNullOrEmpty(report.RecordSource))
        {
          html.AppendLine($"            <p><strong>Record Source:</strong> {report.RecordSource}</p>");
        }
      }
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GenerateHtmlModulesSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>VBA Modules</h2>");

    if (!_analysis.Modules.Any())
    {
      html.AppendLine("            <p>No modules found.</p>");
    }
    else
    {
      html.AppendLine("            <table>");
      html.AppendLine("                <thead><tr><th>Module Name</th><th>Type</th><th>Lines</th><th>Functions</th><th>Subs</th></tr></thead>");
      html.AppendLine("                <tbody>");

      foreach (var module in _analysis.Modules)
      {
        html.AppendLine($"                    <tr><td>{module.Name}</td><td>{module.ModuleType}</td><td>{module.LineCount}</td><td>{module.Functions.Count}</td><td>{module.Subroutines.Count}</td></tr>");
      }

      html.AppendLine("                </tbody>");
      html.AppendLine("            </table>");

      // Detailed info
      foreach (var module in _analysis.Modules)
      {
        html.AppendLine($"            <h3>Module: {module.Name}</h3>");

        if (module.Functions.Any())
        {
          html.AppendLine("            <h4>Functions:</h4>");
          html.AppendLine("            <ul>");
          foreach (var func in module.Functions)
          {
            html.AppendLine($"                <li>{func.Name}({string.Join(", ", func.Parameters)})</li>");
          }
          html.AppendLine("            </ul>");
        }

        if (module.Subroutines.Any())
        {
          html.AppendLine("            <h4>Subroutines:</h4>");
          html.AppendLine("            <ul>");
          foreach (var sub in module.Subroutines)
          {
            html.AppendLine($"                <li>{sub.Name}({string.Join(", ", sub.Parameters)})</li>");
          }
          html.AppendLine("            </ul>");
        }
      }
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GenerateHtmlRelationshipsSection()
  {
    var html = new StringBuilder();
    html.AppendLine("        <div class=\"section\">");
    html.AppendLine("            <h2>Relationships</h2>");

    if (!_analysis.Relationships.Any())
    {
      html.AppendLine("            <p>No relationships found.</p>");
    }
    else
    {
      html.AppendLine("            <table>");
      html.AppendLine("                <thead><tr><th>Name</th><th>Parent Table</th><th>Child Table</th><th>Parent Field</th><th>Child Field</th><th>Referential Integrity</th><th>Cascade Delete</th></tr></thead>");
      html.AppendLine("                <tbody>");

      foreach (var rel in _analysis.Relationships)
      {
        html.AppendLine($"                    <tr><td>{rel.Name}</td><td>{rel.ParentTable}</td><td>{rel.ChildTable}</td><td>{rel.ParentField}</td><td>{rel.ChildField}</td><td>{(rel.EnforceReferentialIntegrity ? "Yes" : "No")}</td><td>{(rel.CascadeDelete ? "Yes" : "No")}</td></tr>");
      }

      html.AppendLine("                </tbody>");
      html.AppendLine("            </table>");
    }

    html.AppendLine("        </div>");
    return html.ToString();
  }

  private string GetCssStyles()
  {
    return @"
            body {
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                line-height: 1.6;
                margin: 20px;
                background-color: #f4f4f4;
            }
            .container {
                max-width: 1200px;
                margin: 0 auto;
                background-color: white;
                padding: 30px;
                border-radius: 8px;
                box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            }
            h1 {
                color: #2c3e50;
                border-bottom: 3px solid #366092;
                padding-bottom: 15px;
                text-align: center;
            }
            h2 {
                color: #366092;
                margin-top: 40px;
                border-left: 4px solid #366092;
                padding-left: 15px;
            }
            h3 {
                color: #555;
                margin-top: 25px;
                font-size: 1.1em;
            }
            h4 {
                color: #777;
                margin-top: 15px;
            }
            table {
                width: 100%;
                border-collapse: collapse;
                margin: 20px 0;
                box-shadow: 0 1px 3px rgba(0,0,0,0.1);
            }
            th {
                background-color: #366092;
                color: white;
                padding: 12px;
                text-align: left;
                font-weight: 600;
            }
            td {
                padding: 10px 12px;
                border-bottom: 1px solid #e0e0e0;
            }
            tr:hover {
                background-color: #f9f9f9;
            }
            tr:last-child td {
                border-bottom: 1px solid #999;
            }
            .summary {
                background: linear-gradient(135deg, #e8f4f8 0%, #f0f8ff 100%);
                padding: 20px;
                border-radius: 8px;
                margin: 30px 0;
                border-left: 4px solid #366092;
            }
            .summary ul {
                list-style-type: none;
                padding-left: 0;
            }
            .summary li {
                padding: 8px 0;
                margin-left: 20px;
            }
            .summary li:before {
                content: '▸ ';
                color: #366092;
                font-weight: bold;
                margin-right: 10px;
            }
            .metadata {
                color: #888;
                font-size: 0.95em;
                text-align: center;
                margin: 20px 0;
                padding: 15px;
                background-color: #f9f9f9;
                border-radius: 5px;
            }
            .section {
                margin: 40px 0;
            }
            ul {
                list-style-type: none;
                padding-left: 20px;
            }
            ul li:before {
                content: '• ';
                color: #366092;
                font-weight: bold;
                margin-right: 10px;
            }
            pre {
                background-color: #f4f4f4;
                border-left: 3px solid #366092;
                padding: 15px;
                overflow-x: auto;
                border-radius: 4px;
            }
            code {
                font-family: 'Courier New', monospace;
                font-size: 0.9em;
            }
        ";
  }
}
