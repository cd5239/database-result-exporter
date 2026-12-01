using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlTypes;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace SqlResultExporter;

internal static class ExcelImportTests
{
    private static int count;
    private static void Check(bool passed, string description)
    {
        if (!passed) throw new Exception("Excel import: " + description);
        count++;
    }

    private static void Reject(Action action, string description)
    {
        try { action(); }
        catch (Exception ex) when (ex is FormatException or InvalidDataException or InvalidOperationException)
        {
            count++;
            return;
        }
        throw new Exception("Expected rejection: " + description);
    }

    internal static int Run(string root)
    {
        count = 0;
        var table = new ImportTable(321, "test]schema", "导入测试");
        var id = new ImportColumn(1, "ID", "int", 4, 10, 0, false, false, "", 0, "", true, false);
        var code = new ImportColumn(2, "编码", "varchar", 12, 0, 0, false, false, "", 936, "Chinese_PRC_CI_AS", false, false);
        var amount = new ImportColumn(3, "金额", "decimal", 17, 38, 18, false, false, "", 0, "", false, false);
        var date = new ImportColumn(4, "登记日期", "date", 3, 10, 0, false, false, "", 0, "", false, false);
        var enabled = new ImportColumn(5, "启用", "bit", 1, 1, 0, false, true, "((1))", 0, "", false, false);
        var note = new ImportColumn(6, "备注", "nvarchar", 64, 0, 0, true, false, "", 0, "", false, false);
        var rowVersion = new ImportColumn(7, "RV", "timestamp", 8, 0, 0, false, false, "", 0, "", true, false);
        var schema = new ImportSchema(table, "local-test", "Fixture", "fixture-1",
            new[] { id, code, amount, date, enabled, note, rowVersion }, new[] { new ImportKey("UX_编码", new[] { code.Id }) },
            true, true, true, false, false);
        string template = Path.Combine(root, "导入模板测试.xlsx");
        ExcelImportWorkbook.Write(template, schema);
        using (var document = SpreadsheetDocument.Open(template, false))
        {
            var errors = new OpenXmlValidator().Validate(document).ToList();
            Check(errors.Count == 0, "Open XML validation: " + string.Join("; ", errors.Select(error => error.Description)));
            var rows = Data(document).Elements<Row>().ToArray();
            Check(rows[0].Elements<Cell>().Select(c => c.InnerText).SequenceEqual(schema.Writable.Select(c => c.Name)),
                "identity and rowversion excluded, real headers");
            Check(rows[1].Elements<Cell>().All(cell => cell.StyleIndex?.Value == 1), "entry row text formatting");
        }
        var blank = ExcelImportWorkbook.Read(template, schema, CancellationToken.None);
        Check(!blank.Valid && blank.DataRows == 0, "blank template excluded");
        Reject(() => ExcelImportWorkbook.Read(template, schema with { Database = "DifferentDb" }, CancellationToken.None),
            "wrong database rejected");
        Reject(() => ExcelImportWorkbook.Read(template, schema with { Columns = schema.Columns.Select(c => c.Id == note.Id ? c with { Length = 128 } : c).ToArray() }, CancellationToken.None),
            "schema drift rejected");
        string filled = Path.Combine(root, "导入已填写测试.xlsx");
        File.Copy(template, filled, true);
        using (var document = SpreadsheetDocument.Open(filled, true))
        {
            var data = Data(document);
            data.Elements<Row>().Last().Remove();
            var row = new Row { RowIndex = 2 };
            row.Append(TextCell("A2", "00123"), TextCell("B2", "12345678901234567890.123456789012345678"),
                TextCell("C2", "2026-11-05"), TextCell("D2", ""), TextCell("E2", ""));
            data.Append(row);
        }
        var plan = ExcelImportWorkbook.Read(filled, schema, CancellationToken.None);
        Check(plan.Valid && plan.DataRows == 1, "valid workbook");
        ExcelImportWorkbook.CheckFileUnchanged(filled, plan);
        Reject(() => ExcelImportWorkbook.CheckFileUnchanged(template, plan), "file changes invalidate preview");
        Check((string)plan.Rows[0].Values[code.Id] == "00123", "leading zero roundtrip");
        Check(((SqlDecimal)plan.Rows[0].Values[amount.Id]).ToString() == "12345678901234567890.123456789012345678",
            "exact decimal38 roundtrip");
        Check((DateTime)plan.Rows[0].Values[date.Id] == new DateTime(2026, 11, 5), "ISO date parsed");
        Check(!plan.Rows[0].Values.ContainsKey(enabled.Id) && plan.Rows[0].Values[note.Id] == DBNull.Value,
            "default omission and null distinguished");
        string sharedPath = Path.Combine(root, "Excel共享字符串测试.xlsx");
        File.Copy(filled, sharedPath, true);
        using (var document = SpreadsheetDocument.Open(sharedPath, true))
        {
            var part = document.WorkbookPart.AddNewPart<SharedStringTablePart>();
            part.SharedStringTable = new SharedStringTable(new SharedStringItem(new Text("编码")),
                new SharedStringItem(new Text("00123")));
            foreach (var row in Data(document).Elements<Row>())
            {
                var cell = row.GetFirstChild<Cell>();
                cell.RemoveAllChildren();
                cell.DataType = CellValues.SharedString;
                cell.CellValue = new CellValue((row.RowIndex.Value - 1).ToString());
            }
        }
        var sharedPlan = ExcelImportWorkbook.Read(sharedPath, schema, CancellationToken.None);
        Check(sharedPlan.Valid && (string)sharedPlan.Rows[0].Values[code.Id] == "00123", "Excel shared text roundtrip");

        var batch = SqlTableImport.Batches(schema, plan.Rows).Single();
        using (var command = SqlTableImport.InsertCommand(null, null, table, batch.Columns, batch.Rows))
        {
            Check(command.CommandText.StartsWith("INSERT INTO [test]]schema].[导入测试]"), "quoted table identifiers");
            Check(!command.CommandText.Contains("[启用]") && !command.CommandText.Contains("00123")
                && command.CommandText.EndsWith("SET @written = @@ROWCOUNT;"), "parameter values, default omission and row count");
            var decimalParameter = command.Parameters.Cast<Microsoft.Data.SqlClient.SqlParameter>()
                .Single(parameter => parameter.SqlDbType == SqlDbType.Decimal);
            Check(decimalParameter.Precision == 38 && decimalParameter.Scale == 18 && decimalParameter.Value is SqlDecimal,
                "wide decimal SQL parameter");
        }
        CheckExistingSql(root, table, code, amount);
        CheckMetadataCompatibility(root);
        CheckTemplateAvailability(root, schema, plan);
        var many = Enumerable.Range(0, 1001).Select(index => new ImportRow(index + 2, plan.Rows[0].Values)).ToList();
        Check(SqlTableImport.Batches(schema, many).All(b => b.Rows.Length * b.Columns.Length <= 1800),
            "batch stays below parameter limit");
        Check((schema with { HasInsertTrigger = true }).WriteBlock != null && (schema with { CanInspect = false }).WriteBlock != null,
            "unsafe trigger and metadata permission block");

        string errorsPath = Path.Combine(root, "导入错误测试.xlsx");
        File.Copy(filled, errorsPath, true);
        using (var document = SpreadsheetDocument.Open(errorsPath, true))
        {
            var data = Data(document);
            var repeated = new Row { RowIndex = 3 };
            repeated.Append(TextCell("A3", "00123"), TextCell("B3", "1.1"), TextCell("C3", "2026-11-05"));
            data.Append(repeated);
            var wrong = new Row { RowIndex = 5 };
            wrong.Append(new Cell(new CellValue("123")) { CellReference = "A5", DataType = CellValues.Number },
                new Cell(new CellFormula("1+2"), new CellValue("3")) { CellReference = "B5" },
                TextCell("C5", "not-a-date"), TextCell("F5", "unknown"));
            data.Append(wrong);
        }
        var errorsPlan = ExcelImportWorkbook.Read(errorsPath, schema, CancellationToken.None);
        Check(!errorsPlan.Valid && errorsPlan.DataRows == 3, "any invalid row blocks whole plan");
        Check(errorsPlan.Issues.Any(issue => issue.Row == 3 && issue.Reason.Contains("第 2 行")), "duplicate row identified");
        Check(errorsPlan.Issues.Count(issue => issue.Row == 5) == 4, "numeric code, formula, date and unknown cell diagnosed");
        Reject(() => ExcelImportValues.Parse(amount, "1234567890123456", true, false), "Excel rounded exact number rejected");
        Reject(() => ExcelImportValues.Parse(code, "😀", false, false), "ANSI loss rejected");
        Reject(() => ExcelImportValues.Parse(amount, "0.1234567890123456789", false, false), "scale overflow rejected");
        Check((DateTime)ExcelImportValues.Parse(date, "61", true, false) == new DateTime(1900, 3, 1), "Excel date serial");
        DrawWindow(root, schema, plan);
        CheckDetailedErrors(root, template, schema, amount);
        return count;
    }

    private static void CheckExistingSql(string root, ImportTable table, ImportColumn code, ImportColumn amount)
    {
        string input = "00123'; SELECT 99;--";
        var key = code with { Name = "key]name" };
        var rows = new[]
        {
            new ImportRow(2, new Dictionary<int, object> { [key.Id] = input }),
            new ImportRow(5331, new Dictionary<int, object> { [key.Id] = DBNull.Value })
        };
        using (var command = SqlTableImport.ExistingCheckCommand(null, table, new[] { key }, rows))
        {
            Check(command.CommandText.Contains("[key]]name]=@v0 COLLATE Chinese_PRC_CI_AS")
                && !command.CommandText.Contains("COLLATE ["), "text unique key uses a bare literal collation token");
            Check(command.CommandText.Contains("FROM [test]]schema].[导入测试]")
                && command.CommandText.Contains("SELECT 5331 AS ExcelRow")
                && command.CommandText.Contains("[key]]name] IS NULL"),
                "unique key check retains identifier quoting, source row numbers and SQL null semantics");
            Check(command.Parameters.Count == 1 && (string)command.Parameters[0].Value == input
                && !command.CommandText.Contains(input), "unique key values remain bound parameters");
            File.WriteAllText(Path.Combine(root, "unique-key-generated.sql"), command.CommandText);
        }
        foreach (string collation in new[] { "SQL_Latin1_General_CP1_CI_AS", "Latin1_General_100_CI_AS_SC_UTF8" })
        {
            using var command = SqlTableImport.ExistingCheckCommand(null, table,
                new[] { key with { Collation = collation } }, rows);
            Check(command.CommandText.Contains("COLLATE " + collation), "supported literal collation: " + collation);
        }
        foreach (string collation in new[] { "Chinese_PRC_CI_AS; SELECT 99", "[Chinese_PRC_CI_AS]", "Chinese_PRC_CI_AS\n", "中文", new string('A', 129) })
            Reject(() => SqlTableImport.ExistingCheckCommand(null, table,
                new[] { key with { Collation = collation } }, rows).Dispose(), "unsafe or unsupported metadata collation");
        var compositeRows = Enumerable.Range(2, 100).Select(number => new ImportRow(number,
            new Dictionary<int, object>
            {
                [key.Id] = "ITEM" + number,
                [amount.Id] = SqlDecimal.Parse("12345678901234567890.123456789012345678")
            })).ToArray();
        using (var command = SqlTableImport.ExistingCheckCommand(null, table, new[] { key, amount }, compositeRows))
        {
            Check(command.Parameters.Count == 200 && command.CommandText.Split(" UNION ALL ").Length == 100
                && command.CommandText.Contains("[金额]=@v199") && !command.CommandText.Contains("ITEM"),
                "composite key batch binds each row separately without embedding data");
            var parameter = command.Parameters[1];
            Check(parameter.SqlDbType == SqlDbType.Decimal && parameter.Precision == 38 && parameter.Scale == 18
                && parameter.Value is SqlDecimal, "unique key check preserves exact wide-decimal parameters");
        }
        using (var command = SqlTableImport.ExistingCheckCommand(null, table, new[] { amount }, new[] { compositeRows[0] }))
            Check(!command.CommandText.Contains("COLLATE") && command.Parameters.Count == 1,
                "numeric unique key does not add a collation");
    }

    private static void CheckMetadataCompatibility(string root)
    {
        var basic = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string name in "object_id,name,schema_id,create_date,is_ms_shipped".Split(',')) basic.Add("tables." + name);
        foreach (string name in "object_id,column_id,name,system_type_id,max_length,precision,scale,is_nullable,default_object_id,collation_name,is_identity,is_computed".Split(','))
            basic.Add("columns." + name);
        string[] optional = { "tables.is_memory_optimized", "tables.is_external", "tables.is_filetable", "tables.temporal_type",
            "columns.generated_always_type", "columns.is_hidden", "columns.encryption_type" };
        // Check every combination: partial feature availability must never reference an absent column.
        bool combinations = true;
        for (int mask = 0; mask < 128; mask++)
        {
            var available = new HashSet<string>(basic, StringComparer.OrdinalIgnoreCase);
            for (int bit = 0; bit < optional.Length; bit++) if ((mask & (1 << bit)) != 0) available.Add(optional[bit]);
            string sql = SqlTableImport.SchemaSql(available);
            for (int bit = 0; bit < optional.Length; bit++)
            {
                string reference = (optional[bit].StartsWith("tables.") ? "t." : "c.") + optional[bit].Split('.')[1];
                combinations &= sql.Contains(reference) == ((mask & (1 << bit)) != 0);
            }
        }
        Check(combinations, "all 128 catalog feature combinations reference only available system columns");
        string older = SqlTableImport.SchemaSql(basic);
        Check(!older.Contains("CONCAT(") && older.Contains("c.is_identity=1 OR c.is_computed=1 OR c.system_type_id=189")
            && older.Contains("CONVERT(int,0)"), "older metadata keeps identity/rowversion exclusion without modern functions");
        var modern = new HashSet<string>(basic, StringComparer.OrdinalIgnoreCase);
        modern.UnionWith(optional);
        string current = SqlTableImport.SchemaSql(modern);
        Check(current.Contains("t.is_memory_optimized=1") && current.Contains("t.temporal_type=1")
            && current.Contains("c.generated_always_type<>0") && current.Contains("c.is_hidden=1")
            && current.Contains("c.encryption_type IS NULL"), "modern table and generated/encrypted column protections retained");
        foreach (string sql in new[] { older, current })
            Check(sql.Contains("VIEW DEFINITION") && sql.Contains("sys.triggers") && sql.Contains("i.is_unique=1")
                && sql.Contains("@id") && sql.Contains("@schema"), "adaptive schema preserves permission, trigger and unique-index checks");
        Reject(() => SqlTableImport.SchemaSql(new HashSet<string>()), "unavailable catalog fails closed");
        var incomplete = new HashSet<string>(basic);
        incomplete.Remove("columns.is_identity");
        Reject(() => SqlTableImport.SchemaSql(incomplete), "incomplete required metadata fails closed");
        File.WriteAllText(Path.Combine(root, "schema-older-catalog.sql"), older);
        File.WriteAllText(Path.Combine(root, "schema-modern-catalog.sql"), current);

        const string secret = "fixture;!credential";
        string cs = "Server=localhost;Database=Fixture;User ID=test;Password=\"" + secret + "\"";
        var importer = new SqlTableImport(cs, 2);
        string detail = importer.DescribeSqlError(207, 12, "Invalid column name 'is_hidden'. " + cs);
        Check(detail.Contains("207") && detail.Contains("12") && detail.Contains("is_hidden")
            && detail.Contains("无效列"), "database issue includes number, line and invalid system column");
        Check(!detail.Contains(cs) && !detail.Contains(secret), "SQL diagnostic omits connection string and password");
        string encoded = importer.DescribeSqlError(102, 2, Uri.EscapeDataString(secret) + " pwd=hidden;");
        Check(!encoded.Contains(Uri.EscapeDataString(secret)) && !encoded.Contains("hidden"), "SQL diagnostic redacts encoded and key-value passwords");
        using var form = new ExcelImportForm(cs, 2, _ => { }, false);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        typeof(ExcelImportForm).GetMethod("AddDatabaseError", flags).Invoke(form, new object[] { detail });
        typeof(ExcelImportForm).GetMethod("ShowPreview", flags).Invoke(form, null);
        typeof(ExcelImportForm).GetMethod("RefreshActions", flags).Invoke(form, null);
        var report = (Button)typeof(ExcelImportForm).GetField("report", flags).GetValue(form);
        var commit = (Button)typeof(ExcelImportForm).GetField("commit", flags).GetValue(form);
        var plan = (ImportPlan)typeof(ExcelImportForm).GetField("plan", flags).GetValue(form);
        Check(report.Enabled && !commit.Enabled && plan.Issues.Single().Reason.Contains("is_hidden"),
            "template-stage database failures can be exported and never enable import");
        string path = Path.Combine(root, "数据库错误报告.csv");
        plan.WriteReport(path);
        Check(File.ReadAllText(path).Contains("is_hidden") && !File.ReadAllText(path).Contains(secret),
            "database error report contains sanitized missing-column detail");
        form.Show();
        Application.DoEvents();
        using var bitmap = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
        bitmap.Save(Path.Combine(root, "excel-metadata-error.png"));
        form.Hide();
    }

    private static void CheckTemplateAvailability(string root, ImportSchema schema, ImportPlan validPlan)
    {
        using var form = new ExcelImportForm("Server=localhost;Database=Fixture;Integrated Security=true", 2, _ => { }, false);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = typeof(ExcelImportForm);
        var tables = (ComboBox)type.GetField("tables", flags).GetValue(form);
        var file = (TextBox)type.GetField("file", flags).GetValue(form);
        var template = (Button)type.GetField("template", flags).GetValue(form);
        tables.Items.Add(schema.Table);
        tables.SelectedIndex = 0;
        file.Text = Path.Combine(root, "filled-import.xlsx");
        type.GetMethod("ResetPreview", flags).Invoke(form, null);
        Check(template.Enabled && Equals(tables.SelectedItem, schema.Table) && file.Text.Length > 0,
            "template stays available after choosing an import file and resetting preview");
        type.GetMethod("AddDatabaseError", flags).Invoke(form, new object[] { "SQL Server 错误 207。Invalid column name 'is_hidden'." });
        type.GetMethod("ShowPreview", flags).Invoke(form, null);
        type.GetMethod("RefreshActions", flags).Invoke(form, null);
        Check(template.Enabled, "template stays available after failed validation");
        type.GetMethod("ResetPreview", flags).Invoke(form, null);
        type.GetField("plan", flags).SetValue(form, validPlan);
        type.GetField("checkedSchema", flags).SetValue(form, schema);
        type.GetMethod("ShowPreview", flags).Invoke(form, null);
        type.GetMethod("RefreshActions", flags).Invoke(form, null);
        Check(template.Enabled, "template stays available after valid preview");
        using (var running = new CancellationTokenSource())
        {
            type.GetField("running", flags).SetValue(form, running);
            type.GetMethod("RefreshActions", flags).Invoke(form, null);
            Check(!template.Enabled, "template disabled only during an active operation");
            type.GetField("running", flags).SetValue(form, null);
            type.GetMethod("RefreshActions", flags).Invoke(form, null);
            Check(template.Enabled, "template restored after operation completes");
        }
        Check(ExcelImportForm.TemplateFileName(schema.Table, file.Text).Contains("_空白模板_")
            && ExcelImportForm.TemplateFileName(schema.Table, "").EndsWith("_导入模板.xlsx"),
            "selected data file gets a separate blank-template default name");
        Check(ExcelImportForm.TemplateIsImportFile(Path.Combine(root, "sub", "..", "FILLED-IMPORT.xlsx"), file.Text)
            && !ExcelImportForm.TemplateIsImportFile(Path.Combine(root, "blank.xlsx"), file.Text)
            && !ExcelImportForm.TemplateIsImportFile(file.Text, ""), "selected import file protected with normalized case-insensitive paths");
        tables.SelectedIndex = -1;
        type.GetMethod("RefreshActions", flags).Invoke(form, null);
        ((System.Threading.Tasks.Task)type.GetMethod("Download", flags).Invoke(form, null)).GetAwaiter().GetResult();
        Check(template.Enabled && ((Label)type.GetField("result", flags).GetValue(form)).Text.Contains("请先选择目标表"),
            "missing target table gives guidance instead of an unclickable template action");
    }

    private static SheetData Data(SpreadsheetDocument document)
    {
        var workbook = document.WorkbookPart;
        var sheet = workbook.Workbook.GetFirstChild<Sheets>().Elements<Sheet>().First();
        return ((WorksheetPart)workbook.GetPartById(sheet.Id.Value)).Worksheet.GetFirstChild<SheetData>();
    }

    private static Cell TextCell(string reference, string value) => new(new InlineString(new Text(value)))
    { CellReference = reference, DataType = CellValues.InlineString };

    private static void CheckDetailedErrors(string root, string template, ImportSchema schema, ImportColumn amount)
    {
        string path = Path.Combine(root, "大量错误.xlsx");
        File.Copy(template, path, true);
        using (var document = SpreadsheetDocument.Open(path, true))
        {
            var data = Data(document);
            foreach (var row in data.Elements<Row>().Skip(1).ToArray()) row.Remove();
            for (uint number = 2; number <= 5331; number++)
            {
                var row = new Row { RowIndex = number };
                row.Append(TextCell("A" + number, "ITEM" + number),
                    TextCell("B" + number, "bad-value"), TextCell("C" + number, "2026-11-23"));
                data.Append(row);
            }
        }
        var result = ExcelImportWorkbook.Read(path, schema, CancellationToken.None);
        Check(result.DataRows == 5330 && result.IssueCount == 5330 && !result.Valid,
            "more than 2000 issues retain details and count all rows");
        Check(result.Issues[0].Row == 2 && result.Issues[0].Column == amount.Name
            && result.Issues[0].Expected == "decimal(38,18)" && result.Issues[0].Actual == "bad-value",
            "issue includes source row, column, target type and original value");
        Check(!result.Issues.Any(issue => issue.Row == 0),
            "5330 rows are within the raised limit while field errors remain visible");
        string csv = Path.Combine(root, "大量错误报告.csv");
        result.WriteReport(csv);
        Check(File.ReadAllLines(csv).Length == 5331 && File.ReadAllText(csv).Contains("bad-value"),
            "CSV exports all retained details beyond the grid limit");
        using (var document = SpreadsheetDocument.Open(path, true))
            foreach (var row in Data(document).Elements<Row>().Skip(1))
                row.Elements<Cell>().ElementAt(1).InlineString.Text.Text = "1.25";
        var previouslyOversized = ExcelImportWorkbook.Read(path, schema, CancellationToken.None);
        Check(previouslyOversized.DataRows == 5330 && previouslyOversized.Rows.Count == 5330
            && previouslyOversized.IssueCount == 0 && previouslyOversized.Valid,
            "5330 valid rows pass as one file");
        using (var document = SpreadsheetDocument.Open(path, true))
        {
            var data = Data(document);
            for (uint number = 5332; number <= 50002; number++)
            {
                var row = new Row { RowIndex = number };
                row.Append(TextCell("A" + number, "ITEM" + number),
                    TextCell("B" + number, "1.25"), TextCell("C" + number, "2026-11-23"));
                data.Append(row);
            }
        }
        var tooManyValid = ExcelImportWorkbook.Read(path, schema, CancellationToken.None);
        Check(tooManyValid.DataRows == 50001 && tooManyValid.Rows.Count == 50000
            && tooManyValid.IssueCount == 1 && !tooManyValid.Valid
            && tooManyValid.Issues[0].Reason.Contains("50000"), "50001 rows retain a precise limit error and block import");
        using (var document = SpreadsheetDocument.Open(path, true))
            foreach (var row in Data(document).Elements<Row>().Where(row => row.RowIndex.Value > 50001).ToArray())
                row.Remove();
        var atLimit = ExcelImportWorkbook.Read(path, schema, CancellationToken.None);
        Check(atLimit.DataRows == 50000 && atLimit.Rows.Count == 50000 && atLimit.Valid,
            "exactly 50000 valid rows pass through the workbook entry point");
        var capped = new ImportPlan { DataRows = 1 };
        capped.Rows.Add(new ImportRow(2, new Dictionary<int, object>()));
        for (int index = 0; index < ImportPlan.MaxRetainedIssues + 2; index++)
            capped.AddIssue(new ImportIssue(2, "field", "problem"));
        Check(capped.Issues.Count == ImportPlan.MaxRetainedIssues
            && capped.IssueCount == ImportPlan.MaxRetainedIssues + 2 && !capped.Valid
            && capped.IssueSummary.Contains("另有 2 项"), "retention cap keeps true issue count and blocks writes");
        var formula = new ImportPlan();
        formula.AddIssue(new ImportIssue(2, "field", "reason", "nvarchar(30)", "=1+1"));
        formula.WriteReport(Path.Combine(root, "错误报告公式防护.csv"));
        Check(File.ReadAllText(Path.Combine(root, "错误报告公式防护.csv")).Contains("'=1+1"),
            "original value previews retain CSV formula protection");
        using var form = new ExcelImportForm("Server=localhost;Database=Fixture;Integrated Security=true", 2, _ => { }, false);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        typeof(ExcelImportForm).GetField("plan", flags).SetValue(form, result);
        typeof(ExcelImportForm).GetMethod("ShowPreview", flags).Invoke(form, null);
        typeof(ExcelImportForm).GetMethod("RefreshActions", flags).Invoke(form, null);
        var grid = (DataGridView)typeof(ExcelImportForm).GetField("grid", flags).GetValue(form);
        var report = (Button)typeof(ExcelImportForm).GetField("report", flags).GetValue(form);
        var commit = (Button)typeof(ExcelImportForm).GetField("commit", flags).GetValue(form);
        Check(grid.Rows.Count == 2000 && grid.Columns.Count == 5 && report.Enabled && !commit.Enabled,
            "large error plan displays grid and enables report while import stays disabled");
        form.Show();
        Application.DoEvents();
        using var bitmap = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
        bitmap.Save(Path.Combine(root, "excel-import-errors.png"));
        form.Hide();
    }

    private static void DrawWindow(string root, ImportSchema schema, ImportPlan plan)
    {
        using var form = new ExcelImportForm("Server=localhost;Database=Fixture;Integrated Security=true", 2, _ => { }, false);
        var type = typeof(ExcelImportForm);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var commit = (Button)type.GetField("commit", flags).GetValue(form);
        Check(!commit.Enabled, "normal entry starts with write disabled");
        Check(commit.BackColor.GetBrightness() > .8f, "disabled import action uses a light background");
        form.Show();
        Application.DoEvents();
        using (var disabled = new Bitmap(form.Width, form.Height))
        {
            form.DrawToBitmap(disabled, new Rectangle(Point.Empty, disabled.Size));
            disabled.Save(Path.Combine(root, "excel-import-disabled.png"));
        }
        var tables = (ComboBox)type.GetField("tables", flags).GetValue(form);
        tables.Items.Add(schema.Table);
        tables.SelectedIndex = 0;
        ((Label)type.GetField("connection", flags).GetValue(form)).Text = "已连接   local-test / Fixture   ·   1 张可见表";
        ((TextBox)type.GetField("file", flags).GetValue(form)).Text = "导入已填写测试.xlsx";
        type.GetField("checkedSchema", flags).SetValue(form, schema);
        type.GetField("plan", flags).SetValue(form, plan);
        type.GetMethod("ShowPreview", flags).Invoke(form, null);
        type.GetMethod("RefreshActions", flags).Invoke(form, null);
        Check(commit.Enabled, "validated and permitted plan enables confirmation");
        Check(commit.ForeColor == System.Drawing.Color.White && commit.BackColor.GetBrightness() < .5f,
            "active import action uses white text on dark blue");
        Application.DoEvents();
        using var bitmap = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
        bitmap.Save(Path.Combine(root, "excel-import-window.png"));
        form.Hide();
    }
}
