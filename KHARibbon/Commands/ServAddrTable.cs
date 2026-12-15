// SERVADDRTABLE - Create service address list tables from Excel
// C# (AutoCAD / Civil 3D .NET) conversion of the "Create Service Address Tables from Excel" KHA script
// (KH_CUSTTABLE, Create Service Address Tables from Excel_v2).
// Imports customer service addresses from an Excel workbook (.xlsx), splits them into sheet-sized table sections,
// and creates "<sheet number> SERVICE ADDRESS LIST" layouts with two sections side by side per sheet. Each table is
// sized to the area you pick, tagged with XData (KH_CUSTTABLE) so later runs can find and rebuild it, and linked
// back to its Excel rows with a data link when possible. Sheet number / sheet title attributes in the title block
// are filled in. Every step is logged next to the drawing.
//
// COMMANDS:
//   SERVADDRTABLE          - run the command
//   SERVADDRTABLESETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = no questions: the worksheet, starting sheet number and capacity take their defaults, and the
//   Yes/No questions take the answers set under Default Answers (Continue defaults to No, so set it to Yes to run
//   without stopping at the plan). The Excel file dialog and the two corner picks are still shown.
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the SERVADDRTABLE command, the SERVADDRTABLESETTINGS command and the options unique
// to SERVADDRTABLE (ServAddrTableSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\ServAddrTableSettings.json
//
// HOW TO USE:
//   1. Save the drawing, then open the paper-space layout to use as the first sheet (it is renamed, and copied
//      for the next sheets).
//   2. Pick the Excel file (.xlsx) in the dialog, then the worksheet by number (default = Default Worksheet).
//   3. If customer tables already exist and the customer count changed, confirm the rebuild (default No).
//   4. Starting sheet number (default = the number in the current layout's name); it must end in digits.
//   5. Pick the lower-left, then the upper-right corner of the table area.
//   6. Maximum customers per section (default = the calculated capacity).
//   7. Add new sheets to a sheet set? (default No - the import itself is not done, only logged).
//   8. If two tables do not fit side by side: Gap (default, shrink the gap) or Continue.
//   9. Review the plan (rows, sections, sheets, layout names) and answer Continue? Yes (default No).
//  10. If title block fields are Sheet Set fields, choose whether to replace them with plain text (default No).
//      Esc at a prompt cancels.
//
// NOTES:
//   - The sheet's data is read from columns G to AC (23 columns): headers in row 5, customers from row 6 down to the
//     first blank row. This layout is fixed in the code (column widths, the data-link range G5:AC, row numbers).
//   - Table Layer, Text Style Name and Table Style Name must exist; if one is missing the command stops and returns its name.
//   - Street-address text (column M) that is too wide is shrunk down to Min Text Height; other too-wide values are
//     reported as TEXT MAY NOT FIT. The street column widens up to Max Street Width to fit the longest address.
//   - Excel display formats are read from the file itself; unusual formats may show differently.
//   - Sheet set import is not performed. The log (Log File Name) is appended to on each run.
//   - The XData app name and data-link names stay "KH_CUSTTABLE" on purpose, so tables made by the script are
//     still found and rebuilt by SERVADDRTABLE.
//
// The code inside Execute() is carried over from the script almost line for line (same steps, prompts,
// checks, log and report).

#nullable disable

using System;
using System.ComponentModel;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using Exception = System.Exception;

[assembly: CommandClass(typeof(KHARibbon.ServAddrTableCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (SERVADDRTABLE)
    // =====================================================================
    public class ServAddrTableCommand
    {
        // Opens the universal settings window with the SERVADDRTABLE options
        [CommandMethod("SERVADDRTABLESETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<ServAddrTableSettings>();

        [CommandMethod("SERVADDRTABLE", CommandFlags.Modal)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            Editor ed = doc.Editor;
            string message;
            try
            {
                message = Execute(doc);
            }
            catch (System.Exception ex)
            {
                message = "SERVADDRTABLE error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(message)) ed.WriteMessage("\n" + message + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with SERVADDRTABLESETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            ServAddrTableSettings S = ServAddrTableSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "SERVADDRTABLE cancelled.";
            string TableLayer         = S.TableLayer ?? "";          // layer for the tables (must exist)
            string TextStyleName      = S.TextStyleName ?? "";       // text style for the table cells (must exist)
            string TableStyleName     = S.TableStyleName ?? "";      // table style (must exist)
            string DefaultWorksheet   = S.DefaultWorksheet ?? "";    // worksheet offered by default
            string SheetTitle         = S.SheetTitle ?? "";          // text written to the title block's sheet title attribute
            string LayoutSuffix       = S.LayoutSuffix ?? "";        // layout name = sheet number + this
            double TextHeight         = S.TextHeight;                // cell text height
            double MinTextHeight      = S.MinTextHeight;             // smallest height street text is shrunk to
            double HeaderRowHeight    = S.HeaderRowHeight;           // header row height
            double DataRowHeight      = S.DataRowHeight;             // customer row height
            double CellMargin         = S.CellMargin;                // horizontal and vertical cell margins
            double DefaultColumnWidth = S.DefaultColumnWidth;        // width of the narrow columns (wider columns are set in the code)
            double MaxStreetWidth     = S.MaxStreetWidth;            // street column can widen up to this to fit addresses
            double AreaAllowance      = S.AreaAllowance;             // height kept free in the picked area when working out capacity
            double TableGap           = S.TableGap;                  // gap between the two tables on a sheet
            double MinTableGap        = S.MinTableGap;               // smallest gap used when you answer Gap
            string LogFileName        = string.IsNullOrWhiteSpace(S.LogFileName) ? "CustTable_log.txt" : S.LogFileName; // log file, saved in the drawing's folder (appended)
            string DefaultRebuild       = S.DefaultRebuild ? "Yes" : "No";        // default at "Rebuild customer tables...?"
            string DefaultSheetSet      = S.DefaultSheetSet ? "Yes" : "No";       // default at "Add new sheets to a sheet set?"
            string DefaultFit           = S.DefaultFit.ToString();                // default at "Tables don't fit. [Gap/Continue]"
            string DefaultContinue      = S.DefaultContinue ? "Yes" : "No";       // default at "Continue?" after the plan
            string DefaultReuseLayout   = S.DefaultReuseLayout ? "Yes" : "No";    // default at "Layout ... exists. Reuse it?"
            string DefaultReplaceFields = S.DefaultReplaceFields ? "Yes" : "No";  // default at "Replace Sheet Set fields with literal values?"
            bool   PromptForAnswers     = S.PromptUser;                           // false = every question takes its default answer
            // ---------------------------------------------------------------------------

            Editor ed = doc.Editor;
            Database db = doc.Database;
            if (presetUsed.Length > 0) ed.WriteMessage("\nSERVADDRTABLE: preset \"" + presetUsed + "\".");
            if (!PromptForAnswers) ed.WriteMessage("\nSERVADDRTABLE: Prompt User is off - every question takes its default answer.");


            // ======================= HELPER FUNCTIONS =======================
            string ReadPart(System.IO.Compression.ZipArchive archive, string path)
            {
                System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry(path);
                if (entry == null) return "";
                using (System.IO.Stream stream = entry.Open())
                using (System.IO.StreamReader reader = new System.IO.StreamReader(stream))
                    return reader.ReadToEnd();
            }

            string ColumnName(int number)
            {
                string name = "";
                while (number > 0)
                {
                    number--;
                    name = (char)('A' + number % 26) + name;
                    number /= 26;
                }
                return name;
            }

            string CleanData(string value)
            {
                value = System.Text.RegularExpressions.Regex.Replace(value, @"\\[Pp]|\r|\n", " ");
                return System.Text.RegularExpressions.Regex.Replace(value, @"[ \t]+", " ").Trim();
            }

            string CellValue(
                System.Xml.Linq.XElement cell,
                System.Xml.Linq.XNamespace ns,
                System.Collections.Generic.List<string> shared,
                System.Collections.Generic.List<int> formatIds,
                System.Collections.Generic.Dictionary<int, string> formats,
                bool date1904)
            {
                if (cell == null) return "";
                string kind = (string)cell.Attribute("t") ?? "";
                if (kind == "inlineStr")
                {
                    System.Text.StringBuilder inline = new System.Text.StringBuilder();
                    foreach (System.Xml.Linq.XElement text in cell.Descendants(ns + "t"))
                        inline.Append(text.Value);
                    return inline.ToString();
                }

                string raw = (string)cell.Element(ns + "v") ?? "";
                if (kind == "s")
                {
                    if (int.TryParse(raw, out int index) && index >= 0 && index < shared.Count)
                        return shared[index];
                    return raw;
                }
                if (kind == "b") return raw == "1" ? "TRUE" : "FALSE";
                if (kind == "e" || kind == "str") return raw;
                if (!double.TryParse(raw, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double number))
                    return raw;

                int styleIndex;
                if (!int.TryParse((string)cell.Attribute("s"), out styleIndex) ||
                    styleIndex < 0 || styleIndex >= formatIds.Count)
                    return raw;

                int formatId = formatIds[styleIndex];
                string format;
                if (!formats.TryGetValue(formatId, out format))
                {
                    if (formatId == 14 || formatId == 15 || formatId == 16 || formatId == 17 ||
                        formatId == 22)
                    {
                        double serial = date1904 ? number + 1462 : number;
                        return System.DateTime.FromOADate(serial).ToString(
                            formatId == 22 ? "M/d/yy H:mm" : "M/d/yy",
                            System.Globalization.CultureInfo.InvariantCulture);
                    }
                    if (formatId == 9 || formatId == 10)
                        return (number * 100).ToString(formatId == 10 ? "F2" : "F0",
                            System.Globalization.CultureInfo.InvariantCulture) + "%";
                    if (formatId == 1 || formatId == 3)
                        return number.ToString(formatId == 3 ? "N0" : "F0",
                            System.Globalization.CultureInfo.InvariantCulture);
                    if (formatId == 2 || formatId == 4)
                        return number.ToString(formatId == 4 ? "N2" : "F2",
                            System.Globalization.CultureInfo.InvariantCulture);
                    return raw;
                }

                format = format.Split(';')[number < 0 && format.Contains(";") ? 1 : 0];
                string simple = System.Text.RegularExpressions.Regex.Replace(format, @"\[[^\]]*\]", "");
                if (System.Text.RegularExpressions.Regex.IsMatch(simple, @"^[0#,\.\s]+%$"))
                {
                    int decimalPoint = simple.IndexOf('.');
                    int decimals = decimalPoint < 0 ? 0 :
                        System.Text.RegularExpressions.Regex.Match(simple.Substring(decimalPoint + 1), @"^0+").Length;
                    return (number * 100).ToString("F" + decimals,
                        System.Globalization.CultureInfo.InvariantCulture) + "%";
                }

                if (System.Text.RegularExpressions.Regex.IsMatch(simple, @"^[0#,\.\s]+$"))
                {
                    int decimalPoint = simple.IndexOf('.');
                    int decimals = decimalPoint < 0 ? 0 :
                        System.Text.RegularExpressions.Regex.Match(simple.Substring(decimalPoint + 1), @"^0+").Length;
                    bool grouped = simple.IndexOf(',') >= 0;
                    string picture = (grouped ? "N" : "F") + decimals;
                    string displayed = number.ToString(picture, System.Globalization.CultureInfo.InvariantCulture);
                    int minimumDigits = System.Text.RegularExpressions.Regex.Matches(
                        decimalPoint < 0 ? simple : simple.Substring(0, decimalPoint), "0").Count;
                    if (!grouped && decimals == 0 && number >= 0 && number == System.Math.Truncate(number))
                        displayed = number.ToString(new string('0', System.Math.Max(1, minimumDigits)),
                            System.Globalization.CultureInfo.InvariantCulture);
                    return displayed;
                }

                string mask = simple.Replace("\"", "");
                if (number >= 0 && number == System.Math.Truncate(number) &&
                    System.Text.RegularExpressions.Regex.IsMatch(mask, @"^[0#\(\)\-\s\+]+$") &&
                    System.Text.RegularExpressions.Regex.Matches(mask, "0").Count >= 2)
                {
                    string digits = number.ToString("F0", System.Globalization.CultureInfo.InvariantCulture);
                    int places = System.Text.RegularExpressions.Regex.Matches(mask, "0").Count;
                    digits = digits.PadLeft(places, '0');
                    int next = 0;
                    System.Text.StringBuilder displayed = new System.Text.StringBuilder();
                    foreach (char character in mask)
                    {
                        if (character == '0' || character == '#')
                        {
                            if (next < digits.Length) displayed.Append(digits[next++]);
                        }
                        else displayed.Append(character);
                    }
                    return displayed.ToString();
                }

                return raw;
            }

            double EstimatedWidth(string text, double height)
            {
                double units = 0;
                foreach (char character in text)
                {
                    if (character == ' ') units += 0.35;
                    else if ("ilI1.,:;|'".IndexOf(character) >= 0) units += 0.37;
                    else if ("MW@#%".IndexOf(character) >= 0) units += 0.9;
                    else units += 0.62;
                }
                return units * height;
            }

            bool IsCustomerTable(Autodesk.AutoCAD.DatabaseServices.DBObject obj)
            {
                using (ResultBuffer data = obj.GetXDataForApplication("KH_CUSTTABLE"))
                    return data != null;
            }

            string Ask(string message, string defaultValue)
            {
                if (!PromptForAnswers) return defaultValue;      // Prompt User off: every question takes its default answer
                PromptStringOptions options = new PromptStringOptions(
                    "\n" + message + (defaultValue.Length == 0 ? ": " : " <" + defaultValue + ">: "));
                options.AllowSpaces = true;
                PromptResult result = ed.GetString(options);
                if (result.Status == PromptStatus.None) return defaultValue;
                if (result.Status != PromptStatus.OK) return "";
                return string.IsNullOrWhiteSpace(result.StringResult)
                    ? defaultValue : result.StringResult.Trim();
            }

            bool Yes(string answer)
            {
                return answer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase);
            }

            string NormalTag(string tag)
            {
                return System.Text.RegularExpressions.Regex.Replace(
                    tag ?? "", @"[\s_]", "").ToUpperInvariant();
            }

            string AttributeRole(AttributeReference attribute)
            {
                string tag = NormalTag(attribute.Tag);
                string text = attribute.TextString ?? "";
                if (tag == "SHEETNUMBER" || tag == "SHEETNO" ||
                    text.IndexOf("AcSm Sheet.Number", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CurrentSheetNumber", System.StringComparison.OrdinalIgnoreCase) >= 0)
                    return "NUMBER";
                if (tag == "SHEETTITLE" || tag == "TITLE" ||
                    text.IndexOf("AcSm Sheet.Title", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CurrentSheetTitle", System.StringComparison.OrdinalIgnoreCase) >= 0)
                    return "TITLE";
                return "";
            }

            bool IsSheetField(string text)
            {
                return text.IndexOf("AcSm Sheet.", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CurrentSheetNumber", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CurrentSheetTitle", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.Contains("%<");
            }

            Autodesk.AutoCAD.DatabaseServices.Table MakeTable(
                int count,
                int firstCustomer,
                bool temporary,
                string[] headers,
                int[] rotations,
                System.Collections.Generic.List<string[]> customers,
                double[] widths,
                ObjectId layerId,
                ObjectId styleId,
                ObjectId textStyleId,
                System.Collections.Generic.List<string> reductions,
                System.Collections.Generic.List<string> fitWarnings)
            {
                Autodesk.AutoCAD.DatabaseServices.Table table =
                    new Autodesk.AutoCAD.DatabaseServices.Table();
                table.SetDatabaseDefaults();
                table.LayerId = layerId;
                table.TableStyle = styleId;
                table.IsTitleSuppressed = true;
                table.SetSize(count + 1, 23);
                table.Position = new Point3d(0, 0, 0);
                table.HorizontalCellMargin = CellMargin;
                table.VerticalCellMargin = CellMargin;

                for (int column = 0; column < 23; column++)
                    table.SetColumnWidth(column, widths[column]);

                for (int row = 0; row <= count; row++)
                {
                    table.SetRowHeight(row, row == 0 ? HeaderRowHeight : DataRowHeight);
                    for (int column = 0; column < 23; column++)
                    {
                        string value = "";
                        if (row == 0)
                            value = headers[column].Replace("\r\n", "\\P")
                                .Replace("\r", "\\P").Replace("\n", "\\P");
                        else if (firstCustomer + row - 1 < customers.Count)
                            value = customers[firstCustomer + row - 1][column];

                        table.Cells[row, column].TextString = value;
                        table.Cells[row, column].TextStyleId = textStyleId;
                        table.Cells[row, column].Alignment = CellAlignment.MiddleCenter;

                        double height = TextHeight;
                        if (row > 0 && value.Length > 0 &&
                            EstimatedWidth(value, height) + 0.06 > widths[column])
                        {
                            if (column == 6)
                            {
                                while (height > MinTextHeight + 0.0001 &&
                                    EstimatedWidth(value, height) + 0.06 > widths[column])
                                    height = System.Math.Max(MinTextHeight, height - 0.001);

                                if (!temporary && height < TextHeight - 0.0001)
                                    reductions.Add("TEXT REDUCED | Excel row " +
                                        (firstCustomer + row + 5) + " | column M | value " +
                                        value + " | height " + height.ToString("F3",
                                        System.Globalization.CultureInfo.InvariantCulture));
                            }

                            if (!temporary && EstimatedWidth(value, height) + 0.06 > widths[column])
                                fitWarnings.Add("TEXT MAY NOT FIT | Excel row " +
                                    (firstCustomer + row + 5) + " | column " +
                                    ColumnName(column + 7) + " | value " + value);
                        }
                        table.Cells[row, column].TextHeight = height;

                        if (row == 0)
                        {
                            int rotation = rotations[column];
                            double degrees = rotation == 255 ? 90 :
                                rotation <= 90 ? rotation : -(rotation - 90);
                            table.Cells[row, column].Contents[0].Rotation =
                                degrees * System.Math.PI / 180.0;
                        }
                    }
                }

                table.GenerateLayout();
                table.SetRowHeight(0, HeaderRowHeight);
                for (int row = 1; row <= count; row++)
                    table.SetRowHeight(row, DataRowHeight);
                table.GenerateLayout();
                return table;
            }

            // ======================= 1. CHECKS: LAYER, TEXT STYLE, TABLE STYLE =======================
            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";
            if (string.IsNullOrWhiteSpace(db.Filename))
                return "Save the drawing before running SERVADDRTABLE.";

            ObjectId layerId;
            ObjectId textStyleId;
            ObjectId tableStyleId;
            using (Transaction check = db.TransactionManager.StartTransaction())
            {
                LayerTable layers = (LayerTable)check.GetObject(db.LayerTableId, OpenMode.ForRead);
                if (!layers.Has(TableLayer)) return TableLayer;
                layerId = layers[TableLayer];

                TextStyleTable textStyles =
                    (TextStyleTable)check.GetObject(db.TextStyleTableId, OpenMode.ForRead);
                if (!textStyles.Has(TextStyleName)) return TextStyleName;
                textStyleId = textStyles[TextStyleName];

                DBDictionary tableStyles =
                    (DBDictionary)check.GetObject(db.TableStyleDictionaryId, OpenMode.ForRead);
                if (!tableStyles.Contains(TableStyleName)) return TableStyleName;
                tableStyleId = tableStyles.GetAt(TableStyleName);
            }

            string logPath = System.IO.Path.Combine(
                System.IO.Path.GetDirectoryName(db.Filename), LogFileName);
            System.Text.StringBuilder report = new System.Text.StringBuilder();

            using (System.IO.StreamWriter log =
                new System.IO.StreamWriter(logPath, true, new System.Text.UTF8Encoding(false)))
            {
                log.AutoFlush = true;
                log.WriteLine("SERVADDRTABLE | " + System.DateTime.Now.ToString(
                    "yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture));

                // ======================= 2. PICK AND READ THE EXCEL WORKBOOK =======================
                string excelFile;
                using (System.Windows.Forms.OpenFileDialog dialog =
                    new System.Windows.Forms.OpenFileDialog())
                {
                    dialog.Title = "Select customer Excel file";
                    dialog.Filter = "Excel workbooks (*.xlsx)|*.xlsx";
                    if (dialog.ShowDialog() != System.Windows.Forms.DialogResult.OK)
                        return "Cancelled.";
                    excelFile = dialog.FileName;
                }

                System.Xml.Linq.XNamespace ns =
                    "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                System.Xml.Linq.XNamespace relNs =
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                System.Xml.Linq.XNamespace pkgNs =
                    "http://schemas.openxmlformats.org/package/2006/relationships";

                System.Collections.Generic.List<string> shared =
                    new System.Collections.Generic.List<string>();
                System.Collections.Generic.List<string> sheetNames =
                    new System.Collections.Generic.List<string>();
                System.Collections.Generic.List<string> sheetPaths =
                    new System.Collections.Generic.List<string>();
                System.Collections.Generic.List<int> formatIds =
                    new System.Collections.Generic.List<int>();
                System.Collections.Generic.List<int> styleRotations =
                    new System.Collections.Generic.List<int>();
                System.Collections.Generic.Dictionary<int, string> formats =
                    new System.Collections.Generic.Dictionary<int, string>();
                System.Collections.Generic.List<string[]> customers =
                    new System.Collections.Generic.List<string[]>();
                string[] headers = new string[23];
                int[] rotations = new int[23];
                string worksheetName;

                using (System.IO.Compression.ZipArchive archive =
                    System.IO.Compression.ZipFile.OpenRead(excelFile))
                {
                    string workbookXml = ReadPart(archive, "xl/workbook.xml");
                    string relationshipXml = ReadPart(archive, "xl/_rels/workbook.xml.rels");
                    if (workbookXml.Length == 0 || relationshipXml.Length == 0)
                        return "Invalid XLSX workbook.";

                    System.Xml.Linq.XDocument workbook =
                        System.Xml.Linq.XDocument.Parse(workbookXml);
                    System.Xml.Linq.XDocument relationships =
                        System.Xml.Linq.XDocument.Parse(relationshipXml);
                    System.Collections.Generic.Dictionary<string, string> targets =
                        new System.Collections.Generic.Dictionary<string, string>();

                    foreach (System.Xml.Linq.XElement relationship in
                        relationships.Descendants(pkgNs + "Relationship"))
                    {
                        string id = (string)relationship.Attribute("Id") ?? "";
                        string target = (string)relationship.Attribute("Target") ?? "";
                        if (id.Length > 0 && target.Length > 0) targets[id] = target;
                    }

                    foreach (System.Xml.Linq.XElement sheet in workbook.Descendants(ns + "sheet"))
                    {
                        string id = (string)sheet.Attribute(relNs + "id") ?? "";
                        if (!targets.ContainsKey(id)) continue;
                        string target = targets[id].Replace('\\', '/').TrimStart('/');
                        string path = target.StartsWith("xl/", System.StringComparison.OrdinalIgnoreCase)
                            ? target : "xl/" + target;
                        sheetNames.Add((string)sheet.Attribute("name") ?? "");
                        sheetPaths.Add(path);
                    }
                    if (sheetNames.Count == 0) return "NO WORKSHEETS FOUND";

                    System.Text.StringBuilder sheetList = new System.Text.StringBuilder();
                    int defaultIndex = 0;
                    for (int index = 0; index < sheetNames.Count; index++)
                    {
                        sheetList.AppendLine((index + 1) + ". " + sheetNames[index]);
                        if (sheetNames[index].Equals(DefaultWorksheet,
                            System.StringComparison.OrdinalIgnoreCase))
                            defaultIndex = index;
                    }
                    ed.WriteMessage("\nWorksheets:\n" + sheetList.ToString());

                    string sheetChoice = Ask("Worksheet number", (defaultIndex + 1).ToString());
                    if (!int.TryParse(sheetChoice, out int selectedSheet) ||
                        selectedSheet < 1 || selectedSheet > sheetNames.Count)
                        return "Invalid worksheet number.";
                    worksheetName = sheetNames[selectedSheet - 1];

                    string sharedXml = ReadPart(archive, "xl/sharedStrings.xml");
                    if (sharedXml.Length > 0)
                    {
                        System.Xml.Linq.XDocument sharedDocument =
                            System.Xml.Linq.XDocument.Parse(sharedXml);
                        foreach (System.Xml.Linq.XElement item in sharedDocument.Descendants(ns + "si"))
                        {
                            System.Text.StringBuilder text = new System.Text.StringBuilder();
                            foreach (System.Xml.Linq.XElement part in item.Descendants(ns + "t"))
                                text.Append(part.Value);
                            shared.Add(text.ToString());
                        }
                    }

                    string stylesXml = ReadPart(archive, "xl/styles.xml");
                    if (stylesXml.Length > 0)
                    {
                        System.Xml.Linq.XDocument styles =
                            System.Xml.Linq.XDocument.Parse(stylesXml);
                        foreach (System.Xml.Linq.XElement format in styles.Descendants(ns + "numFmt"))
                            if (int.TryParse((string)format.Attribute("numFmtId"), out int id))
                                formats[id] = (string)format.Attribute("formatCode") ?? "";

                        System.Xml.Linq.XElement xfs = null;
                        foreach (System.Xml.Linq.XElement candidate in styles.Descendants(ns + "cellXfs"))
                        {
                            xfs = candidate;
                            break;
                        }
                        if (xfs != null)
                            foreach (System.Xml.Linq.XElement xf in xfs.Elements(ns + "xf"))
                            {
                                int.TryParse((string)xf.Attribute("numFmtId"), out int formatId);
                                formatIds.Add(formatId);
                                int rotation = 0;
                                System.Xml.Linq.XElement alignment = xf.Element(ns + "alignment");
                                if (alignment != null)
                                    int.TryParse((string)alignment.Attribute("textRotation"), out rotation);
                                styleRotations.Add(rotation);
                            }
                    }

                    bool date1904 = false;
                    foreach (System.Xml.Linq.XElement properties in workbook.Descendants(ns + "workbookPr"))
                    {
                        string setting = (string)properties.Attribute("date1904") ?? "";
                        date1904 = setting == "1" ||
                            setting.Equals("true", System.StringComparison.OrdinalIgnoreCase);
                        break;
                    }

                    string worksheetXml = ReadPart(archive, sheetPaths[selectedSheet - 1]);
                    if (worksheetXml.Length == 0) return "Worksheet XML could not be read.";
                    System.Xml.Linq.XDocument worksheet =
                        System.Xml.Linq.XDocument.Parse(worksheetXml);
                    System.Collections.Generic.Dictionary<string, System.Xml.Linq.XElement> cells =
                        new System.Collections.Generic.Dictionary<string, System.Xml.Linq.XElement>(
                            System.StringComparer.OrdinalIgnoreCase);
                    foreach (System.Xml.Linq.XElement cell in worksheet.Descendants(ns + "c"))
                    {
                        string reference = (string)cell.Attribute("r") ?? "";
                        if (reference.Length > 0 && !cells.ContainsKey(reference))
                            cells.Add(reference, cell);
                    }

                    for (int column = 0; column < 23; column++)
                    {
                        System.Xml.Linq.XElement cell;
                        cells.TryGetValue(ColumnName(column + 7) + "5", out cell);
                        headers[column] = CellValue(
                            cell, ns, shared, formatIds, formats, date1904);
                        if (cell != null &&
                            int.TryParse((string)cell.Attribute("s"), out int styleIndex) &&
                            styleIndex >= 0 && styleIndex < styleRotations.Count)
                            rotations[column] = styleRotations[styleIndex];
                    }

                    for (int row = 6; ; row++)
                    {
                        string[] values = new string[23];
                        bool nonblank = false;
                        for (int column = 0; column < 23; column++)
                        {
                            System.Xml.Linq.XElement cell;
                            cells.TryGetValue(ColumnName(column + 7) + row, out cell);
                            string value = CellValue(
                                cell, ns, shared, formatIds, formats, date1904);
                            if (!string.IsNullOrWhiteSpace(value)) nonblank = true;
                            values[column] = CleanData(value);
                        }
                        if (!nonblank) break;
                        customers.Add(values);
                    }
                }

                if (customers.Count == 0) return "NO CUSTOMER ROWS FOUND";

                // ======================= 3. FIND EXISTING CUSTOMER TABLES =======================
                System.Collections.Generic.List<ObjectId> oldTables =
                    new System.Collections.Generic.List<ObjectId>();
                System.Collections.Generic.HashSet<string> oldLayoutNames =
                    new System.Collections.Generic.HashSet<string>(
                        System.StringComparer.OrdinalIgnoreCase);
                int previousCount = -1;

                using (Transaction scan = db.TransactionManager.StartTransaction())
                {
                    DBDictionary layouts =
                        (DBDictionary)scan.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                    foreach (DBDictionaryEntry entry in layouts)
                    {
                        Layout layout = (Layout)scan.GetObject(entry.Value, OpenMode.ForRead);
                        if (layout.ModelType) continue;
                        BlockTableRecord space =
                            (BlockTableRecord)scan.GetObject(layout.BlockTableRecordId, OpenMode.ForRead);
                        foreach (ObjectId id in space)
                        {
                            Autodesk.AutoCAD.DatabaseServices.Table table =
                                scan.GetObject(id, OpenMode.ForRead) as
                                    Autodesk.AutoCAD.DatabaseServices.Table;
                            if (table == null || !IsCustomerTable(table)) continue;
                            oldTables.Add(id);
                            oldLayoutNames.Add(layout.LayoutName);
                            using (ResultBuffer xdata =
                                table.GetXDataForApplication("KH_CUSTTABLE"))
                            {
                                TypedValue[] values = xdata.AsArray();
                                if (previousCount < 0 && values.Length > 5 &&
                                    values[5].TypeCode == 1071)
                                    previousCount = System.Convert.ToInt32(values[5].Value);
                            }
                        }
                    }
                }

                string countNotice = "";
                if (previousCount >= 0 && previousCount != customers.Count)
                {
                    countNotice = "CUSTOMER COUNT CHANGED: previous " + previousCount +
                        ", current " + customers.Count + ". Tables must be rebuilt.";
                    ed.WriteMessage("\n" + countNotice);
                    if (!Yes(Ask("Rebuild customer tables and sheet distribution? [Yes/No]", DefaultRebuild)))
                        return countNotice + "\nRebuild cancelled.";
                }

                // ======================= 4. SHEET NUMBER, TABLE AREA AND CAPACITY =======================
                string initialLayout = LayoutManager.Current.CurrentLayout;
                if (initialLayout.Equals("Model", System.StringComparison.OrdinalIgnoreCase))
                    return "Select a paper-space layout before running SERVADDRTABLE.";

                System.Text.RegularExpressions.Match initialMatch =
                    System.Text.RegularExpressions.Regex.Match(initialLayout,
                        @"^(.*?)(\d+)(?:" + System.Text.RegularExpressions.Regex.Escape(LayoutSuffix) + ")?$",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                string defaultSheet = initialMatch.Success
                    ? initialMatch.Groups[1].Value + initialMatch.Groups[2].Value : "";
                string startingSheet = Ask("Starting sheet number:", defaultSheet);
                System.Text.RegularExpressions.Match numberMatch =
                    System.Text.RegularExpressions.Regex.Match(startingSheet, @"^(.*?)(\d+)$");
                if (!numberMatch.Success ||
                    !int.TryParse(numberMatch.Groups[2].Value, out int firstNumber))
                    return "Starting sheet number must end in digits.";

                string prefix = numberMatch.Groups[1].Value;
                int digitCount = numberMatch.Groups[2].Length;
                string SheetNumber(int index) =>
                    prefix + (firstNumber + index).ToString().PadLeft(digitCount, '0');
                string LayoutName(int index) =>
                    SheetNumber(index) + LayoutSuffix;

                PromptPointResult lower =
                    ed.GetPoint("\nPick the lower-left corner of the table area: ");
                if (lower.Status != PromptStatus.OK) return "Cancelled.";
                PromptCornerOptions corner = new PromptCornerOptions(
                    "\nPick the upper-right corner of the table area: ", lower.Value);
                PromptPointResult upper = ed.GetCorner(corner);
                if (upper.Status != PromptStatus.OK) return "Cancelled.";
                if (upper.Value.X <= lower.Value.X || upper.Value.Y <= lower.Value.Y)
                    return "The table area must extend right and up from its lower-left corner.";

                double areaWidth = upper.Value.X - lower.Value.X;
                double areaHeight = upper.Value.Y - lower.Value.Y;
                int calculated =
                    (int)System.Math.Floor((areaHeight - AreaAllowance - HeaderRowHeight) / DataRowHeight);
                if (calculated < 1)
                    return "The picked area is too short for a header and one customer.";

                double[] widths = new double[23];
                for (int column = 0; column < widths.Length; column++)
                    widths[column] = DefaultColumnWidth;
                widths[0] = 1.45;
                widths[5] = 0.35;
                widths[6] = 1.80;
                widths[11] = 0.35;
                widths[19] = 1.30;
                widths[20] = 0.35;
                widths[21] = 0.35;
                widths[22] = 1.30;

                double widestStreet = 0;
                foreach (string[] customer in customers)
                    widestStreet = System.Math.Max(
                        widestStreet, EstimatedWidth(customer[6], TextHeight) + 0.06);
                while (widths[6] + 0.0001 < widestStreet && widths[6] < MaxStreetWidth - 0.0001)
                    widths[6] = System.Math.Min(MaxStreetWidth, widths[6] + 0.10);

                double nominalWidth = 0;
                foreach (double width in widths) nominalWidth += width;

                System.Collections.Generic.List<string> temporaryNotes =
                    new System.Collections.Generic.List<string>();

                while (calculated > 0)
                {
                    ObjectId temporaryId;
                    using (Transaction create = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts =
                            (DBDictionary)create.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                        Layout layout = (Layout)create.GetObject(
                            layouts.GetAt(initialLayout), OpenMode.ForRead);
                        BlockTableRecord space = (BlockTableRecord)create.GetObject(
                            layout.BlockTableRecordId, OpenMode.ForWrite);
                        Autodesk.AutoCAD.DatabaseServices.Table temporary =
                            MakeTable(calculated, 0, true, headers, rotations, customers,
                                widths, layerId, tableStyleId, textStyleId,
                                temporaryNotes, temporaryNotes);
                        space.AppendEntity(temporary);
                        create.AddNewlyCreatedDBObject(temporary, true);
                        temporaryId = temporary.ObjectId;
                        create.Commit();
                    }

                    double committedHeight;
                    using (Transaction measure = db.TransactionManager.StartTransaction())
                    {
                        Autodesk.AutoCAD.DatabaseServices.Table temporary =
                            (Autodesk.AutoCAD.DatabaseServices.Table)measure.GetObject(
                                temporaryId, OpenMode.ForRead);
                        Extents3d extents = temporary.GeometricExtents;
                        committedHeight = extents.MaxPoint.Y - extents.MinPoint.Y;
                    }
                    using (Transaction erase = db.TransactionManager.StartTransaction())
                    {
                        Autodesk.AutoCAD.DatabaseServices.Table temporary =
                            (Autodesk.AutoCAD.DatabaseServices.Table)erase.GetObject(
                                temporaryId, OpenMode.ForWrite);
                        temporary.Erase();
                        erase.Commit();
                    }

                    if (committedHeight <= areaHeight + 0.0001) break;
                    calculated--;
                }

                if (calculated < 1)
                    return "The committed header and one customer row do not fit the picked area.";

                string requestedCapacity = Ask(
                    "Calculated capacity is " + calculated +
                    " customers per section. Maximum customers per section", calculated.ToString());
                if (!int.TryParse(requestedCapacity, out int capacity) ||
                    capacity < 1 || capacity > calculated)
                    return "Maximum customers per section must be between 1 and " +
                        calculated + ".";

                string sheetSetAnswer = Ask("Add new sheets to a sheet set? [Yes/No]", DefaultSheetSet);
                if (!Yes(sheetSetAnswer) &&
                    !sheetSetAnswer.Equals("No", System.StringComparison.OrdinalIgnoreCase))
                    return "Please answer Yes or No.";

                int sections = (customers.Count + capacity - 1) / capacity;
                int sheets = (sections + 1) / 2;
                double gap = TableGap;
                if (2 * nominalWidth + gap > areaWidth)
                {
                    ed.WriteMessage("\nTables don't fit. Needed width: " +
                        (2 * nominalWidth + gap).ToString("F3") +
                        "; available width: " + areaWidth.ToString("F3") + ".");
                    string fitAnswer = Ask("Tables don't fit. [Gap/Continue]", DefaultFit);
                    if (fitAnswer.Equals("Gap", System.StringComparison.OrdinalIgnoreCase))
                        gap = System.Math.Max(MinTableGap, areaWidth - 2 * nominalWidth);
                    else if (!fitAnswer.Equals("Continue",
                        System.StringComparison.OrdinalIgnoreCase))
                        return "Cancelled.";
                }

                // ======================= 5. PLAN AND CONFIRM =======================
                System.Text.StringBuilder plan = new System.Text.StringBuilder();
                plan.AppendLine("SERVADDRTABLE PLAN");
                plan.AppendLine("Customer rows: " + customers.Count);
                plan.AppendLine("Customers per section: " + capacity);
                plan.AppendLine("Sections: " + sections);
                plan.AppendLine("Sheets: " + sheets);
                for (int index = 0; index < sheets; index++)
                    plan.AppendLine(LayoutName(index));

                ed.WriteMessage("\n" + plan.ToString());
                if (!Yes(Ask("Continue? [Yes/No]", DefaultContinue)))
                    return plan.ToString() + "Cancelled; no customer tables were created.";

                report.AppendLine(plan.ToString().TrimEnd());
                report.AppendLine("Excel file: " + excelFile);
                report.AppendLine("Worksheet: " + worksheetName);
                report.AppendLine("Specified column widths total: " + nominalWidth.ToString("F3"));
                if (countNotice.Length > 0) report.AppendLine(countNotice);

                System.Collections.Generic.HashSet<string> requiredLayouts =
                    new System.Collections.Generic.HashSet<string>(
                        System.StringComparer.OrdinalIgnoreCase);
                for (int index = 0; index < sheets; index++)
                    requiredLayouts.Add(LayoutName(index));

                foreach (string oldLayout in oldLayoutNames)
                    if (!requiredLayouts.Contains(oldLayout) &&
                        oldLayout.EndsWith(LayoutSuffix,
                            System.StringComparison.OrdinalIgnoreCase))
                        log.WriteLine("LAYOUT NO LONGER REQUIRED: " + oldLayout);

                if (Yes(sheetSetAnswer))
                {
                    string sheetSetPath = "";
                    using (System.Windows.Forms.OpenFileDialog dialog =
                        new System.Windows.Forms.OpenFileDialog())
                    {
                        dialog.Title = "Select the sheet set DST file";
                        dialog.Filter = "Sheet sets (*.dst)|*.dst";
                        if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                            sheetSetPath = dialog.FileName;
                    }
                    string status = sheetSetPath.Length == 0
                        ? "SHEET SET IMPORT NOT COMPLETED - no DST selected"
                        : "SHEET SET IMPORT NOT COMPLETED | " + sheetSetPath;
                    log.WriteLine(status);
                    report.AppendLine(status);
                }

                using (Transaction register = db.TransactionManager.StartTransaction())
                {
                    RegAppTable applications =
                        (RegAppTable)register.GetObject(db.RegAppTableId, OpenMode.ForRead);
                    if (!applications.Has("KH_CUSTTABLE"))
                    {
                        applications.UpgradeOpen();
                        RegAppTableRecord record = new RegAppTableRecord();
                        record.Name = "KH_CUSTTABLE";
                        applications.Add(record);
                        register.AddNewlyCreatedDBObject(record, true);
                    }
                    register.Commit();
                }

                // ======================= 6. BUILD LAYOUTS, TABLES AND DATA LINKS =======================
                foreach (ObjectId id in oldTables)
                {
                    using (Transaction remove = db.TransactionManager.StartTransaction())
                    {
                        Autodesk.AutoCAD.DatabaseServices.DBObject obj =
                            remove.GetObject(id, OpenMode.ForWrite, true);
                        if (!obj.IsErased && IsCustomerTable(obj)) obj.Erase();
                        remove.Commit();
                    }
                }

                string sourceLayout = initialLayout;
                bool askedAboutFields = false;
                bool replaceFields = false;
                string modifiedDate = System.IO.File.GetLastWriteTime(excelFile).ToString("o");
                System.Collections.Generic.List<string> createdLayouts =
                    new System.Collections.Generic.List<string>();
                System.Collections.Generic.List<int> expectedTables =
                    new System.Collections.Generic.List<int>();

                for (int sheetIndex = 0; sheetIndex < sheets; sheetIndex++)
                {
                    string layoutName = LayoutName(sheetIndex);
                    bool exists;
                    using (Transaction lookup = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts = (DBDictionary)lookup.GetObject(
                            db.LayoutDictionaryId, OpenMode.ForRead);
                        exists = layouts.Contains(layoutName);
                    }

                    if (exists && !layoutName.Equals(sourceLayout,
                        System.StringComparison.OrdinalIgnoreCase))
                    {
                        if (!Yes(Ask("Layout " + layoutName +
                            " exists. Reuse it? [Yes/No]", DefaultReuseLayout)))
                            return report.ToString() + "Stopped: existing layout was not reused.";
                    }
                    else if (!exists)
                    {
                        if (sheetIndex == 0)
                            LayoutManager.Current.RenameLayout(sourceLayout, layoutName);
                        else
                            LayoutManager.Current.CopyLayout(sourceLayout, layoutName);
                    }

                    sourceLayout = layoutName;
                    createdLayouts.Add(layoutName);
                    int numberOfTables = System.Math.Min(2, sections - sheetIndex * 2);
                    expectedTables.Add(numberOfTables);

                    using (Transaction cleanup = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts = (DBDictionary)cleanup.GetObject(
                            db.LayoutDictionaryId, OpenMode.ForRead);
                        Layout layout = (Layout)cleanup.GetObject(
                            layouts.GetAt(layoutName), OpenMode.ForRead);
                        BlockTableRecord space = (BlockTableRecord)cleanup.GetObject(
                            layout.BlockTableRecordId, OpenMode.ForRead);
                        foreach (ObjectId id in space)
                        {
                            Autodesk.AutoCAD.DatabaseServices.Table copied =
                                cleanup.GetObject(id, OpenMode.ForRead) as
                                    Autodesk.AutoCAD.DatabaseServices.Table;
                            if (copied != null && IsCustomerTable(copied))
                            {
                                copied.UpgradeOpen();
                                copied.Erase();
                            }
                        }
                        cleanup.Commit();
                    }

                    bool foundField = false;
                    using (Transaction inspect = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts = (DBDictionary)inspect.GetObject(
                            db.LayoutDictionaryId, OpenMode.ForRead);
                        Layout layout = (Layout)inspect.GetObject(
                            layouts.GetAt(layoutName), OpenMode.ForRead);
                        BlockTableRecord space = (BlockTableRecord)inspect.GetObject(
                            layout.BlockTableRecordId, OpenMode.ForRead);
                        foreach (ObjectId id in space)
                        {
                            BlockReference block =
                                inspect.GetObject(id, OpenMode.ForRead) as BlockReference;
                            if (block == null) continue;
                            foreach (ObjectId attributeId in block.AttributeCollection)
                            {
                                AttributeReference attribute =
                                    inspect.GetObject(attributeId, OpenMode.ForRead) as
                                        AttributeReference;
                                if (attribute != null && AttributeRole(attribute).Length > 0 &&
                                    IsSheetField(attribute.TextString ?? ""))
                                    foundField = true;
                            }
                        }
                    }

                    if (foundField && !askedAboutFields)
                    {
                        replaceFields = Yes(Ask(
                            "Sheet Set fields cannot be updated. Replace Sheet Number and Sheet Title fields with literal values? [Yes/No]",
                            DefaultReplaceFields));
                        askedAboutFields = true;
                    }

                    using (Transaction attributes = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts = (DBDictionary)attributes.GetObject(
                            db.LayoutDictionaryId, OpenMode.ForRead);
                        Layout layout = (Layout)attributes.GetObject(
                            layouts.GetAt(layoutName), OpenMode.ForRead);
                        BlockTableRecord space = (BlockTableRecord)attributes.GetObject(
                            layout.BlockTableRecordId, OpenMode.ForRead);
                        foreach (ObjectId id in space)
                        {
                            BlockReference block =
                                attributes.GetObject(id, OpenMode.ForRead) as BlockReference;
                            if (block == null) continue;
                            foreach (ObjectId attributeId in block.AttributeCollection)
                            {
                                AttributeReference attribute =
                                    attributes.GetObject(attributeId, OpenMode.ForRead) as
                                        AttributeReference;
                                if (attribute == null) continue;
                                string role = AttributeRole(attribute);
                                if (role.Length == 0) continue;
                                if (IsSheetField(attribute.TextString ?? "") && !replaceFields)
                                    continue;
                                attribute.UpgradeOpen();
                                attribute.TextString = role == "NUMBER"
                                    ? SheetNumber(sheetIndex) : SheetTitle;
                            }
                        }
                        attributes.Commit();
                    }

                    if (foundField && !replaceFields)
                        log.WriteLine("SHEET INFORMATION NOT UPDATED - ADD LAYOUT TO SSM | " +
                            layoutName);

                    System.Collections.Generic.List<ObjectId> tableIds =
                        new System.Collections.Generic.List<ObjectId>();

                    for (int slot = 0; slot < numberOfTables; slot++)
                    {
                        int sectionIndex = sheetIndex * 2 + slot;
                        int firstCustomer = sectionIndex * capacity;
                        int count = System.Math.Min(capacity, customers.Count - firstCustomer);
                        System.Collections.Generic.List<string> reductions =
                            new System.Collections.Generic.List<string>();
                        System.Collections.Generic.List<string> fitWarnings =
                            new System.Collections.Generic.List<string>();

                        using (Transaction build = db.TransactionManager.StartTransaction())
                        {
                            DBDictionary layouts = (DBDictionary)build.GetObject(
                                db.LayoutDictionaryId, OpenMode.ForRead);
                            Layout layout = (Layout)build.GetObject(
                                layouts.GetAt(layoutName), OpenMode.ForRead);
                            BlockTableRecord space = (BlockTableRecord)build.GetObject(
                                layout.BlockTableRecordId, OpenMode.ForWrite);
                            Autodesk.AutoCAD.DatabaseServices.Table table =
                                MakeTable(count, firstCustomer, false, headers, rotations,
                                    customers, widths, layerId, tableStyleId, textStyleId,
                                    reductions, fitWarnings);
                            space.AppendEntity(table);
                            build.AddNewlyCreatedDBObject(table, true);
                            table.XData = new ResultBuffer(
                                new TypedValue(1001, "KH_CUSTTABLE"),
                                new TypedValue(1000, excelFile),
                                new TypedValue(1000, worksheetName),
                                new TypedValue(1000, SheetNumber(sheetIndex)),
                                new TypedValue(1000, (sectionIndex + 1).ToString()),
                                new TypedValue(1071, customers.Count),
                                new TypedValue(1000, modifiedDate));
                            tableIds.Add(table.ObjectId);
                            build.Commit();
                        }

                        foreach (string reduction in reductions)
                        {
                            log.WriteLine(reduction);
                            report.AppendLine(reduction);
                        }
                        foreach (string warning in fitWarnings)
                        {
                            log.WriteLine(warning);
                            report.AppendLine(warning);
                        }

                        bool linked = false;
                        string linkError = "";
                        try
                        {
                            using (Transaction linkTransaction =
                                db.TransactionManager.StartTransaction())
                            {
                                Autodesk.AutoCAD.DatabaseServices.Table table =
                                    (Autodesk.AutoCAD.DatabaseServices.Table)
                                        linkTransaction.GetObject(tableIds[slot], OpenMode.ForWrite);
                                DataLink link = new DataLink();
                                link.Name = "KH_CUSTTABLE_" +
                                    System.Guid.NewGuid().ToString("N");
                                link.DataAdapterId = "AcExcel";
                                link.ConnectionString = excelFile + "!" + worksheetName +
                                    "!G5:AC" + (firstCustomer + count + 5);
                                ObjectId linkId = db.DataLinkManager.AddDataLink(link);
                                linkTransaction.AddNewlyCreatedDBObject(link, true);
                                table.SetDataLink(0, 0, linkId, false);
                                table.UpdateDataLink(
                                    0, 0, UpdateDirection.SourceToData,
                                    UpdateOption.SkipFormat |
                                    UpdateOption.OverwriteContentModifiedAfterUpdate);
                                table.SetRowHeight(0, HeaderRowHeight);
                                for (int row = 1; row <= count; row++)
                                    table.SetRowHeight(row, DataRowHeight);
                                table.GenerateLayout();
                                linkTransaction.Commit();
                                linked = true;
                            }
                        }
                        catch (System.Exception exception)
                        {
                            linkError = exception.ToString();
                            log.WriteLine("DATA LINK FAILED | " + layoutName +
                                " | section " + (sectionIndex + 1) + " | " + linkError);
                        }

                        string status = linked ? "LINKED" : "STATIC - NOT LINKED";
                        log.WriteLine("SECTION " + (sectionIndex + 1) + " | " + layoutName +
                            " | Excel rows " + (firstCustomer + 6) + "-" +
                            (firstCustomer + count + 5) + " | customers " +
                            count + " | " + status);
                        report.AppendLine("Section " + (sectionIndex + 1) +
                            " | customers " + count + " | " + status);
                    }

                    using (Transaction position = db.TransactionManager.StartTransaction())
                    {
                        System.Collections.Generic.List<Autodesk.AutoCAD.DatabaseServices.Table> tables =
                            new System.Collections.Generic.List<Autodesk.AutoCAD.DatabaseServices.Table>();
                        System.Collections.Generic.List<Extents3d> extents =
                            new System.Collections.Generic.List<Extents3d>();
                        foreach (ObjectId id in tableIds)
                        {
                            Autodesk.AutoCAD.DatabaseServices.Table table =
                                (Autodesk.AutoCAD.DatabaseServices.Table)position.GetObject(
                                    id, OpenMode.ForWrite);
                            tables.Add(table);
                            extents.Add(table.GeometricExtents);
                        }

                        double leftWidth =
                            extents[0].MaxPoint.X - extents[0].MinPoint.X;
                        double leftHeight =
                            extents[0].MaxPoint.Y - extents[0].MinPoint.Y;
                        double rightWidth = numberOfTables == 2
                            ? extents[1].MaxPoint.X - extents[1].MinPoint.X : 0;
                        double rightHeight = numberOfTables == 2
                            ? extents[1].MaxPoint.Y - extents[1].MinPoint.Y : 0;
                        double combinedWidth = leftWidth +
                            (numberOfTables == 2 ? gap + rightWidth : 0);
                        double targetLeft =
                            (lower.Value.X + upper.Value.X - combinedWidth) / 2.0;
                        double targetTop =
                            (lower.Value.Y + upper.Value.Y +
                            System.Math.Max(leftHeight, rightHeight)) / 2.0;

                        for (int slot = 0; slot < tables.Count; slot++)
                        {
                            double left = targetLeft +
                                (slot == 1 ? leftWidth + gap : 0);
                            tables[slot].TransformBy(Matrix3d.Displacement(
                                new Vector3d(left - extents[slot].MinPoint.X,
                                    targetTop - extents[slot].MaxPoint.Y, 0)));
                        }
                        position.Commit();
                    }

                    report.AppendLine(layoutName + " | " +
                        (numberOfTables == 2 ? "PAIR" : "SINGLE"));
                }

                // ======================= 7. VERIFY AND REPORT =======================
                for (int sheetIndex = 0; sheetIndex < createdLayouts.Count; sheetIndex++)
                {
                    string layoutName = createdLayouts[sheetIndex];
                    int taggedCount = 0;
                    string foundNumber = "";
                    string foundTitle = "";

                    using (Transaction verify = db.TransactionManager.StartTransaction())
                    {
                        DBDictionary layouts = (DBDictionary)verify.GetObject(
                            db.LayoutDictionaryId, OpenMode.ForRead);
                        Layout layout = (Layout)verify.GetObject(
                            layouts.GetAt(layoutName), OpenMode.ForRead);
                        BlockTableRecord space = (BlockTableRecord)verify.GetObject(
                            layout.BlockTableRecordId, OpenMode.ForRead);

                        foreach (ObjectId id in space)
                        {
                            Autodesk.AutoCAD.DatabaseServices.Table table =
                                verify.GetObject(id, OpenMode.ForRead) as
                                    Autodesk.AutoCAD.DatabaseServices.Table;
                            if (table != null && IsCustomerTable(table))
                            {
                                taggedCount++;
                                Extents3d ext = table.GeometricExtents;
                                int sectionNumber = sheetIndex * 2 + taggedCount;
                                string detail = layoutName + " | section " + sectionNumber +
                                    " | position " + ext.MinPoint +
                                    " | extents " + ext.MinPoint + " to " + ext.MaxPoint +
                                    " | rows " + table.NumRows +
                                    " | columns " + table.NumColumns +
                                    " | customers " + (table.NumRows - 1) +
                                    " | width " + (ext.MaxPoint.X - ext.MinPoint.X).ToString("F4") +
                                    " | height " + (ext.MaxPoint.Y - ext.MinPoint.Y).ToString("F4");
                                log.WriteLine(detail);
                                report.AppendLine(detail);

                                if (ext.MinPoint.X < lower.Value.X - 0.01 ||
                                    ext.MaxPoint.X > upper.Value.X + 0.01 ||
                                    ext.MinPoint.Y < lower.Value.Y - 0.01 ||
                                    ext.MaxPoint.Y > upper.Value.Y + 0.01)
                                    log.WriteLine("TABLE OUTSIDE SELECTED AREA | " +
                                        layoutName + " | section " + sectionNumber);

                                for (int row = 1; row < table.NumRows; row++)
                                {
                                    double actualHeight = table.Rows[row].Height;
                                    if (actualHeight > DataRowHeight + 0.0001)
                                        log.WriteLine("ROW HEIGHT ERROR | " + layoutName +
                                            " | " + sectionNumber + " | " + row +
                                            " | " + actualHeight.ToString("F4"));
                                }
                                continue;
                            }

                            BlockReference block =
                                verify.GetObject(id, OpenMode.ForRead) as BlockReference;
                            if (block == null) continue;
                            foreach (ObjectId attributeId in block.AttributeCollection)
                            {
                                AttributeReference attribute =
                                    verify.GetObject(attributeId, OpenMode.ForRead) as
                                        AttributeReference;
                                if (attribute == null) continue;
                                string role = AttributeRole(attribute);
                                if (role == "NUMBER") foundNumber = attribute.TextString ?? "";
                                if (role == "TITLE") foundTitle = attribute.TextString ?? "";
                            }
                        }
                    }

                    if (taggedCount != expectedTables[sheetIndex])
                    {
                        string missing = "TABLE MISSING ON " + layoutName;
                        ed.WriteMessage("\n" + missing);
                        log.WriteLine(missing);
                        report.AppendLine(missing);
                    }

                    log.WriteLine("SHEET VERIFIED | " + layoutName + " | " +
                        foundNumber + " | " + foundTitle);
                    bool sheetVerified =
                        foundNumber.Equals(SheetNumber(sheetIndex),
                            System.StringComparison.OrdinalIgnoreCase) &&
                        foundTitle.Equals(SheetTitle,
                            System.StringComparison.OrdinalIgnoreCase);
                    if (!sheetVerified)
                        log.WriteLine("SHEET FIELD UPDATE FAILED | " + layoutName +
                            " | expected " + SheetNumber(sheetIndex) +
                            " / " + SheetTitle + " | actual " +
                            foundNumber + " / " + foundTitle);
                    report.AppendLine(layoutName + " | sheet number " +
                        SheetNumber(sheetIndex) + " | title verification: " +
                        (sheetVerified ? "VERIFIED" : "NOT VERIFIED"));
                }

                report.AppendLine("Sheet-set imports and field-preserving sheet-set updates were not completed.");
                report.AppendLine("XLSX values were read from Open XML package parts; unsupported Excel display formats may differ.");
                report.AppendLine("Log: " + logPath);
            }

            // (Run prints the returned report on the command line)
            return report.ToString();
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO SERVADDRTABLE  (shown in the SERVADDRTABLESETTINGS window)
    // =====================================================================
    public class ServAddrTableSettings : KhaSettingsBase<ServAddrTableSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "SERVADDRTABLE";
        [JsonIgnore] public override string FileKey => "ServAddrTable";
        [JsonIgnore] public override string WindowTitle => "Service Address Tables Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 760;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "3. Table Sizes", "5. Log" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = no questions: worksheet, starting sheet and capacity take their defaults, and Yes/No questions take the Default Answers (set Continue to Yes to run without stopping). The Excel file and the two corners are still picked."
                : null;

        // ---------- Drawing ----------
        [Category("1. Drawing"), DisplayName("Table Layer"), Description("Layer for the tables. It must exist in the drawing.")]
        public string TableLayer { get; set; } = "C-ANNO";

        [Category("1. Drawing"), DisplayName("Text Style Name"), Description("Text style for the table cells. It must exist in the drawing.")]
        public string TextStyleName { get; set; } = "KHA-SIMPLEX";

        [Category("1. Drawing"), DisplayName("Table Style Name"), Description("Table style. It must exist in the drawing.")]
        public string TableStyleName { get; set; } = "Standard";

        // ---------- Sheets ----------
        [Category("2. Sheets"), DisplayName("Default Worksheet"), Description("Excel worksheet offered by default.")]
        public string DefaultWorksheet { get; set; } = "PREMISE TRACKER";

        [Category("2. Sheets"), DisplayName("Sheet Title"), Description("Text written to the title block's sheet title attribute.")]
        public string SheetTitle { get; set; } = "SERVICE ADDRESS LIST";

        [Category("2. Sheets"), DisplayName("Layout Suffix"), Description("Layout name = sheet number + this (include the leading space).")]
        public string LayoutSuffix { get; set; } = " SERVICE ADDRESS LIST";

        // ---------- Table sizes ----------
        [Category("3. Table Sizes"), DisplayName("Text Height"), Description("Cell text height.")]
        public double TextHeight { get; set; } = 0.08;

        [Category("3. Table Sizes"), DisplayName("Min Text Height"), Description("Smallest height street text is shrunk to.")]
        public double MinTextHeight { get; set; } = 0.065;

        [Category("3. Table Sizes"), DisplayName("Header Row Height"), Description("Header row height.")]
        public double HeaderRowHeight { get; set; } = 1.5;

        [Category("3. Table Sizes"), DisplayName("Data Row Height"), Description("Customer row height.")]
        public double DataRowHeight { get; set; } = 0.2267;

        [Category("3. Table Sizes"), DisplayName("Cell Margin"), Description("Horizontal and vertical cell margins.")]
        public double CellMargin { get; set; } = 0.03;

        [Category("3. Table Sizes"), DisplayName("Default Column Width"), Description("Width of the narrow columns (wider columns are set in the code).")]
        public double DefaultColumnWidth { get; set; } = 0.30;

        [Category("3. Table Sizes"), DisplayName("Max Street Width"), Description("The street column can widen up to this to fit addresses.")]
        public double MaxStreetWidth { get; set; } = 2.20;

        [Category("3. Table Sizes"), DisplayName("Area Allowance"), Description("Height kept free in the picked area when working out capacity.")]
        public double AreaAllowance { get; set; } = 0.30;

        [Category("3. Table Sizes"), DisplayName("Table Gap"), Description("Gap between the two tables on a sheet.")]
        public double TableGap { get; set; } = 1.0;

        [Category("3. Table Sizes"), DisplayName("Min Table Gap"), Description("Smallest gap used when you answer Gap.")]
        public double MinTableGap { get; set; } = 0.25;

        // ---------- Default answers ----------
        [Category("4. Default Answers"), DisplayName("Rebuild"), Description("Default answer to \"Rebuild customer tables and sheet distribution?\" when the customer count changed. Checked = Yes.")]
        public bool DefaultRebuild { get; set; } = false;

        [Category("4. Default Answers"), DisplayName("Sheet Set"), Description("Default answer to \"Add new sheets to a sheet set?\" (the import itself is only logged). Checked = Yes.")]
        public bool DefaultSheetSet { get; set; } = false;

        [Category("4. Default Answers"), DisplayName("Tables Don't Fit"), Description("Default answer when two tables don't fit side by side: Gap shrinks the gap, Continue keeps it.")]
        public ServAddrTableFit DefaultFit { get; set; } = ServAddrTableFit.Gap;

        [Category("4. Default Answers"), DisplayName("Continue"), Description("Default answer to \"Continue?\" after the plan is shown. Checked = Yes. Leave unchecked to always stop and review.")]
        public bool DefaultContinue { get; set; } = false;

        [Category("4. Default Answers"), DisplayName("Reuse Layout"), Description("Default answer to \"Layout ... exists. Reuse it?\". Checked = Yes.")]
        public bool DefaultReuseLayout { get; set; } = true;

        [Category("4. Default Answers"), DisplayName("Replace Fields"), Description("Default answer to \"Replace Sheet Number and Sheet Title fields with literal values?\". Checked = Yes.")]
        public bool DefaultReplaceFields { get; set; } = false;

        // ---------- Log ----------
        [Category("5. Log"), DisplayName("Log File Name"), Description("Log file, saved in the drawing's folder (appended each run).")]
        public string LogFileName { get; set; } = "CustTable_log.txt";

        // ---------- Help (SERVADDRTABLE part - preset/export help is added by the menu) ----------
        const string Help =
            "SERVADDRTABLE - Create service address list tables from Excel\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   SERVADDRTABLE           - Run the command\r\n" +
            "   SERVADDRTABLESETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Reads customer service addresses from an Excel workbook and builds\r\n" +
            "   \"<sheet> SERVICE ADDRESS LIST\" layouts with two tables per sheet,\r\n" +
            "   filling in the title block's sheet number and title.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Save the drawing and open the paper-space layout for sheet 1.\r\n" +
            "   2. Pick the Excel file, then the worksheet.\r\n" +
            "   3. Starting sheet number (Enter = from the layout name).\r\n" +
            "   4. Pick the lower-left and upper-right corners of the table area.\r\n" +
            "   5. Maximum customers per section (Enter = calculated capacity).\r\n" +
            "   6. Review the plan and answer Continue? Yes.\r\n" +
            "   7. Read the report on the command line. Esc cancels.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - The data is read from columns G to AC: headers in row 5,\r\n" +
            "     customers from row 6 down to the first blank row.\r\n" +
            "   - Run it again after the Excel file changes to rebuild the tables.\r\n";
    }

    public enum ServAddrTableFit
    {
        Gap = 0,
        Continue = 1
    }
}
