// KhaPresetExcel.cs - Export / import a settings preset as an Excel (.xlsx) file.
//
// Shared by every *Settings.cs window in the KHA Ribbon. No Excel install or extra
// NuGet package is needed - the .xlsx is written and read directly (it is a zip of XML).
//
// FILE LAYOUT (sheet "Preset"):
//   Row 1  KHA Ribbon Preset | <COMMAND>
//   Row 2  Preset Name       | <name>
//   Row 3  Settings Type     | <settings class, e.g. TextFlipSettings>
//   Row 5  Setting | Value | Description | Category | Key      <- header
//   Row 6+ one row per setting
//
//   Edit only the Value column. True/false and dropdown settings have an in-cell list.
//   "Key" is the internal setting name used to match rows on import - don't change it.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace KHARibbon
{
    internal static class KhaPresetExcel
    {
        const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string NsRel  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        // ---------- settings properties shown in the settings window ----------
        static List<PropertyInfo> SettingProps(Type t) =>
            t.GetProperties(BindingFlags.Public | BindingFlags.Instance)
             .Where(p => p.CanWrite && p.CanRead && p.GetCustomAttribute<CategoryAttribute>() != null)
             .OrderBy(p => p.GetCustomAttribute<CategoryAttribute>().Category)
             .ToList();

        static string EnumLabel(string name) => Regex.Replace(name, "(?<!^)([A-Z])", " $1");

        static string ValueText(PropertyInfo p, object v)
        {
            if (v == null) return "";
            if (p.PropertyType == typeof(bool)) return (bool)v ? "True" : "False";
            if (p.PropertyType.IsEnum) return EnumLabel(v.ToString());
            return Convert.ToString(v, CultureInfo.InvariantCulture) ?? "";
        }

        // Safe default file name: "TEXTFLIP - My Preset.xlsx"
        public static string SuggestFileName(string commandName, string presetName)
        {
            string raw = commandName + " - " + (string.IsNullOrWhiteSpace(presetName) ? "Preset" : presetName);
            foreach (char c in Path.GetInvalidFileNameChars()) raw = raw.Replace(c, '_');
            return raw + ".xlsx";
        }

        // =====================================================================
        //  EXPORT
        // =====================================================================
        public static void Export(string path, string commandName, string presetName, object settings)
        {
            Type t = settings.GetType();
            var props = SettingProps(t);

            var sheet = new StringBuilder();
            var validations = new List<string>();
            int r = 0;

            string Cell(string col, int row, string text, int style = 0) =>
                "<c r=\"" + col + row + "\" t=\"inlineStr\"" + (style > 0 ? " s=\"" + style + "\"" : "") +
                "><is><t xml:space=\"preserve\">" + Esc(text) + "</t></is></c>";

            void Row(params string[] cells)
            {
                r++;
                sheet.Append("<row r=\"").Append(r).Append("\">");
                foreach (string c in cells) if (c != null) sheet.Append(c);
                sheet.Append("</row>");
            }

            Row(Cell("A", 1, "KHA Ribbon Preset", 1), Cell("B", 1, commandName));
            Row(Cell("A", 2, "Preset Name", 1), Cell("B", 2, presetName ?? ""));
            Row(Cell("A", 3, "Settings Type", 1), Cell("B", 3, t.Name));
            Row();                                                               // row 4 blank
            Row(Cell("A", 5, "Setting", 1), Cell("B", 5, "Value", 1), Cell("C", 5, "Description", 1),
                Cell("D", 5, "Category", 1), Cell("E", 5, "Key", 1));

            foreach (PropertyInfo p in props)
            {
                int row = r + 1;
                string name = p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
                string desc = p.GetCustomAttribute<DescriptionAttribute>()?.Description ?? "";
                string cat  = p.GetCustomAttribute<CategoryAttribute>().Category;
                Row(Cell("A", row, name), Cell("B", row, ValueText(p, p.GetValue(settings))),
                    Cell("C", row, desc, 2), Cell("D", row, cat), Cell("E", row, p.Name));

                string list = null;
                if (p.PropertyType == typeof(bool)) list = "True,False";
                else if (p.PropertyType.IsEnum) list = string.Join(",", Enum.GetNames(p.PropertyType).Select(EnumLabel));
                if (list != null && list.Length < 250)
                    validations.Add("<dataValidation type=\"list\" allowBlank=\"1\" showErrorMessage=\"1\" sqref=\"B" + row +
                                    "\"><formula1>\"" + Esc(list) + "\"</formula1></dataValidation>");
            }

            string sheetXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<worksheet xmlns=\"" + NsMain + "\" xmlns:r=\"" + NsRel + "\">" +
                "<cols>" +
                "<col min=\"1\" max=\"1\" width=\"30\" customWidth=\"1\"/>" +
                "<col min=\"2\" max=\"2\" width=\"28\" customWidth=\"1\"/>" +
                "<col min=\"3\" max=\"3\" width=\"80\" customWidth=\"1\"/>" +
                "<col min=\"4\" max=\"4\" width=\"20\" customWidth=\"1\"/>" +
                "<col min=\"5\" max=\"5\" width=\"24\" customWidth=\"1\"/>" +
                "</cols>" +
                "<sheetData>" + sheet + "</sheetData>" +
                (validations.Count > 0
                    ? "<dataValidations count=\"" + validations.Count + "\">" + string.Concat(validations) + "</dataValidations>"
                    : "") +
                "</worksheet>";

            if (File.Exists(path)) File.Delete(path);
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                Add(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    "</Types>");
                Add(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");
                Add(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"" + NsMain + "\" xmlns:r=\"" + NsRel + "\">" +
                    "<sheets><sheet name=\"Preset\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                Add(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");
                Add(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"" + NsMain + "\">" +
                    "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font>" +
                    "<font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"3\">" +
                    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                    "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
                    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment wrapText=\"1\" vertical=\"top\"/></xf>" +
                    "</cellXfs>" +
                    "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
                    "</styleSheet>");
                Add(zip, "xl/worksheets/sheet1.xml", sheetXml);
            }
        }

        static void Add(ZipArchive zip, string name, string content)
        {
            var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            w.Write(content);
        }

        static string Esc(string s) =>
            (s ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

        // =====================================================================
        //  IMPORT
        //  Returns a new settings object (missing rows keep their defaults).
        //  Throws InvalidDataException with a readable message if the file is wrong.
        // =====================================================================
        public static object Import(string path, Type settingsType, out string presetName, List<string> warnings)
        {
            presetName = "";
            Dictionary<int, Dictionary<string, string>> rows = ReadFirstSheet(path);

            string Get(int row, string col) =>
                rows.TryGetValue(row, out var cells) && cells.TryGetValue(col, out var v) ? (v ?? "").Trim() : "";

            // ---- header info (label in A, value in B) ----
            string fileType = "";
            int headerRow = -1;
            var colOf = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (int rn in rows.Keys.OrderBy(k => k))
            {
                string a = Get(rn, "A");
                if (a.Equals("Preset Name", StringComparison.OrdinalIgnoreCase)) presetName = Get(rn, "B");
                else if (a.Equals("Settings Type", StringComparison.OrdinalIgnoreCase)) fileType = Get(rn, "B");

                if (headerRow < 0 && rows[rn].Values.Any(v => (v ?? "").Trim().Equals("Key", StringComparison.OrdinalIgnoreCase)))
                {
                    headerRow = rn;
                    foreach (var kv in rows[rn]) colOf[(kv.Value ?? "").Trim()] = kv.Key;
                }
            }

            if (headerRow < 0 || !colOf.ContainsKey("Key") || !colOf.ContainsKey("Value"))
                throw new InvalidDataException("This file is not a KHA Ribbon preset (no Key / Value header row found).");

            if (fileType.Length > 0 && !fileType.Equals(settingsType.Name, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("This file is a " + fileType + " preset, not a " + settingsType.Name +
                                               " preset. Import it from that command's settings window.");

            string keyCol = colOf["Key"], valCol = colOf["Value"];
            colOf.TryGetValue("Setting", out string nameCol);

            var props = SettingProps(settingsType);
            object result = Activator.CreateInstance(settingsType);
            var found = new HashSet<string>();

            foreach (int rn in rows.Keys.Where(k => k > headerRow).OrderBy(k => k))
            {
                string key = Get(rn, keyCol);
                string disp = nameCol != null ? Get(rn, nameCol) : "";
                if (key.Length == 0 && disp.Length == 0) continue;

                PropertyInfo p = props.FirstOrDefault(x => x.Name.Equals(key, StringComparison.OrdinalIgnoreCase))
                              ?? props.FirstOrDefault(x =>
                                    (x.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? x.Name)
                                    .Equals(disp, StringComparison.OrdinalIgnoreCase));
                if (p == null) { warnings.Add("Row " + rn + ": unknown setting \"" + (key.Length > 0 ? key : disp) + "\" - ignored."); continue; }

                string label = p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
                string raw = Get(rn, valCol);
                found.Add(p.Name);

                if (!TryParse(p.PropertyType, raw, out object value))
                {
                    warnings.Add(label + ": \"" + raw + "\" is not a valid value - default used.");
                    continue;
                }
                try { p.SetValue(result, value); }       // setters still clamp ranges
                catch { warnings.Add(label + ": could not be set - default used."); }
            }

            foreach (var p in props.Where(x => !found.Contains(x.Name)))
                warnings.Add((p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name) +
                             ": not in the file - default used.");

            return result;
        }

        static bool TryParse(Type t, string raw, out object value)
        {
            value = null;
            raw = (raw ?? "").Trim();
            var inv = CultureInfo.InvariantCulture;

            if (t == typeof(string)) { value = raw; return true; }
            if (t == typeof(bool))
            {
                string s = raw.ToLowerInvariant();
                if (s == "true" || s == "yes" || s == "1" || s == "y")  { value = true;  return true; }
                if (s == "false" || s == "no" || s == "0" || s == "n" || s == "") { value = false; return true; }
                return false;
            }
            if (t.IsEnum)
            {
                if (Enum.TryParse(t, raw.Replace(" ", ""), true, out object ev) && Enum.IsDefined(t, ev)) { value = ev; return true; }
                return false;
            }
            if (t == typeof(double))
            {
                if (double.TryParse(raw, NumberStyles.Float, inv, out double d)) { value = d; return true; }
                return false;
            }
            if (t == typeof(int) || t == typeof(short))
            {
                if (double.TryParse(raw, NumberStyles.Float, inv, out double d) && Math.Abs(d - Math.Round(d)) < 1e-9)
                {
                    long n = (long)Math.Round(d);
                    if (t == typeof(int) && n >= int.MinValue && n <= int.MaxValue) { value = (int)n; return true; }
                    if (t == typeof(short) && n >= short.MinValue && n <= short.MaxValue) { value = (short)n; return true; }
                }
                return false;
            }
            return false;
        }

        // ---- reads the first worksheet into row -> column letter -> text ----
        static Dictionary<int, Dictionary<string, string>> ReadFirstSheet(string path)
        {
            XNamespace m = NsMain;
            XNamespace rel = NsRel;
            XNamespace pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
            var rows = new Dictionary<int, Dictionary<string, string>>();

            ZipArchive zip;
            try { zip = ZipFile.OpenRead(path); }
            catch (System.Exception ex)
            {
                throw new InvalidDataException("Could not open the file. Make sure it is an .xlsx file and is closed in Excel.\n" + ex.Message);
            }

            using (zip)
            {
                // shared strings (Excel uses these when it re-saves the file)
                var shared = new List<string>();
                var ss = zip.GetEntry("xl/sharedStrings.xml");
                if (ss != null)
                {
                    using var s = ss.Open();
                    foreach (var si in XDocument.Load(s).Root.Elements(m + "si"))
                        shared.Add(string.Concat(si.Descendants(m + "t").Select(x => x.Value)));
                }

                // first sheet from workbook.xml (fallback: sheet1.xml)
                string sheetPath = "xl/worksheets/sheet1.xml";
                try
                {
                    var wbEntry = zip.GetEntry("xl/workbook.xml");
                    var relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                    if (wbEntry != null && relEntry != null)
                    {
                        XDocument wb, rl;
                        using (var s = wbEntry.Open()) wb = XDocument.Load(s);
                        using (var s = relEntry.Open()) rl = XDocument.Load(s);
                        string rid = wb.Root.Element(m + "sheets")?.Elements(m + "sheet").FirstOrDefault()?.Attribute(rel + "id")?.Value;
                        string target = rl.Root.Elements(pkg + "Relationship")
                                          .FirstOrDefault(x => (string)x.Attribute("Id") == rid)?.Attribute("Target")?.Value;
                        if (!string.IsNullOrEmpty(target))
                            sheetPath = target.StartsWith("/") ? target.TrimStart('/') : "xl/" + target;
                    }
                }
                catch { }

                var sheetEntry = zip.GetEntry(sheetPath)
                              ?? zip.Entries.FirstOrDefault(e => e.FullName.StartsWith("xl/worksheets/") && e.FullName.EndsWith(".xml"));
                if (sheetEntry == null) throw new InvalidDataException("The file has no worksheet.");

                XDocument doc;
                using (var s = sheetEntry.Open()) doc = XDocument.Load(s);

                int autoRow = 0;
                foreach (var row in doc.Descendants(m + "row"))
                {
                    int rn = int.TryParse((string)row.Attribute("r"), out int n) ? n : autoRow + 1;
                    autoRow = rn;
                    var cells = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    int autoCol = 0;
                    foreach (var c in row.Elements(m + "c"))
                    {
                        string col = Regex.Match((string)c.Attribute("r") ?? "", "^[A-Za-z]+").Value.ToUpperInvariant();
                        if (col.Length == 0) col = ColName(autoCol + 1);
                        autoCol = ColIndex(col);

                        string type = (string)c.Attribute("t") ?? "";
                        string v = c.Element(m + "v")?.Value ?? "";
                        string text;
                        switch (type)
                        {
                            case "s":
                                text = int.TryParse(v, out int i) && i >= 0 && i < shared.Count ? shared[i] : "";
                                break;
                            case "inlineStr":
                                text = string.Concat(c.Element(m + "is")?.Descendants(m + "t").Select(x => x.Value) ?? Enumerable.Empty<string>());
                                break;
                            case "b":
                                text = v == "1" ? "True" : "False";
                                break;
                            default:
                                text = v;
                                break;
                        }
                        cells[col] = text;
                    }
                    rows[rn] = cells;
                }
            }
            return rows;
        }

        static int ColIndex(string col)
        {
            int n = 0;
            foreach (char ch in col) n = n * 26 + (ch - 'A' + 1);
            return n;
        }

        static string ColName(int n)
        {
            string s = "";
            while (n > 0) { int r = (n - 1) % 26; s = (char)('A' + r) + s; n = (n - 1) / 26; }
            return s;
        }
    }
}
