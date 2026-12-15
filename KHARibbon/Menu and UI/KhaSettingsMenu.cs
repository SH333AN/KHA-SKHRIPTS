// KhaSettingsMenu.cs - The universal settings window for every KHA Ribbon command.
//
// Call it from a command's settings command:
//
//     [CommandMethod("TEXTFLIPSETTINGS")]
//     public void ShowSettings() => KhaSettingsMenu.Show<TextFlipSettings>();
//
// The window reads the options from the settings class (any public property with a
// [Category] attribute) and builds:
//   - PRESET BAR (top): "Preset:" box + Browse... + Save Options.
//     Browse... opens a searchable list of your saved presets (type to filter, double-click to pick)
//     Save Options menu: Save / Delete / Export / Import (Excel via KhaPresetExcel)
//   - Setting | Value | Description grid, grouped and numbered by category.
//     The shared "Prompt Defaults" section is always first (sections are renumbered to match).
//     bool = checkbox, enum = dropdown, int/short/double = validated number, string = text.
//     Click a section header (▾ / ▸) to fold or unfold that section. Sections named in the
//     settings class's StartCollapsed list start folded; the fold state is remembered for
//     the rest of the AutoCAD session.
//     A value that differs from the default is shown in bold, with a Reset link on its row.
//     A setting with [EnabledWhen(...)] is greyed out (read-only) while it has no effect.
//     Value (input) cells are light yellow. The Description column says why a greyed-out row
//     is off; the description is also the tooltip on the setting name.
//   - Help (command help from the settings class + shared preset/export help)
//   - Defaults / OK / Cancel   (Run is at the bottom-left, next to the command label)
//
// GREY OUT A SETTING THAT ONLY MATTERS SOMETIMES:
//     [EnabledWhen(nameof(PromptUser), true)]
//     [EnabledWhen(nameof(DefaultLineType), AutoDimensionLineType.Nearest)]
//     public bool DimToRow { get; set; } = true;
//   The row is editable only while the named setting has that value (bool, enum value or
//   text). Several [EnabledWhen] on one setting = editable when ANY of them is true.
//   Greying out only changes the window - the value is still saved and used by the command.
//   - "Command | TEXTFLIP" label in the bottom-left corner: the command this window belongs to
//     (the settings class's CommandName), so you always know which command you are editing.
//     The Run button sits just to its right, then the shared "Ask for Preset"
//     checkbox (it is not repeated in the grid).
//     Run = OK (saves the values shown) and then runs the command straight away, so you can
//     tweak a setting and try it without typing the command. Not shown in Edit Preset mode.
//
// FOLDER SETTINGS (Browse... button + relative/absolute checkbox):
//     [Category("1. File"), DisplayName("File Folder"),
//      FolderPath(RelativeToggle = nameof(FolderIsRelative))]
//     public string FileFolder { get; set; } = "";
//
//     [Category("1. File"), DisplayName("Relative Folder Path")]
//     public bool FolderIsRelative { get; set; } = true;       // declare it right below
//   A string setting with [FolderPath] gets a Browse... button on its row. The bool named in
//   RelativeToggle is the checkbox: checked = the folder is stored relative to the drawing's
//   folder (e.g. ..\GIS), unchecked = a full path. Browse follows the checkbox, ticking or
//   unticking it converts the folder shown, and typing a folder sets the checkbox for you.
//   Windows with no [FolderPath] setting look exactly as before (no extra column).
//
//     [FolderPath(NameOnly = true)]
//     public string ReferencesFolderName { get; set; } = "References";
//   NameOnly = the setting holds a folder NAME that the command looks for (e.g. References),
//   not a path. Browse... opens in that folder if it can be found above the drawing (else the
//   drawing's folder) and stores only the picked folder's name.
//
// LIST SETTINGS (Edit list... button):
//     [Category("4. Small-Line Layers"), DisplayName("Small-Line Layers"),
//      ListSetting(ItemName = "Layer Prefix")]
//     public string TwoInchLayerPrefixes { get; set; } = "V-AT&T,V-COMM";
//   A comma-separated string setting with [ListSetting] gets an Edit list... button on its row.
//   It opens a table with one item per row (add, edit, delete, sort, remove duplicates)
//   and writes the list back as the same comma-separated text, so the command code that reads
//   the setting does not change. The text can still be typed in the Value cell as before.
//
//     [ListSetting(ItemName = "Layer", SecondColumn = "Label Text")]
//     public string LayerLabels { get; set; } = "C-PROP-LINE=ROW; CL=C/L";
//   SecondColumn makes it a two-column table (Edit table... button), any number of rows.
//   ButtonText = "Assign Labels" changes the button's text.
//   Stored as "A=1; B=2": each row is first column = second column, rows separated by ;.
//
// EDIT PRESET MODE (used by the KHASEQUENCEBUILDER "Edit Preset" button):
//     KhaSettingsMenu.Show<TextFlipSettings>("Plan Set")   // opens on that preset
//     KhaSettingsMenu.Show<TextFlipSettings>("")           // opens on the current settings
//   OK saves the values to the preset selected in the dropdown (or to the current
//   settings when no preset is selected) and returns that preset name ("" = current
//   settings). Cancel returns null.
//   Normal mode (no argument) works as before: OK saves the current settings.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

namespace KHARibbon
{
    // Put on a string setting that holds a folder path (see the notes at the top of this file).
    [AttributeUsage(AttributeTargets.Property)]
    public sealed class FolderPathAttribute : Attribute
    {
        // Name of the bool setting that is the "relative path" checkbox for this folder
        public string RelativeToggle { get; set; } = "";

        // True = the setting is a folder name (e.g. References), not a path: Browse stores only the name
        public bool NameOnly { get; set; }
    }

    // Put on a comma-separated string setting to give it an Edit list... button (see the notes at the top)
    [AttributeUsage(AttributeTargets.Property)]
    public sealed class ListSettingAttribute : Attribute
    {
        // What one entry is called in the editor, e.g. "Layer" or "Size"
        public string ItemName { get; set; } = "Item";

        // Set to make it a two-column table, e.g. ItemName = "Layer", SecondColumn = "Label Text".
        // Stored as "A=1; B=2" (each row: first column = second column; rows separated by ;).
        public string SecondColumn { get; set; }

        // Text on the button (blank = "Edit list..." / "Edit table..."), e.g. "Assign Labels"
        public string ButtonText { get; set; }

        // Optional third column, a dropdown (needs SecondColumn). Stored as "A=1|X; B=2|Y".
        //   ThirdColumn            header, e.g. "Drawing"
        //   ThirdColumnFirstChoice always offered first and the default for new rows, e.g. "Current Drawing"
        //   ThirdColumnChoicesFrom name of another (comma separated) setting whose items are also offered,
        //                          e.g. nameof(XrefPrefix)
        public string ThirdColumn { get; set; }
        public string ThirdColumnFirstChoice { get; set; }
        public string ThirdColumnChoicesFrom { get; set; }
    }

    // Put on a setting that only matters when another setting has a certain value
    // (see the notes at the top of this file). Several on one setting = OR.
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = true)]
    public sealed class EnabledWhenAttribute : Attribute
    {
        public EnabledWhenAttribute(string property, object value)
        {
            Property = property;
            Value = value;
        }
        public string Property { get; }     // name of the controlling setting
        public object Value { get; }        // bool, enum value or text it must equal
    }

    public static class KhaSettingsMenu
    {
        const string PresetPlaceholder = "Select Preset";

        // Background of the Value (input) cells, normal and when selected
        static readonly Color InputBack = Color.FromArgb(255, 255, 210);
        static readonly Color InputSelected = Color.FromArgb(255, 238, 150);

        // Folded sections per command, remembered for the AutoCAD session (key = CommandName)
        static readonly Dictionary<string, HashSet<string>> CollapsedByCommand =
            new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

        // The folder the current drawing is saved in, or null if it hasn't been saved yet
        static string DrawingFolder()
        {
            try
            {
                var d = AcApp.DocumentManager.MdiActiveDocument;
                return d != null && File.Exists(d.Name) ? Path.GetDirectoryName(d.Name) : null;
            }
            catch { return null; }
        }

        // Converts a folder between relative (to the drawing's folder) and absolute.
        // Returns null, with the reason in "problem", when it can't be done.
        static string ConvertFolder(string text, bool toRelative, out string problem)
        {
            problem = null;
            string raw = (text ?? "").Trim().Trim('"');
            string expanded = Environment.ExpandEnvironmentVariables(raw);
            string dwg = DrawingFolder();

            if (toRelative)
            {
                if (raw.Length == 0) return "";                         // blank = the drawing's folder
                if (!Path.IsPathRooted(expanded)) return raw;           // already relative
                if (dwg == null)
                {
                    problem = "Save the drawing first - a relative folder is measured from the drawing's folder.";
                    return null;
                }
                string rel;
                try { rel = Path.GetRelativePath(dwg, expanded); }
                catch { problem = "That folder can't be written relative to the drawing's folder."; return null; }
                if (Path.IsPathRooted(rel))
                {
                    problem = "That folder is on a different drive than the drawing, so it can't be written relative to it.";
                    return null;
                }
                return rel.Length == 0 ? "." : rel;
            }

            if (raw.Length == 0) return dwg ?? "";                      // blank = the drawing's folder
            if (Path.IsPathRooted(expanded)) return raw;                // already a full path
            if (dwg == null)
            {
                problem = "Save the drawing first - a relative folder is measured from the drawing's folder, " +
                          "so it can't be turned into a full path yet.";
                return null;
            }
            try { return Path.GetFullPath(Path.Combine(dwg, expanded)); }
            catch { problem = "That folder can't be turned into a full path."; return null; }
        }

        // editPreset: null = normal settings window.
        //             ""   = edit preset mode, starting on the current settings.
        //             name = edit preset mode, starting on that preset.
        // Returns null if cancelled; otherwise "" (current settings) or the preset name saved.
        public static string Show<T>(string editPreset = null) where T : KhaSettingsBase<T>, new()
        {
            T proto = new T();
            string cmd = proto.CommandName;
            string title = proto.WindowTitle;
            bool editMode = editPreset != null;

            T working = KhaSettingsBase<T>.Current.Clone();
            List<KhaPreset<T>> presets = KhaSettingsBase<T>.LoadPresets();

            using var form = new KhaForm
            {
                Text = title,
                Size = new Size(proto.WindowWidth, proto.WindowHeight + 40),   // + preset bar
                MinimumSize = new Size(Math.Min(proto.WindowWidth, 940), 460),
                StartPosition = FormStartPosition.CenterScreen,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };

            // ---- Settings shown in the grid: Prompt Defaults first, then the command's categories ----
            // Prompt User and Ask For Preset are shown as checkboxes in the bottom bar (right of Run)
            // instead of in the grid.
            const string AskForPresetName = nameof(KhaSettingsBase<T>.AskForPreset);
            const string PromptUserName = nameof(KhaSettingsBase<T>.PromptUser);
            List<PropertyInfo> props = typeof(T)
                .GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanWrite && p.CanRead && p.GetCustomAttribute<CategoryAttribute>() != null)
                .Where(p => p.Name != AskForPresetName && p.Name != PromptUserName)
                .OrderBy(p => p.GetCustomAttribute<CategoryAttribute>().Category == KhaSettingsBase<T>.PromptCategory ? 0 : 1)
                .ThenBy(p => p.GetCustomAttribute<CategoryAttribute>().Category)
                .ToList();
            bool hasFolder = props.Any(p => p.GetCustomAttribute<FolderPathAttribute>() != null);
            bool hasList = props.Any(p => p.GetCustomAttribute<ListSettingAttribute>() != null);

            // Default values (new T() also runs any constructor that changes a default) - Defaults button
            T defaults = new T();

            // What Reset goes back to, and what bold / the Reset link compare against: the selected preset
            // as saved, or the last saved settings when no preset is selected (a new, unsaved preset: the
            // defaults it started from). Kept up to date by SetBaseline() (called from RefreshPresetBox).
            T savedSettings = KhaSettingsBase<T>.Current.Clone();
            T baseline = savedSettings;
            string baselineName = "the saved setting";              // words for the Reset tooltip

            // Folded sections: first time this session -> the settings class's StartCollapsed list
            if (!CollapsedByCommand.TryGetValue(cmd, out HashSet<string> collapsed))
            {
                collapsed = new HashSet<string>(proto.StartCollapsed ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
                CollapsedByCommand[cmd] = collapsed;
            }

            var grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                EditMode = DataGridViewEditMode.EditOnEnter,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                BackgroundColor = SystemColors.Window,
                BorderStyle = BorderStyle.None
            };

            grid.Columns.Add(new DataGridViewTextBoxColumn
            { Name = "Setting", HeaderText = "Setting", ReadOnly = true, Width = 200 });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            { Name = "Value", HeaderText = "Value", Width = 160 });
            if (hasFolder || hasList)   // narrow column that holds the Browse... / Edit list... buttons
                grid.Columns.Add(new DataGridViewTextBoxColumn
                { Name = "Action", HeaderText = "", Width = 90 });
            // Description, to the right of the value (wraps; fills the spare width)
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Description",
                HeaderText = "Description",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            });
            grid.Columns["Description"].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.Columns["Description"].DefaultCellStyle.ForeColor = SystemColors.GrayText;
            // Reset link, shown only on rows whose value differs from the default
            grid.Columns.Add(new DataGridViewTextBoxColumn
            { Name = "Reset", HeaderText = "", Width = 60, ReadOnly = true });
            foreach (DataGridViewColumn c in grid.Columns) c.SortMode = DataGridViewColumnSortMode.NotSortable;

            int actionCol = hasFolder || hasList ? grid.Columns["Action"].Index : -1;
            int descCol = grid.Columns["Description"].Index;
            int resetCol = grid.Columns["Reset"].Index;

            // The Browse... / Edit list... buttons sit inside the Value cell: no divider between the
            // Value column and the button column, and the space around a button takes the Value cell's
            // colour (yellow, or grey when the row is greyed out), so the buttons don't look like a column.
            if (actionCol >= 0)
            {
                grid.CellPainting += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        if (e.ColumnIndex == 1)
                            e.AdvancedBorderStyle.Right = DataGridViewAdvancedCellBorderStyle.None;
                        else if (e.ColumnIndex == actionCol)
                        {
                            Color back = grid.Rows[e.RowIndex].Cells[1].InheritedStyle.BackColor;
                            e.CellStyle.BackColor = back;
                            e.CellStyle.SelectionBackColor = back;
                        }
                        return;
                    }
                    // Header row: draw "Value" across both columns, with no divider between them
                    if (e.RowIndex == -1 && (e.ColumnIndex == 1 || e.ColumnIndex == actionCol))
                    {
                        Rectangle r = e.CellBounds;
                        e.Graphics.FillRectangle(SystemBrushes.Window, r);
                        using (var pen = new Pen(grid.GridColor))
                        {
                            e.Graphics.DrawLine(pen, r.Left, r.Bottom - 1, r.Right - 1, r.Bottom - 1);
                            if (e.ColumnIndex == actionCol)
                                e.Graphics.DrawLine(pen, r.Right - 1, r.Top, r.Right - 1, r.Bottom - 1);
                        }
                        if (e.ColumnIndex == 1)
                            TextRenderer.DrawText(e.Graphics, grid.Columns[1].HeaderText,
                                grid.ColumnHeadersDefaultCellStyle.Font ?? grid.Font,
                                new Rectangle(r.X + 4, r.Y, r.Width - 4, r.Height), SystemColors.ControlText,
                                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                        e.Handled = true;
                    }
                };
            }

            var normalFont = grid.Font;
            var boldFont = new Font(grid.Font, FontStyle.Bold);
            var linkFont = new Font(grid.Font, FontStyle.Underline);
            grid.Columns[resetCol].DefaultCellStyle.Font = linkFont;
            grid.Columns[resetCol].DefaultCellStyle.ForeColor = SystemColors.HotTrack;
            grid.Columns[resetCol].DefaultCellStyle.SelectionForeColor = SystemColors.HotTrack;
            grid.Columns[resetCol].DefaultCellStyle.SelectionBackColor = SystemColors.Window;
            grid.Columns[resetCol].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            // Selected row: blue outline, no fill (same as the Sequence Builder). Not on section headers.
            KhaGridSelection.UseOutline(grid, r => r.Tag is SectionTag);

            // Adds a row with the setting name in the first column
            int NewRow(string setting)
            {
                var vals = new object[grid.Columns.Count];
                for (int i = 0; i < vals.Length; i++) vals[i] = "";
                vals[0] = setting;
                return grid.Rows.Add(vals);
            }

            DataGridViewRow RowOf(string propName) =>
                grid.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => r.Tag is PropertyInfo q && q.Name == propName);

            string DisplayNameOf(PropertyInfo p) => p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
            string DescriptionOf(PropertyInfo p) => proto.DescriptionFor(p.Name)
                                                   ?? p.GetCustomAttribute<DescriptionAttribute>()?.Description ?? "";

            // The value a cell shows for a setting value (same conversion Fill uses)
            object CellValueFor(PropertyInfo p, object v)
            {
                if (p.PropertyType == typeof(bool)) return v is bool b && b;
                if (p.PropertyType.IsEnum) return EnumLabel(Convert.ToString(v) ?? "");
                return Convert.ToString(v, CultureInfo.InvariantCulture) ?? "";
            }

            // Text used to show a value in tooltips and descriptions ("checked", "Nearest", "0.1")
            string ValueText(PropertyInfo p, object cellValue)
            {
                if (p.PropertyType == typeof(bool)) return cellValue is bool b && b ? "checked" : "unchecked";
                string t = Convert.ToString(cellValue, CultureInfo.InvariantCulture) ?? "";
                return t.Length == 0 ? "blank" : t;
            }

            // True when the cell value is the same as the baseline value (selected preset / saved settings)
            bool IsDefault(PropertyInfo p, object cellValue)
            {
                object def = CellValueFor(p, p.GetValue(baseline));
                Type t = p.PropertyType;
                if (t == typeof(bool)) return (cellValue is bool b && b) == (bool)def;
                string a = Convert.ToString(cellValue, CultureInfo.InvariantCulture) ?? "";
                string d = Convert.ToString(def, CultureInfo.InvariantCulture) ?? "";
                if (t == typeof(double) &&
                    double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out double x) &&
                    double.TryParse(d, NumberStyles.Float, CultureInfo.InvariantCulture, out double y))
                    return Math.Abs(x - y) < 1e-12;
                if ((t == typeof(int) || t == typeof(short)) &&
                    long.TryParse(a, NumberStyles.Integer, CultureInfo.InvariantCulture, out long i) &&
                    long.TryParse(d, NumberStyles.Integer, CultureInfo.InvariantCulture, out long j))
                    return i == j;
                if (t.IsEnum) return string.Equals(a, d, StringComparison.OrdinalIgnoreCase);
                return string.Equals(a, d, StringComparison.Ordinal);
            }

            bool suppress = false;      // true while the code (not the user) changes cell values
            bool filling = false;       // true while the grid is being rebuilt

            // Prompt User and Ask For Preset live in the bottom bar, right of the Run button
            // (see the layout below), not in the grid
            var promptUserBox = new CheckBox
            {
                Text = "Prompt User",
                AutoSize = true,
                Margin = new Padding(12, 12, 3, 0)           // vertically centred in the 40 px bar
            };
            var askForPresetBox = new CheckBox
            {
                Text = "Ask for Preset",
                AutoSize = true,
                Margin = new Padding(12, 12, 3, 0)           // vertically centred in the 40 px bar
            };

            // ---- Fill grid from settings ----
            void FillCore(T s)
            {
                grid.Rows.Clear();
                string lastCat = null;
                int catNumber = 0;

                foreach (PropertyInfo p in props)
                {
                    string cat = p.GetCustomAttribute<CategoryAttribute>().Category;
                    if (cat != lastCat)
                    {
                        catNumber++;
                        string label = catNumber + ". " + Regex.Replace(cat, @"^\s*\d+\.\s*", "");
                        var hr = grid.Rows[NewRow(label)];
                        hr.Tag = new SectionTag { Category = cat, Label = label };   // header row
                        hr.ReadOnly = true;
                        hr.DefaultCellStyle.BackColor = SystemColors.ControlLight;
                        hr.DefaultCellStyle.SelectionBackColor = SystemColors.ControlLight;
                        hr.DefaultCellStyle.SelectionForeColor = SystemColors.ControlText;
                        hr.DefaultCellStyle.Font = boldFont;
                        hr.Cells[0].ToolTipText = "Click to show or hide this section";
                        lastCat = cat;
                    }

                    var row = grid.Rows[NewRow(DisplayNameOf(p))];
                    row.Tag = p;
                    row.Cells[0].ToolTipText = DescriptionOf(p);
                    row.Cells[descCol].Value = DescriptionOf(p);
                    object v = p.GetValue(s);

                    if (p.PropertyType == typeof(bool))
                        row.Cells[1] = new DataGridViewCheckBoxCell { Value = CellValueFor(p, v) };
                    else if (p.PropertyType.IsEnum)
                    {
                        var combo = new DataGridViewComboBoxCell
                        {
                            DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton,
                            FlatStyle = FlatStyle.Flat
                        };
                        foreach (string n in Enum.GetNames(p.PropertyType)) combo.Items.Add(EnumLabel(n));
                        combo.Value = CellValueFor(p, v);
                        row.Cells[1] = combo;
                    }
                    else
                        row.Cells[1].Value = CellValueFor(p, v);

                    // Input cells are light yellow so it's clear where to type
                    row.Cells[1].Style.BackColor = InputBack;
                    row.Cells[1].Style.SelectionBackColor = InputSelected;
                    row.Cells[1].Style.SelectionForeColor = SystemColors.ControlText;

                    if (actionCol >= 0)
                    {
                        if (p.GetCustomAttribute<FolderPathAttribute>() != null)
                            row.Cells[actionCol] = new DataGridViewButtonCell { Value = "Browse...", FlatStyle = FlatStyle.System };
                        else if (p.GetCustomAttribute<ListSettingAttribute>() != null)
                        {
                            var lsa = p.GetCustomAttribute<ListSettingAttribute>();
                            row.Cells[actionCol] = new DataGridViewButtonCell
                            {
                                Value = !string.IsNullOrWhiteSpace(lsa.ButtonText) ? lsa.ButtonText
                                      : string.IsNullOrWhiteSpace(lsa.SecondColumn) ? "Edit list..." : "Edit table...",
                                FlatStyle = FlatStyle.System
                            };
                        }
                        else
                            row.Cells[actionCol].ReadOnly = true;
                    }
                }
            }

            // ---- Changed values: bold + Reset link ----
            void UpdateChanged(DataGridViewRow row)
            {
                if (row.Tag is not PropertyInfo p) return;
                bool changed = !IsDefault(p, row.Cells[1].Value);
                Font f = changed ? boldFont : normalFont;
                row.Cells[0].Style.Font = f;
                row.Cells[1].Style.Font = f;
                row.Cells[resetCol].Value = changed && !row.Cells[1].ReadOnly ? "Reset" : "";
                row.Cells[resetCol].ToolTipText = changed
                    ? "Put " + DisplayNameOf(p) + " back to " + baselineName + " (" + ValueText(p, CellValueFor(p, p.GetValue(baseline))) + ")"
                    : "";
            }

            // ---- Grey out settings that have no effect right now ([EnabledWhen]) ----
            // Returns null when the row is enabled, otherwise the reason it is greyed out.
            string DisabledReason(PropertyInfo p)
            {
                var rules = p.GetCustomAttributes<EnabledWhenAttribute>().ToList();
                if (rules.Count == 0) return null;
                var needs = new List<string>();
                foreach (var r in rules)
                {
                    PropertyInfo q = typeof(T).GetProperty(r.Property);
                    if (q == null) return null;                    // unknown setting name: never grey out
                    object cur;
                    if (q.Name == AskForPresetName) cur = askForPresetBox.Checked;
                    else if (q.Name == PromptUserName) cur = promptUserBox.Checked;
                    else
                    {
                        DataGridViewRow qr = RowOf(q.Name);
                        if (qr == null) return null;
                        cur = qr.Cells[1].Value;
                    }
                    object want = CellValueFor(q, r.Value);
                    bool match = q.PropertyType == typeof(bool)
                        ? (cur is bool cb && cb) == (want is bool wb && wb)
                        : string.Equals(Convert.ToString(cur, CultureInfo.InvariantCulture) ?? "",
                                        Convert.ToString(want, CultureInfo.InvariantCulture) ?? "",
                                        StringComparison.OrdinalIgnoreCase);
                    if (match) return null;                        // any rule true = enabled
                    needs.Add(DisplayNameOf(q) + " is " + ValueText(q, want));
                }
                return "Greyed out - only used when " + string.Join(" or ", needs) + ".";
            }

            void UpdateEnabled()
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (row.Tag is not PropertyInfo p) continue;
                    bool enabled = DisabledReason(p) == null;
                    var cell = row.Cells[1];
                    if (cell.ReadOnly == !enabled) continue;
                    if (!enabled && grid.CurrentCell == cell && grid.IsCurrentCellInEditMode && !grid.EndEdit())
                        grid.CancelEdit();
                    cell.ReadOnly = !enabled;
                    cell.Style.BackColor = enabled ? InputBack : SystemColors.Control;
                    cell.Style.SelectionBackColor = enabled ? InputSelected : SystemColors.Control;
                    cell.Style.ForeColor = enabled ? Color.Empty : SystemColors.GrayText;
                    row.Cells[0].Style.ForeColor = enabled ? Color.Empty : SystemColors.GrayText;
                    UpdateChanged(row);                            // Reset link only on enabled rows
                }
            }

            // ---- Folding sections ----
            void ApplyCollapse()
            {
                // A row can't be hidden while it holds the current cell: move to its header first
                if (grid.CurrentCell != null && grid.CurrentRow?.Tag is PropertyInfo cp &&
                    collapsed.Contains(cp.GetCustomAttribute<CategoryAttribute>().Category))
                {
                    int curIndex = grid.CurrentRow.Index;
                    var header = grid.Rows.Cast<DataGridViewRow>().LastOrDefault(r =>
                        r.Index < curIndex && r.Tag is SectionTag);
                    if (!grid.EndEdit()) grid.CancelEdit();
                    grid.CurrentCell = header?.Cells[0];
                }
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (row.Tag is SectionTag st)
                        row.Cells[0].Value = (collapsed.Contains(st.Category) ? "▸ " : "▾ ") + st.Label;
                    else if (row.Tag is PropertyInfo p)
                        row.Visible = !collapsed.Contains(p.GetCustomAttribute<CategoryAttribute>().Category);
                }
            }

            // ---- Description column: add why a greyed-out row is off ----
            void UpdateDescription()
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (row.Tag is not PropertyInfo p) continue;
                    string reason = DisabledReason(p);
                    string text = DescriptionOf(p) + (reason != null ? "  (" + reason + ")" : "");
                    if (!Equals(row.Cells[descCol].Value, text)) row.Cells[descCol].Value = text;
                    row.Cells[1].ToolTipText = reason ?? "";
                }
            }

            // After loading, make each Relative checkbox agree with the folder text next to it
            void SyncRelativeBoxes()
            {
                foreach (DataGridViewRow fr in grid.Rows)
                {
                    if (fr.Tag is not PropertyInfo q) continue;
                    var attr = q.GetCustomAttribute<FolderPathAttribute>();
                    if (attr == null || attr.RelativeToggle.Length == 0) continue;
                    DataGridViewRow toggle = RowOf(attr.RelativeToggle);
                    string t = Environment.ExpandEnvironmentVariables((Convert.ToString(fr.Cells[1].Value) ?? "").Trim().Trim('"'));
                    if (toggle != null && t.Length > 0) toggle.Cells[1].Value = !Path.IsPathRooted(t);
                }
            }

            void Fill(T s)
            {
                suppress = true;
                filling = true;
                try
                {
                    FillCore(s);
                    SyncRelativeBoxes();
                    askForPresetBox.Checked = s.AskForPreset;
                    promptUserBox.Checked = s.PromptUser;
                }
                finally { suppress = false; filling = false; }

                foreach (DataGridViewRow row in grid.Rows) UpdateChanged(row);
                UpdateEnabled();
                ApplyCollapse();
                UpdateDescription();
            }

            // ---- Read grid back into settings (setters still clamp ranges) ----
            void Read(T s)
            {
                s.AskForPreset = askForPresetBox.Checked;
                s.PromptUser = promptUserBox.Checked;
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (row.Tag is not PropertyInfo p) continue;
                    object v = row.Cells[1].Value;
                    string txt = Convert.ToString(v, CultureInfo.InvariantCulture) ?? "";
                    Type t = p.PropertyType;

                    if (t == typeof(bool))
                        p.SetValue(s, v is bool b && b);
                    else if (t.IsEnum)
                    {
                        if (Enum.TryParse(t, txt.Replace(" ", ""), true, out object ev)) p.SetValue(s, ev);
                    }
                    else if (t == typeof(int))
                    {
                        if (int.TryParse(txt, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i)) p.SetValue(s, i);
                    }
                    else if (t == typeof(short))
                    {
                        if (short.TryParse(txt, NumberStyles.Integer, CultureInfo.InvariantCulture, out short sh)) p.SetValue(s, sh);
                    }
                    else if (t == typeof(double))
                    {
                        if (double.TryParse(txt, NumberStyles.Float, CultureInfo.InvariantCulture, out double d)) p.SetValue(s, d);
                    }
                    else if (t == typeof(string))
                        p.SetValue(s, txt);
                }
            }

            // ---- Number validation ----
            grid.CellValidating += (s, e) =>
            {
                if (e.ColumnIndex != 1) return;
                if (grid.Rows[e.RowIndex].Tag is not PropertyInfo p) return;
                var cell = grid.Rows[e.RowIndex].Cells[1];
                string txt = Convert.ToString(e.FormattedValue) ?? "";
                string err = "";

                if ((p.PropertyType == typeof(int) || p.PropertyType == typeof(short)) &&
                    !long.TryParse(txt, NumberStyles.Integer, CultureInfo.InvariantCulture, out _))
                    err = "Enter a whole number.";
                else if (p.PropertyType == typeof(double) &&
                    !double.TryParse(txt, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
                    err = "Enter a number.";

                cell.ErrorText = err;
                e.Cancel = err.Length > 0;
            };

            grid.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (grid.IsCurrentCellDirty &&
                    (grid.CurrentCell is DataGridViewComboBoxCell || grid.CurrentCell is DataGridViewCheckBoxCell))
                    grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.DataError += (s, e) => { e.ThrowException = false; };

            // ---- Value changed: bold / Reset link, grey-out rules, description ----
            grid.CellValueChanged += (s, e) =>
            {
                if (filling || e.RowIndex < 0 || e.ColumnIndex != 1) return;
                DataGridViewRow row = grid.Rows[e.RowIndex];
                if (row.Tag is not PropertyInfo) return;
                UpdateChanged(row);
                UpdateEnabled();
                UpdateDescription();
            };
            askForPresetBox.CheckedChanged += (s, e) => { if (!filling) { UpdateEnabled(); UpdateDescription(); } };
            // Prompt User: bold when it differs from the command's default (like changed rows in the grid)
            void UpdatePromptUserBold() =>
                promptUserBox.Font = promptUserBox.Checked != baseline.PromptUser ? boldFont : normalFont;
            promptUserBox.CheckedChanged += (s, e) =>
            {
                UpdatePromptUserBold();
                if (!filling) { UpdateEnabled(); UpdateDescription(); }
            };
            UpdatePromptUserBold();

            // ---- Clicks: section header = fold / unfold; Reset link = back to the preset / saved value ----
            grid.CellClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                DataGridViewRow row = grid.Rows[e.RowIndex];

                if (row.Tag is SectionTag st)
                {
                    if (!collapsed.Remove(st.Category)) collapsed.Add(st.Category);
                    ApplyCollapse();
                    UpdateDescription();
                    return;
                }

                if (e.ColumnIndex == resetCol && row.Tag is PropertyInfo p &&
                    (Convert.ToString(row.Cells[resetCol].Value) ?? "").Length > 0)
                {
                    if (!grid.EndEdit()) grid.CancelEdit();
                    row.Cells[1].Value = CellValueFor(p, p.GetValue(baseline));   // CellValueChanged updates the rest
                }
            };

            // ---- Folder settings: keep the Relative checkbox and the folder text in step ----
            grid.CellValueChanged += (s, e) =>
            {
                if (!hasFolder || suppress || e.RowIndex < 0 || e.ColumnIndex != 1) return;
                if (grid.Rows[e.RowIndex].Tag is not PropertyInfo p) return;

                // (a) the folder text was typed -> tick / untick the Relative checkbox to match
                var fp = p.GetCustomAttribute<FolderPathAttribute>();
                if (fp != null)
                {
                    DataGridViewRow toggle = fp.RelativeToggle.Length > 0 ? RowOf(fp.RelativeToggle) : null;
                    string t = Environment.ExpandEnvironmentVariables(
                        (Convert.ToString(grid.Rows[e.RowIndex].Cells[1].Value) ?? "").Trim().Trim('"'));
                    if (toggle != null && t.Length > 0)
                    {
                        suppress = true;
                        try { toggle.Cells[1].Value = !Path.IsPathRooted(t); }
                        finally { suppress = false; }
                    }
                    return;
                }

                // (b) a Relative checkbox was changed -> convert the folder text to match
                foreach (DataGridViewRow fr in grid.Rows)
                {
                    if (fr.Tag is not PropertyInfo q) continue;
                    var attr = q.GetCustomAttribute<FolderPathAttribute>();
                    if (attr == null || attr.RelativeToggle != p.Name) continue;

                    bool toRelative = grid.Rows[e.RowIndex].Cells[1].Value is bool b && b;
                    string converted = ConvertFolder(Convert.ToString(fr.Cells[1].Value), toRelative, out string problem);

                    suppress = true;
                    try
                    {
                        if (converted == null) grid.Rows[e.RowIndex].Cells[1].Value = !toRelative;   // put the checkbox back
                        else fr.Cells[1].Value = converted;
                    }
                    finally { suppress = false; }

                    if (converted == null)
                        MessageBox.Show(form, problem, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                }
            };

            // ---- Edit list...: edit a comma-separated setting as a table, one item per row ----
            grid.CellContentClick += (s, e) =>
            {
                if (!hasList || e.RowIndex < 0 || e.ColumnIndex != actionCol) return;
                if (grid.Rows[e.RowIndex].Tag is not PropertyInfo p) return;
                var ls = p.GetCustomAttribute<ListSettingAttribute>();
                if (ls == null) return;
                if (!grid.EndEdit()) grid.CancelEdit();

                DataGridViewRow row = grid.Rows[e.RowIndex];
                string listName = p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
                string listHelp = p.GetCustomAttribute<DescriptionAttribute>()?.Description ?? "";
                // Third column choices: the fixed first choice + the items of the other setting (as edited now)
                List<string> thirdChoices = null;
                if (!string.IsNullOrWhiteSpace(ls.ThirdColumn))
                {
                    thirdChoices = new List<string>();
                    if (!string.IsNullOrWhiteSpace(ls.ThirdColumnFirstChoice)) thirdChoices.Add(ls.ThirdColumnFirstChoice.Trim());
                    if (!string.IsNullOrWhiteSpace(ls.ThirdColumnChoicesFrom))
                    {
                        string from = Convert.ToString(RowOf(ls.ThirdColumnChoicesFrom)?.Cells[1].Value) ?? "";
                        foreach (string c in from.Split(','))
                            if (c.Trim().Length > 0 && !thirdChoices.Contains(c.Trim(), StringComparer.OrdinalIgnoreCase))
                                thirdChoices.Add(c.Trim());
                    }
                }
                string edited = EditList(form, listName, ls.ItemName, Convert.ToString(row.Cells[1].Value), listHelp, ls.SecondColumn,
                                         ls.ThirdColumn, thirdChoices);
                if (edited != null) row.Cells[1].Value = edited;      // CellValueChanged updates bold / Reset
            };

            // ---- Browse...: pick a folder; stored relative or absolute per the checkbox ----
            grid.CellContentClick += (s, e) =>
            {
                if (!hasFolder || e.RowIndex < 0 || e.ColumnIndex != actionCol) return;
                if (grid.Rows[e.RowIndex].Tag is not PropertyInfo p) return;
                var fp = p.GetCustomAttribute<FolderPathAttribute>();
                if (fp == null) return;
                grid.EndEdit();

                DataGridViewRow row = grid.Rows[e.RowIndex];
                DataGridViewRow toggle = fp.RelativeToggle.Length > 0 ? RowOf(fp.RelativeToggle) : null;
                bool wantRelative = toggle != null && toggle.Cells[1].Value is bool tb && tb;
                string dwg = DrawingFolder();

                // Start in the current folder (blank / missing -> the drawing's folder)
                string cur = Environment.ExpandEnvironmentVariables((Convert.ToString(row.Cells[1].Value) ?? "").Trim().Trim('"'));
                string start = null;
                try
                {
                    string full = cur.Length == 0 ? dwg
                                : Path.IsPathRooted(cur) ? cur
                                : dwg == null ? null : Path.GetFullPath(Path.Combine(dwg, cur));
                    if (full != null && Directory.Exists(full)) start = full;
                }
                catch { }
                if (start == null) start = dwg;

                // Folder-name setting: start in the folder of that name above the drawing (or inside it)
                if (fp.NameOnly)
                {
                    start = dwg;
                    try
                    {
                        for (DirectoryInfo d = dwg == null ? null : new DirectoryInfo(dwg); d != null && cur.Length > 0; d = d.Parent)
                        {
                            if (string.Equals(d.Name, cur, StringComparison.OrdinalIgnoreCase)) { start = d.FullName; break; }
                            string inside = Path.Combine(d.FullName, cur);
                            if (Directory.Exists(inside)) { start = inside; break; }
                        }
                    }
                    catch { }
                }

                using var dlg = new FolderBrowserDialog
                {
                    Description = "Select the " + (p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name),
                    UseDescriptionForTitle = true,
                    ShowNewFolderButton = true,
                    SelectedPath = start ?? ""
                };
                if (dlg.ShowDialog(form) != DialogResult.OK) return;

                string picked = dlg.SelectedPath;
                string result = picked;
                bool isRelative = false;
                if (fp.NameOnly)
                {
                    result = Path.GetFileName(picked.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
                    if (string.IsNullOrEmpty(result)) return;      // a drive root has no folder name
                    suppress = true;
                    try { row.Cells[1].Value = result; }
                    finally { suppress = false; }
                    return;
                }
                if (wantRelative)
                {
                    result = ConvertFolder(picked, true, out string problem);
                    if (result == null)
                    {
                        MessageBox.Show(form, problem + "\n\nThe full path was used instead.",
                            title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        result = picked;
                    }
                    else isRelative = true;
                }

                suppress = true;
                try
                {
                    row.Cells[1].Value = result;
                    if (toggle != null) toggle.Cells[1].Value = isRelative;
                }
                finally { suppress = false; }
            };

            Fill(working);

            // ---- Buttons ----
            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,                       // fills the bottom bar, right of the command label
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(5)
            };
            var bottomBar = new Panel { Dock = DockStyle.Bottom, Height = 40 };
            // Bottom-left: "Command | NAME" followed by the Run button
            var leftPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Left,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Padding = new Padding(5, 0, 5, 0)
            };
            var commandLabel = KhaCommandLabel.Create(cmd, form);   // "Command | NAME", NAME in bold
            var ok = new Button { Text = "OK" };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var reset = new Button { Text = "Defaults", Width = 80 };
            // Run: save like OK, close, then run the command (not offered in Edit Preset mode)
            var run = new Button { Text = "Run", Width = 70, Visible = !editMode, Margin = new Padding(3, 8, 3, 3) };
            var runTip = new ToolTip();
            runTip.SetToolTip(run, "Save these settings, close, and run " + cmd);
            bool runAfter = false;

            // ---- Save Options button + menu ----
            var savePreset = new ToolStripMenuItem("Save") { ToolTipText = "Save the values in this window as a preset" };
            var deletePreset = new ToolStripMenuItem("Delete") { Enabled = false, ToolTipText = "Delete the preset selected in the dropdown" };
            var exportPreset = new ToolStripMenuItem("Export") { ToolTipText = "Export the values in this window to an Excel file" };
            var importPreset = new ToolStripMenuItem("Import") { ToolTipText = "Import a preset from an Excel file" };
            var presetMenu = new ContextMenuStrip { ShowItemToolTips = true };
            presetMenu.Items.AddRange(new ToolStripItem[]
            {
                savePreset, deletePreset, new ToolStripSeparator(), exportPreset, importPreset
            });
            var presetOptions = new Button { Text = "Save Options \u25BE", Width = 110 };
            presetOptions.Click += (s, e) => presetMenu.Show(presetOptions, new Point(0, presetOptions.Height));

            // Help button with the 16 px duck (Icons\duck_16.png) before the word Help
            var helpDuck = KhaIcons.Load("duck_16.png");
            var help = new Button
            {
                Text = "Help",
                Width = helpDuck != null ? 80 : 70,
                Image = helpDuck,
                ImageAlign = ContentAlignment.MiddleCenter,
                TextAlign = ContentAlignment.MiddleCenter,
                TextImageRelation = TextImageRelation.ImageBeforeText
            };
            if (helpDuck != null) form.FormClosed += (s, e) => helpDuck.Dispose();
            help.Click += (s, e) => ShowHelp(form, title, BuildHelp(proto, hasFolder, hasList));

            // Selected preset: shown as text, picked with Browse... (0 = none, n = presets[n - 1])
            // Display only: it can't be selected or typed in, so it doesn't look editable.
            var presetNameBox = new KhaDisplayBox
            {
                Width = 180,
                Margin = new Padding(3, 5, 3, 3)
            };
            var browsePreset = new Button { Text = "Browse...", Width = 75 };
            var newPreset = new Button { Text = "New Preset", Width = 85 };
            int presetSel = 0;
            bool newUnsaved = false;     // New Preset clicked, not saved under a name yet

            // ---- Title: in edit mode it shows what OK will save to ----
            void UpdateTitle()
            {
                if (newUnsaved) { form.Text = title + " - New Preset (not saved yet)"; return; }
                if (!editMode) { form.Text = title; return; }
                form.Text = presetSel > 0
                    ? title + " - Editing Preset \"" + presets[presetSel - 1].Name + "\""
                    : title + " - Editing Current Settings";
            }

            // ---- Selected preset (text box) ----
            // Shows the preset called selectName (null = "Select Preset"). Does not touch the grid.
            void RefreshPresetBox(string selectName = null)
            {
                int idx = selectName == null ? -1
                    : presets.FindIndex(p => p.Name.Equals(selectName, StringComparison.OrdinalIgnoreCase));
                presetSel = idx >= 0 ? idx + 1 : 0;
                newUnsaved = false;
                presetNameBox.Text = presetSel > 0 ? presets[presetSel - 1].Name : PresetPlaceholder;
                deletePreset.Enabled = presetSel > 0;
                UpdateTitle();
                SetBaseline();
            }

            // Reset / bold now compare against the selected preset as saved, or the last saved settings
            void SetBaseline()
            {
                baseline = presetSel > 0 ? presets[presetSel - 1].Settings.Clone()
                         : newUnsaved ? new T()
                         : savedSettings;
                baselineName = presetSel > 0 ? "preset \"" + presets[presetSel - 1].Name + "\""
                             : newUnsaved ? "the default"
                             : "the saved setting";
                foreach (DataGridViewRow row in grid.Rows) UpdateChanged(row);
                UpdatePromptUserBold();
            }

            // Browse...: list the saved presets; the one you pick is loaded into the window
            browsePreset.Click += (s, e) =>
            {
                grid.EndEdit();
                string pickedName = BrowsePresets(form, presets.Select(p => p.Name).ToList(),
                                                  presetSel > 0 ? presets[presetSel - 1].Name : null);
                if (pickedName == null) return;                                   // cancelled
                if (pickedName.Length == 0) { RefreshPresetBox(); return; }       // "None": nothing selected, values stay
                RefreshPresetBox(pickedName);
                if (presetSel <= 0) return;
                grid.CancelEdit();
                working = presets[presetSel - 1].Settings.Clone();
                Fill(working);
            };

            // New Preset: start a new, unsaved preset from the default values (like New Sequence).
            // Save Options > Save names and saves it.
            newPreset.Click += (s, e) =>
            {
                grid.EndEdit();
                if (MessageBox.Show(form, "Start a new preset from the default values?\n\n" +
                        "The values in this window are cleared. Use Save Options > Save to name and save the new preset.",
                        "New Preset", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                    return;
                grid.CancelEdit();
                working = new T();
                Fill(working);
                RefreshPresetBox();
                newUnsaved = true;
                presetNameBox.Text = "-- New Preset --";
                UpdateTitle();
                SetBaseline();                       // a new preset compares against the defaults it started from
            };

            // OK / Run with a new preset not saved yet: offer to save it first.
            // Returns false if the user cancels (the window stays open).
            bool OfferSaveNewPreset()
            {
                if (!newUnsaved) return true;
                var answer = MessageBox.Show(form, "The new preset has not been saved.\n\nSave it as a preset now?",
                    "New Preset", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (answer == DialogResult.Cancel) return false;
                if (answer == DialogResult.No) return true;
                string name = PromptPresetName(form, $"Preset {presets.Count + 1}");
                if (name == null) return false;
                if (!PutPreset(name, working, "Save Preset")) return false;
                if (!TrySavePresets("Save Preset")) return false;
                RefreshPresetBox(name);
                return true;
            }

            // Edit mode: open on the requested preset (falls back to current settings if it no longer exists)
            if (editMode && editPreset.Length > 0)
            {
                int start = presets.FindIndex(p => p.Name.Equals(editPreset, StringComparison.OrdinalIgnoreCase));
                if (start >= 0)
                {
                    working = presets[start].Settings.Clone();
                    Fill(working);
                    RefreshPresetBox(presets[start].Name);
                }
                else
                {
                    RefreshPresetBox();
                    form.Shown += (s, e) => MessageBox.Show(form,
                        "Preset \"" + editPreset + "\" was not found (deleted or renamed?).\n\n" +
                        "The current settings are shown instead.",
                        title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            else RefreshPresetBox();

            bool TrySavePresets(string caption)
            {
                try { KhaSettingsBase<T>.SavePresets(presets); return true; }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not save presets:\n" + ex.Message,
                        caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }

            // Adds or overwrites a preset by name. Returns false if the user says no.
            bool PutPreset(string name, T settings, string caption)
            {
                int existing = presets.FindIndex(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
                if (existing >= 0)
                {
                    if (MessageBox.Show(form, $"Overwrite preset \"{presets[existing].Name}\"?",
                            caption, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return false;
                    presets[existing] = new KhaPreset<T> { Name = name, Settings = settings.Clone() };
                }
                else presets.Add(new KhaPreset<T> { Name = name, Settings = settings.Clone() });
                return true;
            }

            // ---- Save ----
            savePreset.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                Read(working);
                string suggested = presetSel > 0
                    ? presets[presetSel - 1].Name
                    : $"Preset {presets.Count + 1}";
                string name = PromptPresetName(form, suggested);
                if (name == null) return;
                if (!PutPreset(name, working, "Save Preset")) return;
                if (!TrySavePresets("Save Preset")) return;
                RefreshPresetBox(name);
            };

            // ---- Delete ----
            deletePreset.Click += (s, e) =>
            {
                if (presetSel <= 0) return;
                int delIdx = presetSel - 1;
                if (MessageBox.Show(form, $"Delete preset \"{presets[delIdx].Name}\"?\n\nThis cannot be undone.",
                        "Delete Preset", MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    return;
                var removed = presets[delIdx];
                presets.RemoveAt(delIdx);
                if (!TrySavePresets("Delete Preset")) { presets.Insert(delIdx, removed); return; }
                RefreshPresetBox();          // grid values are left as-is
            };

            // ---- Export (window values -> .xlsx) ----
            exportPreset.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                Read(working);
                string presetName = presetSel > 0 ? presets[presetSel - 1].Name : null;
                if (presetName == null)
                {
                    presetName = PromptPresetName(form, title, "Export Preset", "Export");
                    if (presetName == null) return;
                }

                using var dlg = new SaveFileDialog
                {
                    Title = "Export Preset",
                    Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                    DefaultExt = "xlsx",
                    AddExtension = true,
                    OverwritePrompt = true,
                    FileName = KhaPresetExcel.SuggestFileName(cmd, presetName)
                };
                if (dlg.ShowDialog(form) != DialogResult.OK) return;

                try { KhaPresetExcel.Export(dlg.FileName, cmd, presetName, working); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not export the preset:\n" + ex.Message +
                        "\n\nIf the file is open in Excel, close it and try again.",
                        "Export Preset", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                MessageBox.Show(form, $"Preset \"{presetName}\" exported to:\n{dlg.FileName}",
                    "Export Preset", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            // ---- Import (.xlsx -> saved preset, loaded into the window) ----
            importPreset.Click += (s, e) =>
            {
                grid.EndEdit();
                using var dlg = new OpenFileDialog
                {
                    Title = "Import Preset",
                    Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                    CheckFileExists = true
                };
                if (dlg.ShowDialog(form) != DialogResult.OK) return;

                T imported;
                string fileName;
                var warnings = new List<string>();
                try { imported = (T)KhaPresetExcel.Import(dlg.FileName, typeof(T), out fileName, warnings); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not import the preset:\n" + ex.Message,
                        "Import Preset", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (warnings.Count > 0)
                {
                    string list = string.Join("\n", warnings.Take(15)) +
                                  (warnings.Count > 15 ? $"\n... and {warnings.Count - 15} more." : "");
                    if (MessageBox.Show(form, "Some values were not imported:\n\n" + list + "\n\nContinue with the import?",
                            "Import Preset", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        return;
                }

                string suggested = !string.IsNullOrWhiteSpace(fileName) ? fileName
                                 : Path.GetFileNameWithoutExtension(dlg.FileName);
                string name = PromptPresetName(form, suggested, "Import Preset", "Import");
                if (name == null) return;
                if (!PutPreset(name, imported, "Import Preset")) return;
                if (!TrySavePresets("Import Preset")) return;

                RefreshPresetBox(name);
                grid.CancelEdit();
                working = imported.Clone();
                Fill(working);
            };

            ok.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                Read(working);
                if (!OfferSaveNewPreset()) return;
                form.DialogResult = DialogResult.OK;
            };
            run.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                Read(working);
                if (!OfferSaveNewPreset()) return;
                runAfter = true;
                form.DialogResult = DialogResult.OK;
            };
            reset.Click += (s, e) =>
            {
                // Ask first: this replaces every value in the window (No is the default answer)
                if (MessageBox.Show(form, "Reset all settings in this window back to the default values?\n\n" +
                        "Nothing is saved until you click OK (or save the preset).",
                        "Defaults", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    return;
                grid.CancelEdit();
                working = new T();
                Fill(working);
                if (!editMode) RefreshPresetBox();   // edit mode: keep the preset being edited selected
            };

            // Top preset bar: [Preset:] [preset box] [Browse...] [New Preset] [Save Options ▾]
            var presetBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 38,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Padding = new Padding(5, 4, 5, 0)
            };
            var presetLabel = new Label { Text = "Preset:", AutoSize = true, Margin = new Padding(3, 9, 3, 3) };
            runTip.SetToolTip(askForPresetBox, "Checked = ask the user to choose an existing preset when the command starts");
            // Prompt User tooltip: the command's own description of what Prompt User does
            PropertyInfo promptProp = typeof(T).GetProperty(PromptUserName);
            runTip.AutoPopDelay = 20000;                         // long descriptions stay up long enough to read
            runTip.SetToolTip(promptUserBox, promptProp != null ? DescriptionOf(promptProp) : "Checked = the command asks its usual questions each run.");
            runTip.SetToolTip(presetNameBox, "The selected preset. Use Browse... to load one, Save Options to save, delete, export or import.");
            runTip.SetToolTip(newPreset, "Start a new preset from the default values (Save Options > Save to name it)");
            presetBar.Controls.AddRange(new Control[] { presetLabel, presetNameBox, browsePreset, newPreset, presetOptions });

            // Bottom right, RightToLeft: [Help] [Defaults] [OK] [Cancel]
            buttons.Controls.AddRange(new Control[] { cancel, ok, reset, help });
            // Bottom left: [Command | NAME] [Run] [ ] Prompt User [ ] Ask for Preset
            leftPanel.Controls.Add(commandLabel);
            leftPanel.Controls.Add(run);
            leftPanel.Controls.Add(promptUserBox);
            leftPanel.Controls.Add(askForPresetBox);
            bottomBar.Controls.Add(buttons);
            bottomBar.Controls.Add(leftPanel);       // added last so it docks first, at the far left

            // Docking: controls added later dock first -> preset bar (top), button bar (bottom),
            // grid fills the rest.
            form.Controls.Add(grid);
            form.Controls.Add(bottomBar);
            form.Controls.Add(presetBar);
            form.CancelButton = cancel;
            form.FormClosed += (s, e) =>
            {
                presetMenu.Dispose();
                runTip.Dispose();
                boldFont.Dispose();
                linkFont.Dispose();
            };

            if (AcApp.ShowModalDialog(form) != DialogResult.OK) return null;

            var ed = AcApp.DocumentManager.MdiActiveDocument?.Editor;

            // Edit mode with a preset selected: OK saves to that preset (current settings untouched)
            if (editMode && presetSel > 0)
            {
                var target = presets[presetSel - 1];
                target.Settings = working.Clone();
                try { KhaSettingsBase<T>.SavePresets(presets); }
                catch (System.Exception ex)
                {
                    MessageBox.Show("Could not save preset \"" + target.Name + "\":\n" + ex.Message,
                        title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return null;
                }
                ed?.WriteMessage("\n" + cmd + " preset \"" + target.Name + "\" saved.\n");
                return target.Name;
            }

            // Normal mode, or edit mode with no preset selected: OK saves the current settings
            KhaSettingsBase<T>.Apply(working);
            ed?.WriteMessage("\n" + title + " saved.\n");

            // Run: queue the command so it starts as soon as this settings command ends,
            // exactly as if you had typed it (activate = true brings AutoCAD to the front)
            if (runAfter)
            {
                var doc = AcApp.DocumentManager.MdiActiveDocument;
                if (doc != null)
                {
                    ed?.WriteMessage("Running " + cmd + "...\n");
                    doc.SendStringToExecute(cmd + " ", true, false, false);
                }
            }
            return "";
        }

        // Tag on a section header row in the grid
        sealed class SectionTag
        {
            public string Category = "";    // exactly as written in [Category]
            public string Label = "";       // numbered text shown, e.g. "2. Dimension Text"
        }

        // "TopToBottom" -> "Top To Bottom"
        static string EnumLabel(string name) => Regex.Replace(name, "(?<!^)([A-Z])", " $1");

        // ---- List editor: one item per row (used by [ListSetting]) ----
        // One column: "A, B, C". Two columns (SecondColumn set): "A=1; B=2" - each row pairs the
        // first column with the second (e.g. Layer = Label Text). Returns the new text, or null when cancelled.
        static string EditList(IWin32Window owner, string settingName, string itemName, string text, string help,
                               string secondColumn = null, string thirdColumn = null, List<string> thirdChoices = null)
        {
            bool pairs = !string.IsNullOrWhiteSpace(secondColumn);
            bool third = pairs && !string.IsNullOrWhiteSpace(thirdColumn);
            int cols = third ? 3 : pairs ? 2 : 1;
            thirdChoices ??= new List<string>();
            string thirdDefault = thirdChoices.Count > 0 ? thirdChoices[0] : "";
            string sep = (text ?? "").Contains(", ") ? ", " : ",";

            // Text -> rows
            var items = new List<string[]>();
            if (pairs)
            {
                foreach (string entry in (text ?? "").Split(';'))
                {
                    string e = entry.Trim();
                    if (e.Length == 0) continue;
                    int eq = e.IndexOf('=');
                    string first = eq < 0 ? e : e.Substring(0, eq).Trim();
                    string rest = eq < 0 ? "" : e.Substring(eq + 1).Trim();
                    if (!third) { items.Add(new[] { first, rest }); continue; }
                    int bar = rest.LastIndexOf('|');                  // "TEXT|DRAWING"
                    string second = bar < 0 ? rest : rest.Substring(0, bar).Trim();
                    string pick = bar < 0 ? thirdDefault : rest.Substring(bar + 1).Trim();
                    if (pick.Length == 0) pick = thirdDefault;
                    if (pick.Length > 0 && !thirdChoices.Contains(pick, StringComparer.OrdinalIgnoreCase))
                        thirdChoices.Add(pick);                         // keep a value that is no longer offered
                    items.Add(new[] { first, second, pick });
                }
            }
            else
                foreach (string x in (text ?? "").Split(','))
                    if (x.Trim().Length > 0) items.Add(new[] { x.Trim() });

            using var dlg = new KhaForm
            {
                Text = settingName,
                StartPosition = FormStartPosition.CenterParent,
                Size = third ? new Size(680, 520) : pairs ? new Size(560, 520) : new Size(460, 520),
                MinimumSize = new Size(360, 360),
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false,
                Font = SystemFonts.MessageBoxFont
            };

            var list = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = true,
                AllowUserToDeleteRows = true,
                AllowUserToResizeRows = false,
                RowHeadersWidth = 28,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = true,
                EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2,
                BackgroundColor = SystemColors.Window,
                BorderStyle = BorderStyle.FixedSingle,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
            };
            list.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Item",
                HeaderText = itemName,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = third ? 40 : pairs ? 55 : 100,
                SortMode = DataGridViewColumnSortMode.NotSortable
            });
            if (pairs)
                list.Columns.Add(new DataGridViewTextBoxColumn
                {
                    Name = "Second",
                    HeaderText = secondColumn,
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                    FillWeight = third ? 30 : 45,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                });
            if (third)
            {
                var combo = new DataGridViewComboBoxColumn
                {
                    Name = "Third",
                    HeaderText = thirdColumn,
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                    FillWeight = 30,
                    SortMode = DataGridViewColumnSortMode.NotSortable,
                    FlatStyle = FlatStyle.Flat,
                    DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton
                };
                foreach (string c in thirdChoices) combo.Items.Add(c);
                list.Columns.Add(combo);
                list.EditMode = DataGridViewEditMode.EditOnEnter;      // one click opens the dropdown
                list.DefaultValuesNeeded += (s, e) => e.Row.Cells[2].Value = thirdDefault;   // new rows
                list.DataError += (s, e) => e.ThrowException = false;
            }
            foreach (DataGridViewColumn c in list.Columns)
            {
                c.DefaultCellStyle.BackColor = InputBack;
                c.DefaultCellStyle.SelectionBackColor = InputSelected;
                c.DefaultCellStyle.SelectionForeColor = SystemColors.ControlText;
            }
            KhaGridSelection.UseOutline(list);      // selected rows: blue outline, no fill
            foreach (string[] item in items) list.Rows.Add(item);

            // One row's values, cleaned (characters that would break the stored text become spaces)
            string[] RowValues(DataGridViewRow r)
            {
                var v = new string[cols];
                for (int i = 0; i < cols; i++)
                {
                    string t = (Convert.ToString(r.Cells[i].Value) ?? "").Trim();
                    t = !pairs ? t.Replace(",", " ")
                      : i == 0 ? t.Replace(";", " ").Replace("=", " ")
                      : i == 1 && third ? t.Replace(";", " ").Replace("|", " ")
                      : t.Replace(";", " ");
                    v[i] = t.Trim();
                }
                if (third && v[2].Length == 0) v[2] = thirdDefault;
                return v;
            }

            List<string[]> Current()
            {
                list.EndEdit();
                var result = new List<string[]>();
                foreach (DataGridViewRow r in list.Rows)
                {
                    if (r.IsNewRow) continue;
                    string[] v = RowValues(r);
                    if (v[0].Length > 0) result.Add(v);       // a row needs its first column
                }
                return result;
            }

            void Reload(List<string[]> values, int select)
            {
                list.Rows.Clear();
                foreach (string[] v in values) list.Rows.Add(v);
                list.ClearSelection();
                if (select >= 0 && select < list.Rows.Count)
                {
                    list.Rows[select].Selected = true;
                    list.CurrentCell = list.Rows[select].Cells[0];
                }
            }

            Button Side(string caption, EventHandler click)
            {
                var b = new Button { Text = caption, Width = 96, Height = 28, Margin = new Padding(4, 2, 4, 2) };
                b.Click += click;
                return b;
            }

            var side = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                Width = 110,
                FlowDirection = FlowDirection.TopDown,
                Padding = new Padding(4, 4, 4, 0)
            };
            side.Controls.Add(Side("Add", (s, e) =>
            {
                // Jump to the blank row at the bottom and start typing there
                list.EndEdit();
                list.ClearSelection();
                list.CurrentCell = list.Rows[list.NewRowIndex].Cells[0];
                list.Focus();
                list.BeginEdit(true);
            }));
            side.Controls.Add(Side("Delete", (s, e) =>
            {
                list.EndEdit();
                var keep = new List<string[]>();
                foreach (DataGridViewRow r in list.Rows)
                    if (!r.IsNewRow && !r.Selected)
                    {
                        string[] v = RowValues(r);
                        if (v[0].Length > 0) keep.Add(v);
                    }
                Reload(keep, -1);
            }));
            side.Controls.Add(Side("Sort", (s, e) =>
            {
                List<string[]> values = Current();
                bool numeric = values.Count > 0 && values.All(v =>
                    double.TryParse(v[0], NumberStyles.Float, CultureInfo.InvariantCulture, out _));
                values = numeric
                    ? values.OrderBy(v => double.Parse(v[0], NumberStyles.Float, CultureInfo.InvariantCulture)).ToList()
                    : values.OrderBy(v => v[0], StringComparer.OrdinalIgnoreCase).ToList();
                Reload(values, -1);
            }));
            side.Controls.Add(Side("Remove Duplicates", (s, e) =>
            {
                // Same first column (and same third column, if any) = duplicate (the first one is kept)
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                List<string[]> values = Current().Where(v => seen.Add(third ? v[0] + "\u0001" + v[2] : v[0])).ToList();
                Reload(values, -1);
            }));
            side.Controls[side.Controls.Count - 1].Height = 44;

            var countLabel = new Label { AutoSize = true, ForeColor = SystemColors.GrayText, Margin = new Padding(8, 10, 8, 0) };
            string plural = Regex.IsMatch(itemName, "(s|x|z|ch|sh)$", RegexOptions.IgnoreCase) ? "es" : "s";
            void UpdateCount()
            {
                int n = Current().Count;
                countLabel.Text = n + " " + (pairs ? "row" : itemName.ToLowerInvariant()) + (n == 1 ? "" : pairs ? "s" : plural);
            }
            list.RowsAdded += (s, e) => UpdateCount();
            list.RowsRemoved += (s, e) => UpdateCount();
            list.CellEndEdit += (s, e) => UpdateCount();

            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Width = 80, Height = 28 };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Width = 80, Height = 28 };
            var bottom = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 42,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(6, 6, 6, 6)
            };
            bottom.Controls.Add(cancel);
            bottom.Controls.Add(ok);
            bottom.Controls.Add(countLabel);
            dlg.AcceptButton = ok;
            dlg.CancelButton = cancel;

            dlg.Controls.Add(list);
            dlg.Controls.Add(side);
            dlg.Controls.Add(bottom);
            UpdateCount();

            // Enter while typing in a cell finishes the cell instead of closing the window
            dlg.FormClosing += (s, e) =>
            {
                if (dlg.DialogResult == DialogResult.OK && list.IsCurrentCellInEditMode)
                {
                    list.EndEdit();
                }
            };

            if (dlg.ShowDialog(owner) != DialogResult.OK) return null;
            return third ? string.Join("; ", Current().Select(v => v[0] + "=" + v[1] + "|" + v[2]))
                 : pairs ? string.Join("; ", Current().Select(v => v[0] + "=" + v[1]))
                 : string.Join(sep, Current().Select(v => v[0]));
        }

        // ---- Help: command section + shared sections ----
        static string BuildHelp<T>(T proto, bool hasFolder, bool hasList = false) where T : KhaSettingsBase<T>, new()
        {
            string c = proto.CommandName;
            string specific = (proto.HelpText ?? "").TrimEnd();
            string folderHelp = !hasFolder ? "" :
                "FOLDER SETTINGS (Browse... button):\r\n" +
                "   - Browse... opens a folder picker and fills in the folder.\r\n" +
                "   - The Relative checkbox decides how the folder is stored:\r\n" +
                "        checked   - relative to the drawing's folder (e.g. ..\\GIS or Received),\r\n" +
                "                    so one setting works on every project with the same folder\r\n" +
                "                    layout. Needs the drawing to be saved.\r\n" +
                "        unchecked - a full path (e.g. C:\\GIS\\Parcels or a network path).\r\n" +
                "   - Ticking or unticking the checkbox converts the folder shown. Typing a\r\n" +
                "     folder ticks or unticks it for you. Blank = the drawing's folder.\r\n" +
                "   - A folder on a different drive than the drawing can't be relative, so the\r\n" +
                "     full path is used and you are told.\r\n" +
                "\r\n";
            if (hasList)
                folderHelp +=
                    "LIST SETTINGS (Edit list... button):\r\n" +
                    "   - Edit list... opens the list as a table, one entry per row.\r\n" +
                    "   - Click Add (or type in the blank row at the bottom) to add an entry.\r\n" +
                    "     Select rows and press Delete (or click Delete) to remove them.\r\n" +
                    "     Sort and Remove Duplicates tidy the list.\r\n" +
                    "   - OK puts the list back in the Value cell (comma separated). You can still\r\n" +
                    "     type the list there directly.\r\n" +
                    "   - A two-column table (e.g. Layer and Label Text) works the same way:\r\n" +
                    "     each row pairs them, add as many rows as you need. In the Value cell\r\n" +
                    "     it shows as LAYER=TEXT; LAYER=TEXT. A third column (e.g. Drawing) is a\r\n" +
                    "     dropdown; it shows as LAYER=TEXT|DRAWING.\r\n" +
                    "\r\n";
            return (specific.Length > 0 ? specific + "\r\n\r\n" : "") +
                "USING THIS WINDOW:\r\n" +
                "   - Type or pick values in the yellow Value column. The Description column\r\n" +
                "     says what each setting does (hovering over the setting name shows it too).\r\n" +
                "   - Click a section header (▾ / ▸) to hide or show that section.\r\n" +
                "     Set-once sections may start hidden. Hidden sections stay hidden until\r\n" +
                "     you close AutoCAD.\r\n" +
                "   - Values you have changed are shown in bold: they differ from the selected\r\n" +
                "     preset as saved (or, with no preset selected, from the last saved\r\n" +
                "     settings). Click Reset on a row to put just that setting back to the\r\n" +
                "     preset / saved value. Defaults puts everything back to the defaults.\r\n" +
                "   - A greyed-out setting has no effect with the other settings as they are\r\n" +
                "     now (its description says which setting turns it on). It is still\r\n" +
                "     saved with its value.\r\n" +
                "\r\n" +
                folderHelp +
                "ASK FOR PRESET (checkbox at the bottom-left, right of Run):\r\n" +
                "   When on, " + c + " first lists your saved presets on the command\r\n" +
                "   line and asks:\r\n" +
                "      Enter preset name or number [?=List/Skip] <Skip>:\r\n" +
                "   - Type a preset name or its list number to run with that preset.\r\n" +
                "     Part of a name works if it matches only one preset.\r\n" +
                "   - Press Enter (or type S) to Skip and use the settings in this window.\r\n" +
                "   - Type ? to list the presets again. Esc cancels " + c + ".\r\n" +
                "   The preset is used for that run only - your settings are not changed.\r\n" +
                "   If no presets are saved, the prompt is skipped.\r\n" +
                "\r\n" +
                "PRESETS (preset bar at the top: Preset box + Browse... + Save Options):\r\n" +
                "   - The Preset box shows the selected preset (Select Preset = none).\r\n" +
                "   - Browse... lists your saved presets. Type to filter, then double-click\r\n" +
                "     one (or select it and press Enter / Select) to load it into this\r\n" +
                "     window, then click OK. None clears the selection but keeps the values.\r\n" +
                "   Save Options menu:\r\n" +
                "   - Save   - store the values in this window as a preset (no limit).\r\n" +
                "   - Delete - remove the selected preset (greyed out when none is\r\n" +
                "              selected).\r\n" +
                "   - Export - save the values in this window to an Excel file.\r\n" +
                "   - Import - load a preset from an Excel file.\r\n" +
                "   - Defaults puts every setting back to its original value.\r\n" +
                "\r\n" +
                "RUN (button at the bottom-left, next to the command name):\r\n" +
                "   Run does what OK does - it saves the values shown in this window - then\r\n" +
                "   closes the window and runs " + c + " right away, as if you had typed it.\r\n" +
                "   Handy for trying a change. If Ask For Preset is on, " + c + " asks for\r\n" +
                "   a preset first as usual. Run is not shown when this window is opened\r\n" +
                "   from Edit Preset in the Command Sequence builder.\r\n" +
                "\r\n" +
                "OPENED FROM EDIT PRESET (Command Sequence builder):\r\n" +
                "   The title shows what you are editing. OK saves the values to the\r\n" +
                "   selected preset and the sequence step uses it. With Select Preset\r\n" +
                "   showing, OK saves the current settings instead.\r\n" +
                "\r\n" +
                "EXPORT / IMPORT (Excel .xlsx):\r\n" +
                "   - Export saves the values currently in this window to an Excel\r\n" +
                "     file, named after the selected preset (you are asked for a name if no\r\n" +
                "     preset is selected). Use it to share presets with coworkers.\r\n" +
                "   - In Excel, edit only the Value column. True/false and dropdown settings\r\n" +
                "     have an in-cell list. Don't change the Key column.\r\n" +
                "   - Import reads the file, saves it as a preset (you can rename it)\r\n" +
                "     and loads it into this window. Click OK to use it.\r\n" +
                "   - Settings missing from the file, or with invalid values, use their\r\n" +
                "     defaults - you are told which ones before the import finishes.\r\n" +
                "   - Close the file in Excel before importing or re-exporting it.";
        }

        static void ShowHelp(IWin32Window owner, string settingsTitle, string text) =>
            KhaHelpView.Show(owner, settingsTitle.Replace("Settings", "Help"), text, new Size(660, 640));

        // ---- Browse: pick a saved preset ----
        // Returns the preset name, "" for None (clear the selection), or null if cancelled.
        static string BrowsePresets(IWin32Window owner, List<string> names, string current)
        {
            using var dlg = new KhaForm
            {
                Text = "Browse Presets",
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(460, 400),
                MinimumSize = new Size(360, 280),
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };

            var topBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 36,
                ColumnCount = 2,
                Padding = new Padding(6, 6, 6, 0)
            };
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var lbl = new Label { Text = "Search:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 6, 0) };
            var search = new TextBox { Dock = DockStyle.Fill };
            topBar.Controls.Add(lbl, 0, 0);
            topBar.Controls.Add(search, 1, 0);

            var list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                HideSelection = false,
                HeaderStyle = ColumnHeaderStyle.Nonclickable
            };
            list.Columns.Add("Preset", 400);

            var status = new Label { Dock = DockStyle.Bottom, Height = 20, Padding = new Padding(6, 3, 0, 0), ForeColor = SystemColors.GrayText };

            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(5) };
            var cancelBtn = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var selectBtn = new Button { Text = "Select", Enabled = false };
            var noneBtn = new Button { Text = "None", Width = 75 };
            bar.Controls.AddRange(new Control[] { cancelBtn, selectBtn, noneBtn });   // shows as [None] [Select] [Cancel]

            void Filter()
            {
                string[] words = search.Text.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                string keep = list.SelectedItems.Count > 0 ? list.SelectedItems[0].Text : current;

                list.BeginUpdate();
                list.Items.Clear();
                foreach (string n in names)
                {
                    if (!words.All(w => n.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0)) continue;
                    list.Items.Add(new ListViewItem(n) { Tag = n });
                }
                list.EndUpdate();

                ListViewItem sel = list.Items.Cast<ListViewItem>()
                    .FirstOrDefault(i => string.Equals(i.Text, keep, StringComparison.OrdinalIgnoreCase))
                    ?? (list.Items.Count > 0 ? list.Items[0] : null);
                if (sel != null) { sel.Selected = true; sel.EnsureVisible(); }
                selectBtn.Enabled = list.SelectedItems.Count > 0;

                status.Text = names.Count == 0
                    ? "No saved presets yet - use Save Options > Save."
                    : words.Length == 0
                        ? names.Count + " saved preset(s)"
                        : list.Items.Count + " of " + names.Count + " preset(s) match \"" + search.Text.Trim() + "\"";
            }

            string result = null;
            void Pick()
            {
                if (list.SelectedItems.Count == 0) return;
                result = list.SelectedItems[0].Tag as string;
                dlg.DialogResult = DialogResult.OK;
            }

            search.TextChanged += (s, e) => Filter();
            search.KeyDown += (s, e) =>
            {
                // Up/Down move through the results while typing; Enter picks
                if ((e.KeyCode == Keys.Down || e.KeyCode == Keys.Up) && list.Items.Count > 0)
                {
                    int i = list.SelectedIndices.Count > 0 ? list.SelectedIndices[0] : -1;
                    i = Math.Max(0, Math.Min(list.Items.Count - 1, i + (e.KeyCode == Keys.Down ? 1 : -1)));
                    list.Items[i].Selected = true;
                    list.Items[i].EnsureVisible();
                    e.Handled = e.SuppressKeyPress = true;
                }
                else if (e.KeyCode == Keys.Enter)
                {
                    Pick();
                    e.Handled = e.SuppressKeyPress = true;
                }
            };
            list.SelectedIndexChanged += (s, e) => selectBtn.Enabled = list.SelectedItems.Count > 0;
            list.DoubleClick += (s, e) => Pick();
            list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { Pick(); e.Handled = true; } };
            selectBtn.Click += (s, e) => Pick();
            noneBtn.Click += (s, e) => { result = ""; dlg.DialogResult = DialogResult.OK; };

            dlg.Controls.Add(list);
            dlg.Controls.Add(topBar);
            dlg.Controls.Add(status);
            dlg.Controls.Add(bar);
            dlg.CancelButton = cancelBtn;
            dlg.Resize += (s, e) => list.Columns[0].Width = Math.Max(120, list.ClientSize.Width - 4);
            dlg.Shown += (s, e) => { Filter(); search.Focus(); };

            return dlg.ShowDialog(owner) == DialogResult.OK ? result : null;
        }

        // ---- Small name-entry dialog for presets ----
        static string PromptPresetName(IWin32Window owner, string suggested,
                                       string title = "Save Preset", string okText = "Save")
        {
            using var dlg = new KhaForm
            {
                Text = title,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent,
                ClientSize = new Size(320, 105),
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };
            var lbl = new Label { Text = "Preset name:", Location = new Point(12, 12), AutoSize = true };
            var txt = new TextBox { Text = suggested, Location = new Point(12, 34), Width = 296, MaxLength = 40 };
            var btnOk = new Button { Text = okText, Location = new Point(152, 68), DialogResult = DialogResult.OK };
            var btnCancel = new Button { Text = "Cancel", Location = new Point(233, 68), DialogResult = DialogResult.Cancel };
            dlg.Controls.AddRange(new Control[] { lbl, txt, btnOk, btnCancel });
            dlg.AcceptButton = btnOk;
            dlg.CancelButton = btnCancel;
            dlg.Shown += (s, e) => { txt.Focus(); txt.SelectAll(); };

            while (dlg.ShowDialog(owner) == DialogResult.OK)
            {
                string name = txt.Text.Trim();
                if (name.Length == 0 || name == PresetPlaceholder)
                {
                    MessageBox.Show(dlg, "Enter a preset name.", title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    continue;
                }
                return name;
            }
            return null;
        }
    }

    // =====================================================================
    //  HELP WINDOW  (shared by every settings window and the sequence window)
    // =====================================================================
    // Shows the plain-text help as formatted text, so every command's help gets the same look
    // without rewriting it. It recognises, in the plain text:
    //   - the first line                       -> title (large, bold)
    //   - "HEADING:" or "HEADING (note):"      -> section heading (bold, coloured; note in grey)
    //   - "- item" / "1. step"                 -> bullet / numbered item with a hanging indent
    //   - "COMMAND       - what it does"       -> command name in bold, then its description
    //   - lines that continue an item          -> joined into one paragraph that wraps to the window
    // Loads pictures from the bundle's Icons folder (next to the DLL) for use in the windows.
    // The file is read into memory, so it is not locked. Returns null if the file is missing.
    internal static class KhaIcons
    {
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        static extern bool DestroyIcon(IntPtr handle);

        public static Bitmap? Load(string file)
        {
            try
            {
                string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
                string path = Path.Combine(dir, "Icons", file);
                if (!File.Exists(path)) return null;
                using var ms = new MemoryStream(File.ReadAllBytes(path));
                using var img = Image.FromStream(ms);
                return new Bitmap(img);
            }
            catch { return null; }
        }

        // Same, as a window (title bar) icon.
        public static Icon? LoadIcon(string file)
        {
            using var bmp = Load(file);
            if (bmp == null) return null;
            IntPtr h = bmp.GetHicon();
            try
            {
                using var tmp = Icon.FromHandle(h);
                return (Icon)tmp.Clone();
            }
            finally { DestroyIcon(h); }
        }
    }

    // Selection shown as a blue outline around the row instead of a coloured fill.
    // Selected cells keep exactly the colours they have when not selected.
    internal static class KhaGridSelection
    {
        public static void UseOutline(DataGridView grid, Func<DataGridViewRow, bool>? noOutline = null)
        {
            grid.CellFormatting += (s, e) =>
            {
                if (e.RowIndex < 0 || e.CellStyle == null) return;
                e.CellStyle.SelectionBackColor = e.CellStyle.BackColor.IsEmpty ? SystemColors.Window : e.CellStyle.BackColor;
                e.CellStyle.SelectionForeColor = e.CellStyle.ForeColor.IsEmpty ? SystemColors.WindowText : e.CellStyle.ForeColor;
            };
            grid.RowPostPaint += (s, e) =>
            {
                if (e.RowIndex < 0 || e.RowIndex >= grid.Rows.Count) return;
                DataGridViewRow row = grid.Rows[e.RowIndex];
                bool selected = row.Selected;
                if (!selected)
                    foreach (DataGridViewCell c in row.Cells)
                        if (c.Selected) { selected = true; break; }
                if (!selected || (noOutline != null && noOutline(row))) return;

                int left = grid.RowHeadersVisible ? grid.RowHeadersWidth : 0;
                int width = Math.Min(grid.Columns.GetColumnsWidth(DataGridViewElementStates.Visible) - grid.HorizontalScrollingOffset,
                                     e.RowBounds.Width - left);
                var r = new Rectangle(e.RowBounds.X + left + 1, e.RowBounds.Y + 1, width - 3, e.RowBounds.Height - 3);
                using (var pen = new Pen(SystemColors.Highlight, 2f))
                    e.Graphics.DrawRectangle(pen, r);
            };
            grid.SelectionChanged += (s, e) => grid.Invalidate();   // clear the outline from the old row
        }
    }

    // "Command | NAME" for the bottom bar of the KHA windows, with NAME in bold
    internal static class KhaCommandLabel
    {
        public static Control Create(string command, Form form)
        {
            var bold = new Font(form.Font, FontStyle.Bold);
            form.FormClosed += (s, e) => bold.Dispose();
            var panel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(5, 12, 8, 0),           // vertically centred in the 40 px bar
                Padding = Padding.Empty
            };
            var prefix = new Label { Text = "Command |", AutoSize = true, Margin = Padding.Empty };
            var name = new Label
            {
                Text = command,
                AutoSize = true,
                Margin = new Padding(2, 0, 0, 0),
                Font = bold,
                ForeColor = SystemColors.ControlText,
                UseMnemonic = false
            };
            panel.Controls.Add(prefix);
            panel.Controls.Add(name);
            return panel;
        }
    }

    // Every KHA window is a KhaForm: it shows the duck (Icons\duck_16.png) in the title bar
    // instead of the AutoCAD icon. Without the file it keeps the default icon.
    // AutoCAD's ShowModalDialog puts its own icon on the window, so the duck is set again
    // once the window has loaded and again when it is shown.
    internal class KhaForm : Form
    {
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        const int WM_SETICON = 0x0080;
        static readonly IntPtr ICON_SMALL = IntPtr.Zero, ICON_BIG = new IntPtr(1);

        static Icon? _duck, _duckBig;
        static bool _loaded;

        public KhaForm()
        {
            if (!_loaded)
            {
                _loaded = true;
                _duck = KhaIcons.LoadIcon("duck_16.png");
                _duckBig = KhaIcons.LoadIcon("duck_64.png") ?? _duck;   // Alt+Tab / taskbar size
            }
            ApplyDuck();
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            ApplyDuck();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            ApplyDuck();
        }

        void ApplyDuck()
        {
            if (_duck == null) return;
            ShowIcon = true;
            if (!ReferenceEquals(Icon, _duck)) Icon = _duck;
            if (IsHandleCreated)
            {
                SendMessage(Handle, WM_SETICON, ICON_SMALL, _duck.Handle);
                SendMessage(Handle, WM_SETICON, ICON_BIG, (_duckBig ?? _duck).Handle);
            }
        }
    }

    // A box that looks like a text box but only displays text: no cursor, no highlighting,
    // no typing. Used for the selected preset / sequence name, which are picked with Browse...
    internal class KhaDisplayBox : Label
    {
        public KhaDisplayBox()
        {
            AutoSize = false;
            Height = 23;
            BorderStyle = BorderStyle.FixedSingle;
            BackColor = SystemColors.Window;
            ForeColor = SystemColors.WindowText;
            TextAlign = ContentAlignment.MiddleLeft;
            AutoEllipsis = true;      // long names end in ... instead of being cut off
            UseMnemonic = false;      // show an & in a name as-is
            Padding = new Padding(2, 0, 2, 0);
        }
    }

    internal static class KhaHelpView
    {
        static readonly Regex BulletRx = new Regex(@"^(-|\*|•|\d+\.)\s+(.*)$");
        static readonly Regex TermRx = new Regex(@"^([A-Z][A-Z0-9_]*(?: [A-Z0-9_]+)?)\s{2,}-\s+(.*)$");
        static readonly Color HeadingColor = Color.FromArgb(31, 78, 121);

        sealed class Para
        {
            public string Kind = "text";   // title, heading, gap, text, bullet, term
            public int Indent;              // leading spaces in the plain text
            public string Marker = "";      // bullet marker or command name
            public string Text = "";
        }

        public static void Show(IWin32Window owner, string title, string text, Size size)
        {
            using var dlg = new KhaForm
            {
                Text = title,
                StartPosition = FormStartPosition.CenterParent,
                Size = size,
                MinimumSize = new Size(450, 300),
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false,
                BackColor = SystemColors.Window
            };
            var box = new RichTextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BorderStyle = BorderStyle.None,
                BackColor = SystemColors.Window,
                ScrollBars = RichTextBoxScrollBars.Vertical,
                DetectUrls = false,
                ShortcutsEnabled = true
            };
            var page = new Panel { Dock = DockStyle.Fill, Padding = new Padding(18, 14, 6, 4), BackColor = SystemColors.Window };
            page.Controls.Add(box);
            var close = new Button { Text = "Close", DialogResult = DialogResult.OK };
            var bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 40,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(5),
                BackColor = SystemColors.Control
            };
            bar.Controls.Add(close);
            dlg.Controls.Add(page);
            dlg.Controls.Add(bar);
            dlg.AcceptButton = close;
            dlg.CancelButton = close;

            using var titleFont = new Font("Segoe UI", 13f, FontStyle.Bold);
            using var headFont = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            using var bodyFont = new Font("Segoe UI", 9.75f, FontStyle.Regular);
            using var boldFont = new Font("Segoe UI", 9.75f, FontStyle.Bold);
            using var gapFont = new Font("Segoe UI", 5f, FontStyle.Regular);
            Render(box, Parse(text ?? ""), titleFont, headFont, bodyFont, boldFont, gapFont);

            dlg.Shown += (s, e) => { box.SelectionStart = 0; box.SelectionLength = 0; box.ScrollToCaret(); close.Focus(); };
            dlg.ShowDialog(owner);
        }

        static bool IsHeading(string t)
        {
            if (!t.EndsWith(":")) return false;
            string head = t.Split(new[] { " (" }, StringSplitOptions.None)[0];
            var letters = head.Where(char.IsLetter).ToList();
            return letters.Count >= 2 && letters.All(char.IsUpper);
        }

        static List<Para> Parse(string text)
        {
            var paras = new List<Para>();
            bool blank = true, first = true;
            foreach (string raw in text.Replace("\r\n", "\n").Split('\n'))
            {
                string line = raw.TrimEnd();
                if (line.Trim().Length == 0)
                {
                    if (!blank) paras.Add(new Para { Kind = "gap" });
                    blank = true;
                    continue;
                }
                int indent = line.Length - line.TrimStart().Length;
                string t = line.Trim();
                Para last = paras.Count > 0 ? paras[paras.Count - 1] : null;
                Match m;

                if (first) { paras.Add(new Para { Kind = "title", Text = t }); first = false; }
                else if (indent == 0 && IsHeading(t)) paras.Add(new Para { Kind = "heading", Text = t.TrimEnd(':') });
                else if (indent > 0 && (m = TermRx.Match(t)).Success)
                    paras.Add(new Para { Kind = "term", Indent = indent, Marker = m.Groups[1].Value, Text = m.Groups[2].Value });
                else if ((m = BulletRx.Match(t)).Success)
                    paras.Add(new Para
                    {
                        Kind = "bullet",
                        Indent = indent,
                        Marker = m.Groups[1].Value == "-" || m.Groups[1].Value == "*" ? "•" : m.Groups[1].Value,
                        Text = m.Groups[2].Value
                    });
                else if (!blank && last != null && (last.Kind == "bullet" || last.Kind == "term" || last.Kind == "text") &&
                         (indent > last.Indent || (last.Kind == "text" && indent == last.Indent)))
                    last.Text += " " + t;                                   // a wrapped line: join it
                else paras.Add(new Para { Kind = "text", Indent = indent, Text = t });
                blank = false;
            }
            return paras;
        }

        static void Render(RichTextBox box, List<Para> paras, Font titleFont, Font headFont, Font bodyFont, Font boldFont, Font gapFont)
        {
            void Run(string s, Font f, Color c)
            {
                box.SelectionStart = box.TextLength;
                box.SelectionLength = 0;
                box.SelectionFont = f;
                box.SelectionColor = c;
                box.SelectedText = s;
            }
            void Paragraph(int indentPx, int hangPx)
            {
                box.SelectionStart = box.TextLength;
                box.SelectionLength = 0;
                box.SelectionIndent = indentPx;
                box.SelectionHangingIndent = hangPx;
                box.SelectionTabs = hangPx > 0 ? new[] { indentPx + hangPx } : new int[0];
            }

            Color body = SystemColors.ControlText, grey = SystemColors.GrayText;
            for (int i = 0; i < paras.Count; i++)
            {
                Para p = paras[i];
                bool lastPara = i == paras.Count - 1;
                int indentPx = Math.Min(60, p.Indent * 5);
                switch (p.Kind)
                {
                    case "title":
                        Paragraph(0, 0);
                        Run(p.Text, titleFont, HeadingColor);
                        break;
                    case "heading":
                        Paragraph(0, 0);
                        int open = p.Text.IndexOf(" (", StringComparison.Ordinal);
                        if (open > 0)
                        {
                            Run(p.Text.Substring(0, open), headFont, HeadingColor);
                            Run(" " + p.Text.Substring(open + 1), bodyFont, grey);
                        }
                        else Run(p.Text, headFont, HeadingColor);
                        break;
                    case "gap":
                        Paragraph(0, 0);
                        Run(" ", gapFont, body);
                        break;
                    case "bullet":
                        int hang = p.Marker.Length > 2 ? 24 : 18;
                        Paragraph(indentPx, hang);
                        Run(p.Marker + "\t", p.Marker == "•" ? bodyFont : boldFont, p.Marker == "•" ? HeadingColor : body);
                        Run(p.Text, bodyFont, body);
                        break;
                    case "term":
                        Paragraph(indentPx, 18);
                        Run(p.Marker, boldFont, body);
                        Run("  –  " + p.Text, bodyFont, body);
                        break;
                    default:
                        Paragraph(indentPx, 0);
                        Run(p.Text, bodyFont, body);
                        break;
                }
                if (!lastPara) Run("\n", p.Kind == "gap" ? gapFont : bodyFont, body);
            }
        }
    }
}
