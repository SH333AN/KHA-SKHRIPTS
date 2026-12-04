// KhaSettingsMenu.cs - The universal settings window for every KHA Ribbon command.
//
// Call it from a command's settings command:
//
//     [CommandMethod("TEXTFLIPSETTINGS")]
//     public void ShowSettings() => KhaSettingsMenu.Show<TextFlipSettings>();
//
// The window reads the options from the settings class (any public property with a
// [Category] attribute) and builds:
//   - Setting | Value | Description grid, grouped and numbered by category.
//     The shared "Prompt Defaults" section is always last.
//     bool = checkbox, enum = dropdown, int/short/double = validated number, string = text.
//   - Help (command help from the settings class + shared preset/export help)
//   - Preset box + Browse... button: the box shows the selected preset (or "Select Preset");
//     Browse... opens a searchable list of your saved presets (type to filter, double-click to pick)
//   - Preset Options menu: Save / Delete / Export / Import (Excel via KhaPresetExcel)
//   - Defaults / OK / Cancel   (Run is at the bottom-left, next to the command label)
//   - "Command | TEXTFLIP" label in the bottom-left corner: the command this window belongs to
//     (the settings class's CommandName), so you always know which command you are editing.
//     The Run button sits just to its right.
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
    }

    public static class KhaSettingsMenu
    {
        const string PresetPlaceholder = "Select Preset";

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

            using var form = new Form
            {
                Text = title,
                Size = new Size(proto.WindowWidth, proto.WindowHeight),
                MinimumSize = new Size(Math.Min(proto.WindowWidth, 940), 400),
                StartPosition = FormStartPosition.CenterScreen,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };

            // ---- Settings shown in the grid: command categories first, Prompt Defaults last ----
            List<PropertyInfo> props = typeof(T)
                .GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanWrite && p.CanRead && p.GetCustomAttribute<CategoryAttribute>() != null)
                .OrderBy(p => p.GetCustomAttribute<CategoryAttribute>().Category == KhaSettingsBase<T>.PromptCategory ? 1 : 0)
                .ThenBy(p => p.GetCustomAttribute<CategoryAttribute>().Category)
                .ToList();
            bool hasFolder = props.Any(p => p.GetCustomAttribute<FolderPathAttribute>() != null);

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
            if (hasFolder)   // narrow column that holds the Browse... buttons
                grid.Columns.Add(new DataGridViewTextBoxColumn
                { Name = "Action", HeaderText = "", Width = 90 });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Description",
                HeaderText = "Description",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            });
            grid.Columns["Description"].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.Columns["Description"].DefaultCellStyle.ForeColor = SystemColors.GrayText;
            foreach (DataGridViewColumn c in grid.Columns) c.SortMode = DataGridViewColumnSortMode.NotSortable;

            int descCol = grid.Columns["Description"].Index;
            int actionCol = hasFolder ? grid.Columns["Action"].Index : -1;

            // Adds a row with the setting name and description in the right columns
            int NewRow(string setting, string desc)
            {
                var vals = new object[grid.Columns.Count];
                for (int i = 0; i < vals.Length; i++) vals[i] = "";
                vals[0] = setting;
                vals[descCol] = desc;
                return grid.Rows.Add(vals);
            }

            DataGridViewRow RowOf(string propName) =>
                grid.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => r.Tag is PropertyInfo q && q.Name == propName);

            bool suppress = false;      // true while the code (not the user) changes cell values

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
                        var hr = grid.Rows[NewRow(label, "")];
                        hr.ReadOnly = true;
                        hr.DefaultCellStyle.BackColor = SystemColors.ControlLight;
                        hr.DefaultCellStyle.SelectionBackColor = SystemColors.ControlLight;
                        hr.DefaultCellStyle.SelectionForeColor = SystemColors.ControlText;
                        hr.DefaultCellStyle.Font = new Font(grid.Font, FontStyle.Bold);
                        lastCat = cat;
                    }

                    string name = p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
                    string desc = proto.DescriptionFor(p.Name)
                               ?? p.GetCustomAttribute<DescriptionAttribute>()?.Description ?? "";

                    var row = grid.Rows[NewRow(name, desc)];
                    row.Tag = p;
                    object v = p.GetValue(s);

                    if (p.PropertyType == typeof(bool))
                        row.Cells[1] = new DataGridViewCheckBoxCell { Value = v is bool b && b };
                    else if (p.PropertyType.IsEnum)
                    {
                        var combo = new DataGridViewComboBoxCell
                        {
                            DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton,
                            FlatStyle = FlatStyle.Flat
                        };
                        foreach (string n in Enum.GetNames(p.PropertyType)) combo.Items.Add(EnumLabel(n));
                        combo.Value = EnumLabel(Convert.ToString(v) ?? "");
                        row.Cells[1] = combo;
                    }
                    else
                        row.Cells[1].Value = Convert.ToString(v, CultureInfo.InvariantCulture);

                    if (hasFolder)
                    {
                        if (p.GetCustomAttribute<FolderPathAttribute>() != null)
                            row.Cells[actionCol] = new DataGridViewButtonCell { Value = "Browse...", FlatStyle = FlatStyle.System };
                        else
                            row.Cells[actionCol].ReadOnly = true;
                    }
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
                try { FillCore(s); SyncRelativeBoxes(); }
                finally { suppress = false; }
            }

            // ---- Read grid back into settings (setters still clamp ranges) ----
            void Read(T s)
            {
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
            var commandLabel = new Label
            {
                Text = "Command | " + cmd,
                AutoSize = true,
                Margin = new Padding(5, 12, 8, 0)            // vertically centred in the 40 px bar
            };
            var ok = new Button { Text = "OK" };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var reset = new Button { Text = "Defaults", Width = 80 };
            // Run: save like OK, close, then run the command (not offered in Edit Preset mode)
            var run = new Button { Text = "Run", Width = 70, Visible = !editMode, Margin = new Padding(3, 8, 3, 3) };
            var runTip = new ToolTip();
            runTip.SetToolTip(run, "Save these settings, close, and run " + cmd);
            bool runAfter = false;

            // ---- Preset Options button + menu ----
            var savePreset = new ToolStripMenuItem("Save") { ToolTipText = "Save the values in this window as a preset" };
            var deletePreset = new ToolStripMenuItem("Delete") { Enabled = false, ToolTipText = "Delete the preset selected in the dropdown" };
            var exportPreset = new ToolStripMenuItem("Export") { ToolTipText = "Export the values in this window to an Excel file" };
            var importPreset = new ToolStripMenuItem("Import") { ToolTipText = "Import a preset from an Excel file" };
            var presetMenu = new ContextMenuStrip { ShowItemToolTips = true };
            presetMenu.Items.AddRange(new ToolStripItem[]
            {
                savePreset, deletePreset, new ToolStripSeparator(), exportPreset, importPreset
            });
            var presetOptions = new Button { Text = "Preset Options \u25BE", Width = 115 };
            presetOptions.Click += (s, e) => presetMenu.Show(presetOptions, new Point(0, presetOptions.Height));

            var help = new Button { Text = "Help", Width = 70 };
            help.Click += (s, e) => ShowHelp(form, title, BuildHelp(proto, hasFolder));

            // Selected preset: shown as text, picked with Browse... (0 = none, n = presets[n - 1])
            var presetNameBox = new TextBox
            {
                ReadOnly = true,
                Width = 180,
                BackColor = SystemColors.Window,
                Margin = new Padding(3, 5, 3, 3)
            };
            var browsePreset = new Button { Text = "Browse...", Width = 75 };
            int presetSel = 0;

            // ---- Title: in edit mode it shows what OK will save to ----
            void UpdateTitle()
            {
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
                presetNameBox.Text = presetSel > 0 ? presets[presetSel - 1].Name : PresetPlaceholder;
                deletePreset.Enabled = presetSel > 0;
                UpdateTitle();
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
                form.DialogResult = DialogResult.OK;
            };
            run.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                Read(working);
                runAfter = true;
                form.DialogResult = DialogResult.OK;
            };
            reset.Click += (s, e) =>
            {
                working = new T();
                Fill(working);
                if (!editMode) RefreshPresetBox();   // edit mode: keep the preset being edited selected
            };

            // Right side, RightToLeft: [Help] [preset box] [Browse...] [Preset Options ▾] [Defaults] [OK] [Cancel]
            buttons.Controls.AddRange(new Control[] { cancel, ok, reset, presetOptions, browsePreset, presetNameBox, help });
            // Left side: [Command | NAME] [Run]
            leftPanel.Controls.Add(commandLabel);
            leftPanel.Controls.Add(run);
            bottomBar.Controls.Add(buttons);
            bottomBar.Controls.Add(leftPanel);       // added last so it docks first, at the far left
            form.Controls.Add(grid);
            form.Controls.Add(bottomBar);
            form.CancelButton = cancel;
            form.FormClosed += (s, e) => { presetMenu.Dispose(); runTip.Dispose(); };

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

        // "TopToBottom" -> "Top To Bottom"
        static string EnumLabel(string name) => Regex.Replace(name, "(?<!^)([A-Z])", " $1");

        // ---- Help: command section + shared sections ----
        static string BuildHelp<T>(T proto, bool hasFolder) where T : KhaSettingsBase<T>, new()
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
            return (specific.Length > 0 ? specific + "\r\n\r\n" : "") +
                folderHelp +
                "ASK FOR PRESET (Prompt Defaults):\r\n" +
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
                "PRESETS (preset box + Browse... + Preset Options):\r\n" +
                "   - The box next to Help shows the selected preset (Select Preset = none).\r\n" +
                "   - Browse... lists your saved presets. Type to filter, then double-click\r\n" +
                "     one (or select it and press Enter / Select) to load it into this\r\n" +
                "     window, then click OK. None clears the selection but keeps the values.\r\n" +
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

        static void ShowHelp(IWin32Window owner, string settingsTitle, string text)
        {
            using var dlg = new Form
            {
                Text = settingsTitle.Replace("Settings", "Help"),
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(640, 600),
                MinimumSize = new Size(450, 300),
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };
            var box = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = SystemColors.Window,
                Font = new Font("Consolas", 9.5f),
                Text = text
            };
            var close = new Button { Text = "Close", DialogResult = DialogResult.OK };
            var bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 40,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(5)
            };
            bar.Controls.Add(close);
            dlg.Controls.Add(box);
            dlg.Controls.Add(bar);
            dlg.AcceptButton = close;
            dlg.CancelButton = close;
            dlg.Shown += (s, e) => { box.SelectionLength = 0; close.Focus(); };
            dlg.ShowDialog(owner);
        }

        // ---- Browse: pick a saved preset ----
        // Returns the preset name, "" for None (clear the selection), or null if cancelled.
        static string BrowsePresets(IWin32Window owner, List<string> names, string current)
        {
            using var dlg = new Form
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
                    ? "No saved presets yet - use Preset Options > Save."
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
            using var dlg = new Form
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
}
