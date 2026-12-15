// KHASEQUENCE - Run a sequence of KHA Ribbon commands, each with its own settings preset
//
// COMMANDS:
//   KHASEQUENCE          - Run a saved sequence by name. A small prompt opens at the cursor:
//                          type to search your sequences by keyword (name, command or preset)
//                          and pick from the list that drops down below the box.
//                          Enter on the pre-filled name = the last sequence run or edited.
//   KHASEQUENCEBUILDER   - Open the sequence builder: pick commands, put them in order,
//                          choose a settings preset for each step, save/load sequences, Run.
//
// HOW IT WORKS:
//   - The command list is built automatically from every [CommandMethod] in this DLL
//     (settings commands, KHARIBBONRELOAD, KHARIBBONUPDATE and the sequence commands
//     themselves are left out). New commands you add to the DLL show up on their own.
//   - A command's settings class is found by name: TextFlipCommand -> TextFlipSettings,
//     ParcelNumCommand -> ParcelNumSettings, LayoutNumCommand -> LayoutNumSettings, etc.
//   - The Preset dropdown lists the presets saved in that command's settings window.
//     "(Current settings)" = use whatever is saved in the settings window now.
//   - For each step the chosen preset is applied IN MEMORY only while that step runs,
//     then the command's saved settings are put back. Your settings files are not changed.
//   - Each command still asks its own prompts. Turn off Prompt User in a preset to
//     have that step run without stopping.
//   - The whole sequence is one UNDO step.
//   - Prompt User (checkbox between Run and Command) overrides the Prompt User setting of
//     the preset / current settings for that step only:
//        filled square = use the preset's own Prompt User setting (default)
//        checked       = force Prompt User ON for the step (the command asks its questions)
//        unchecked     = force Prompt User OFF for the step (runs without stopping)
//     Nothing is saved to the preset - it only applies while the step runs.
//   - Command Description (column before Settings Preset) shows what the step's command
//     does. It updates when you change the command and is read from the command's Help.
//   - Sequence box (top bar) shows the loaded sequence as text. Its Browse... button lists
//     your saved sequences (filter by name, command or preset) and loads the one you pick.
//   - Bottom-left corner: "Command | KHASEQUENCE" followed by the Run button (the same
//     layout as the settings windows). Run runs the sequence shown in the grid.
//   - Browse (next to each Command) searches the commands by keyword: command name,
//     settings window title, and the command's Help text.
//
//   - Export Sequence saves the steps AND every preset the steps use to one Excel file
//     (sheet "Sequence" + one sheet per preset). Import Sequence reads it back: the
//     presets are added to each command's preset list and the sequence is saved.
//
// Sequences are saved to %APPDATA%\KHARibbon\KHASequences.json

#nullable disable

using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml.Linq;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: CommandClass(typeof(KHARibbon.KhaSequenceCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  DATA
    // =====================================================================
    public class SequenceStep
    {
        public bool Enabled { get; set; } = true;
        public string Command { get; set; } = "";
        public string Preset { get; set; } = "";     // "" = current settings
        public bool? PromptUser { get; set; } = null; // null = use the preset's setting; true/false = override
    }

    public class KhaSequence
    {
        public string Name { get; set; } = "";
        public bool StopOnError { get; set; } = true;
        public List<SequenceStep> Steps { get; set; } = new List<SequenceStep>();

        public KhaSequence Clone() =>
            JsonSerializer.Deserialize<KhaSequence>(JsonSerializer.Serialize(this));
    }

    internal static class KhaSequenceStore
    {
        static string Folder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "KHARibbon");
        static string FilePath => Path.Combine(Folder, "KHASequences.json");
        static string LastPath => Path.Combine(Folder, "KHASequenceLast.json");

        public static List<KhaSequence> Load()
        {
            try
            {
                if (File.Exists(FilePath))
                {
                    var list = JsonSerializer.Deserialize<List<KhaSequence>>(File.ReadAllText(FilePath));
                    if (list != null) return list.Where(s => !string.IsNullOrWhiteSpace(s.Name)).ToList();
                }
            }
            catch { }
            return new List<KhaSequence>();
        }

        public static void Save(List<KhaSequence> list)
        {
            Directory.CreateDirectory(Folder);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(list, new JsonSerializerOptions { WriteIndented = true }));
        }

        // The steps shown when the window opens (last run or last edited)
        public static KhaSequence LoadLast()
        {
            try
            {
                if (File.Exists(LastPath))
                    return JsonSerializer.Deserialize<KhaSequence>(File.ReadAllText(LastPath)) ?? new KhaSequence();
            }
            catch { }
            return new KhaSequence();
        }

        public static void SaveLast(KhaSequence s)
        {
            try
            {
                Directory.CreateDirectory(Folder);
                File.WriteAllText(LastPath, JsonSerializer.Serialize(s, new JsonSerializerOptions { WriteIndented = true }));
            }
            catch { }
        }
    }

    // =====================================================================
    //  COMMAND DISCOVERY + RUNNING (reflection, so no other files change)
    // =====================================================================
    internal class SequenceCommandInfo
    {
        public string Name;
        public Type CommandType;
        public MethodInfo Method;
        public Type SettingsType;      // null = command has no settings class

        string _title, _help;
        bool _read;

        // Settings window title, e.g. "Text Flipper Settings" ("" if none)
        public string Title { get { ReadText(); return _title; } }

        // First line of the command's Help text, used as a short description
        public string Description
        {
            get
            {
                ReadText();
                string first = (_help ?? "").Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                                            .FirstOrDefault() ?? "";
                if (first.Length == 0) first = _title;
                return first.Trim();
            }
        }

        // One-line description for the builder grid: first Help line without the leading
        // "COMMAND NAME - " (e.g. "TEXT FLIP - Fix wrong-way text" -> "Fix wrong-way text")
        public string ShortDescription
        {
            get
            {
                string d = Description;
                int dash = d.IndexOf(" - ", StringComparison.Ordinal);
                if (dash > 0 && dash < 40)
                {
                    string prefix = d.Substring(0, dash);
                    if (prefix.Equals(prefix.ToUpperInvariant(), StringComparison.Ordinal))   // ALL-CAPS name
                        d = d.Substring(dash + 3).Trim();
                }
                if (d.Length > 0) d = char.ToUpperInvariant(d[0]) + d.Substring(1);
                return d;
            }
        }

        // Everything the Browse search looks through
        public string SearchText
        {
            get
            {
                ReadText();
                return Name + " " + CommandType.Name + " " + _title + " " + _help;
            }
        }

        void ReadText()
        {
            if (_read) return;
            _read = true;
            _title = ""; _help = "";
            if (SettingsType == null) return;
            try
            {
                object s = Activator.CreateInstance(SettingsType);
                _title = SettingsType.GetProperty("WindowTitle")?.GetValue(s) as string ?? "";
                _help = SettingsType.GetProperty("HelpText")?.GetValue(s) as string ?? "";
            }
            catch { }
        }
    }

    internal static class SequenceRegistry
    {
        public const string CurrentLabel = "(Current settings)";
        public const string NoSettingsLabel = "(No settings)";

        static readonly HashSet<string> Skip = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "KHARIBBONRELOAD", "KHARIBBONUPDATE", "KHASEQUENCE", "KHASEQUENCEBUILDER"
        };

        static List<SequenceCommandInfo> _commands;
        public static List<SequenceCommandInfo> Commands => _commands ??= Discover();

        static List<SequenceCommandInfo> Discover()
        {
            var result = new List<SequenceCommandInfo>();
            Type[] types;
            try { types = Assembly.GetExecutingAssembly().GetTypes(); }
            catch (ReflectionTypeLoadException ex) { types = ex.Types.Where(t => t != null).ToArray(); }

            foreach (Type t in types)
            {
                if (!t.IsClass) continue;
                foreach (MethodInfo m in t.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static))
                {
                    var attr = m.GetCustomAttribute<CommandMethodAttribute>();
                    if (attr == null || m.GetParameters().Length != 0) continue;
                    string name = (attr.GlobalName ?? "").ToUpperInvariant();
                    if (name.Length == 0 || Skip.Contains(name) || name.EndsWith("SETTINGS")) continue;
                    if (result.Any(r => r.Name == name)) continue;

                    result.Add(new SequenceCommandInfo
                    {
                        Name = name,
                        CommandType = t,
                        Method = m,
                        SettingsType = FindSettingsType(types, t)
                    });
                }
            }
            return result.OrderBy(r => r.Name).ToList();
        }

        // TextFlipCommand -> TextFlipSettings (must have a public static Current property)
        static Type FindSettingsType(Type[] types, Type commandType)
        {
            string baseName = commandType.Name;
            if (baseName.EndsWith("Command")) baseName = baseName.Substring(0, baseName.Length - "Command".Length);
            Type st = types.FirstOrDefault(x =>
                x.Namespace == commandType.Namespace &&
                x.Name.Equals(baseName + "Settings", StringComparison.OrdinalIgnoreCase));
            if (st == null || st.GetProperty("Current", BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy) == null) return null;
            return st;
        }

        public static SequenceCommandInfo Find(string name) =>
            string.IsNullOrWhiteSpace(name) ? null
            : Commands.FirstOrDefault(c => c.Name.Equals(name.Trim(), StringComparison.OrdinalIgnoreCase));

        static IEnumerable LoadPresetObjects(SequenceCommandInfo c)
        {
            if (c?.SettingsType == null) return null;
            MethodInfo lp = c.SettingsType.GetMethod("LoadPresets", BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy, null, Type.EmptyTypes, null);
            if (lp == null) return null;
            try { return lp.Invoke(null, null) as IEnumerable; }
            catch { return null; }
        }

        public static List<string> PresetNames(SequenceCommandInfo c)
        {
            var names = new List<string>();
            IEnumerable presets = LoadPresetObjects(c);
            if (presets == null) return names;
            foreach (object p in presets)
            {
                string n = p?.GetType().GetProperty("Name")?.GetValue(p) as string;
                if (!string.IsNullOrWhiteSpace(n)) names.Add(n);
            }
            return names;
        }

        public static object PresetSettings(SequenceCommandInfo c, string presetName)
        {
            IEnumerable presets = LoadPresetObjects(c);
            if (presets == null) return null;
            foreach (object p in presets)
            {
                Type pt = p?.GetType();
                string n = pt?.GetProperty("Name")?.GetValue(p) as string;
                if (n != null && n.Equals(presetName, StringComparison.OrdinalIgnoreCase))
                    return pt.GetProperty("Settings")?.GetValue(p);
            }
            return null;
        }

        // Opens the command's settings window (KhaSettingsMenu) to edit a preset.
        // presetName "" = edit the current settings. Returns the preset the step should use
        // ("" = current settings), or null if the window was cancelled.
        public static string EditSettings(SequenceCommandInfo c, string presetName)
        {
            MethodInfo show = typeof(KhaSettingsMenu).GetMethod("Show", BindingFlags.Public | BindingFlags.Static);
            if (show == null) throw new InvalidOperationException("The settings window (KhaSettingsMenu) was not found.");
            MethodInfo typed;
            try { typed = show.MakeGenericMethod(c.SettingsType); }
            catch (ArgumentException)
            {
                throw new InvalidOperationException(c.Name + " does not use the shared settings window yet.");
            }
            try { return typed.Invoke(null, new object[] { presetName ?? "" }) as string; }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }

        // Settings currently saved for a command (what "(Current settings)" uses)
        public static object CurrentSettings(SequenceCommandInfo c) =>
            c?.SettingsType?.GetProperty("Current", BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy)?.GetValue(null);

        // Adds a preset to a command's saved presets (or replaces one with the same name).
        public static void PutPreset(SequenceCommandInfo c, string presetName, object settings)
        {
            Type t = c.SettingsType;
            MethodInfo load = t.GetMethod("LoadPresets", BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy, null, Type.EmptyTypes, null);
            MethodInfo save = t.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy).FirstOrDefault(x => x.Name == "SavePresets" && x.GetParameters().Length == 1);
            if (load == null || save == null) throw new InvalidOperationException(c.Name + " settings do not support presets.");

            var list = (IList)load.Invoke(null, null);
            Type presetType = list.GetType().GetGenericArguments()[0];
            object preset = Activator.CreateInstance(presetType);
            presetType.GetProperty("Name").SetValue(preset, presetName);
            presetType.GetProperty("Settings").SetValue(preset, settings);

            int idx = -1;
            for (int i = 0; i < list.Count; i++)
                if (string.Equals(presetType.GetProperty("Name").GetValue(list[i]) as string, presetName, StringComparison.OrdinalIgnoreCase))
                { idx = i; break; }
            if (idx >= 0) list[idx] = preset; else list.Add(preset);
            save.Invoke(null, new object[] { list });
        }

        // Runs one step. Returns null on success, or a problem message.
        //   presetName  "" = current settings, otherwise a saved preset.
        //   promptUser  null = leave the settings' own Prompt User alone; true/false = override it
        //               for this step only (in memory - nothing is written to disk).
        public static string RunStep(SequenceCommandInfo c, string presetName, bool? promptUser = null)
        {
            PropertyInfo current = null;
            object original = null;
            bool swapped = false;

            bool usePreset = !string.IsNullOrWhiteSpace(presetName);
            if (c.SettingsType != null && (usePreset || promptUser.HasValue))
            {
                current = c.SettingsType.GetProperty("Current", BindingFlags.Public | BindingFlags.Static | BindingFlags.FlattenHierarchy);
                if (current == null || !current.CanWrite)
                    return "this command's settings do not support presets in a sequence.";

                original = current.GetValue(null);
                object source = original;
                if (usePreset)
                {
                    source = PresetSettings(c, presetName);
                    if (source == null)
                        return "preset \"" + presetName + "\" was not found (deleted or renamed?).";
                }

                // Work on a copy so the saved settings / preset are never changed
                object copy = c.SettingsType.GetMethod("Clone", Type.EmptyTypes)?.Invoke(source, null) ?? source;
                if (promptUser.HasValue)
                    c.SettingsType.GetProperty("PromptUser")?.SetValue(copy, promptUser.Value);

                current.SetValue(null, copy);        // in memory only
                swapped = true;
            }

            try
            {
                object target = c.Method.IsStatic ? null : Activator.CreateInstance(c.CommandType);
                c.Method.Invoke(target, null);
                return null;
            }
            catch (TargetInvocationException ex)
            {
                return "error: " + (ex.InnerException?.Message ?? ex.Message);
            }
            catch (System.Exception ex)
            {
                return "error: " + ex.Message;
            }
            finally
            {
                if (swapped) current.SetValue(null, original);   // put the saved settings back
            }
        }
    }

    // =====================================================================
    //  COMMANDS
    // =====================================================================
    public class KhaSequenceCommand
    {
        const string NewSequenceLabel = "-- New Sequence --";

        // ---------------- KHASEQUENCEBUILDER (builder window) ----------------
        [CommandMethod("KHASEQUENCEBUILDER", CommandFlags.Modal)]
        public void ShowBuilder()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            if (SequenceRegistry.Commands.Count == 0)
            {
                doc.Editor.WriteMessage("\nKHASEQUENCEBUILDER: no commands found in the KHA Ribbon DLL.\n");
                return;
            }

            KhaSequence toRun = ShowDialog();
            if (toRun == null) return;
            RunSequence(doc, toRun);
        }

        // ---------------- KHASEQUENCE (run a saved sequence) ----------------
        [CommandMethod("KHASEQUENCE", CommandFlags.Modal)]
        public void RunByName()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            Editor ed = doc.Editor;

            List<KhaSequence> saved = KhaSequenceStore.Load();
            if (saved.Count == 0)
            {
                ed.WriteMessage("\nKHASEQUENCE: no saved sequences. Create one with KHASEQUENCEBUILDER.\n");
                return;
            }

            // Pre-filled with the last sequence run or edited (if it is still saved).
            // Type to search by keyword; the matches drop down below the box.
            string lastName = KhaSequenceStore.LoadLast().Name ?? "";
            KhaSequence lastSeq = saved.FirstOrDefault(x => x.Name.Equals(lastName, StringComparison.OrdinalIgnoreCase));

            KhaSequence seq = PickSequenceByTyping(saved, lastSeq?.Name);
            if (seq == null) return;                    // Esc, or clicked away
            KhaSequenceStore.SaveLast(seq);
            RunSequence(doc, seq);
        }

        // ---- KHASEQUENCE prompt: type a keyword, matches drop down below the box ----
        // A small borderless window opens next to the cursor, like the dynamic-input prompt.
        //   - Pre-filled (and selected) with the last sequence, so Enter runs it straight away.
        //   - Typing filters the list by keyword: every word must be in the sequence name,
        //     one of its commands, or one of its presets. Name matches are listed first.
        //   - Up / Down move through the list, Enter (or a click on a sequence) picks, Esc cancels.
        //     The row under the mouse is highlighted, so the list works like a menu.
        // Returns the chosen sequence, or null if cancelled.
        static KhaSequence PickSequenceByTyping(List<KhaSequence> saved, string lastName)
        {
            const int Width = 400, RowHeight = 18, MaxRows = 10;

            using var form = new KhaForm
            {
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.Manual,
                ShowInTaskbar = false,
                KeyPreview = true,
                BackColor = Color.FromArgb(60, 60, 60),
                Padding = new Padding(1),                        // thin dark outline
                Width = Width
            };

            var inner = new Panel { Dock = DockStyle.Fill, BackColor = SystemColors.Window };
            var prompt = new Label
            {
                Text = "Sequence name to run" + (string.IsNullOrEmpty(lastName) ? "" : " <" + lastName + ">") + ":",
                AutoSize = false,
                Dock = DockStyle.Top,
                Height = 22,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(6, 0, 0, 0),
                BackColor = Color.FromArgb(235, 235, 235)
            };
            var box = new TextBox { Dock = DockStyle.Top, BorderStyle = BorderStyle.FixedSingle, Text = lastName ?? "" };
            var list = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                IntegralHeight = false,
                ItemHeight = RowHeight,
                DrawMode = DrawMode.OwnerDrawFixed
            };
            var hint = new Label
            {
                AutoSize = false,
                Dock = DockStyle.Bottom,
                Height = 18,
                ForeColor = SystemColors.GrayText,
                Padding = new Padding(6, 1, 0, 0),
                BackColor = Color.FromArgb(245, 245, 245)
            };
            inner.Controls.Add(list);
            inner.Controls.Add(hint);
            inner.Controls.Add(box);
            inner.Controls.Add(prompt);
            form.Controls.Add(inner);

            // Item shown in the list: the sequence plus its commands, greyed
            var shown = new List<KhaSequence>();

            string Describe(KhaSequence sq) =>
                sq.Name + "     " + string.Join(", ", sq.Steps.Select(x => x.Command).Distinct());

            void Filter(bool all)
            {
                string[] words = all ? new string[0]
                    : box.Text.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                string keep = list.SelectedIndex >= 0 && list.SelectedIndex < shown.Count ? shown[list.SelectedIndex].Name : lastName;

                bool Matches(KhaSequence sq, bool nameOnly)
                {
                    string hay = nameOnly ? sq.Name
                        : sq.Name + " " + string.Join(" ", sq.Steps.Select(x => x.Command)) + " " +
                          string.Join(" ", sq.Steps.Select(x => x.Preset));
                    return words.All(w => hay.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0);
                }

                var byName = saved.Where(sq => Matches(sq, true)).ToList();
                var byOther = saved.Where(sq => !byName.Contains(sq) && Matches(sq, false)).ToList();

                shown.Clear();
                shown.AddRange(byName);
                shown.AddRange(byOther);

                list.BeginUpdate();
                list.Items.Clear();
                foreach (var sq in shown) list.Items.Add(Describe(sq));
                list.EndUpdate();

                int sel = shown.FindIndex(x => x.Name.Equals(keep ?? "", StringComparison.OrdinalIgnoreCase));
                if (sel < 0 && shown.Count > 0) sel = 0;
                if (sel >= 0) list.SelectedIndex = sel;

                int rows = Math.Max(1, Math.Min(MaxRows, shown.Count));
                form.Height = 2 + prompt.Height + box.Height + rows * RowHeight + hint.Height;
                hint.Text = shown.Count == 0
                    ? "No sequence matches \"" + box.Text.Trim() + "\""
                    : (words.Length == 0 ? saved.Count + " sequence(s)" : shown.Count + " of " + saved.Count + " match") +
                      "   -  Click or Enter = run, Esc = cancel";
                list.Invalidate();
            }

            list.DrawItem += (s, e) =>
            {
                e.DrawBackground();
                if (e.Index < 0 || e.Index >= shown.Count) return;
                string text = (string)list.Items[e.Index];
                string name = shown[e.Index].Name;
                bool selected = (e.State & DrawItemState.Selected) != 0;
                using (var bold = new Font(e.Font, FontStyle.Regular))
                {
                    var rect = new Rectangle(e.Bounds.X + 6, e.Bounds.Y, e.Bounds.Width - 6, e.Bounds.Height);
                    TextRenderer.DrawText(e.Graphics, name, bold, rect,
                        selected ? SystemColors.HighlightText : SystemColors.WindowText,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                    int nameWidth = TextRenderer.MeasureText(e.Graphics, name, bold, new Size(int.MaxValue, e.Bounds.Height),
                        TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width;
                    var rect2 = new Rectangle(e.Bounds.X + 6 + nameWidth + 12, e.Bounds.Y,
                                              Math.Max(0, e.Bounds.Width - nameWidth - 18), e.Bounds.Height);
                    string cmds = text.Substring(name.Length).Trim();
                    TextRenderer.DrawText(e.Graphics, cmds, bold, rect2,
                        selected ? SystemColors.HighlightText : SystemColors.GrayText,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
                e.DrawFocusRectangle();
            };

            KhaSequence result = null;
            void Pick()
            {
                if (list.SelectedIndex < 0 || list.SelectedIndex >= shown.Count) { System.Media.SystemSounds.Beep.Play(); return; }
                result = shown[list.SelectedIndex];
                form.DialogResult = DialogResult.OK;
            }

            // Typing filters. (Initial text is set before this is hooked up, so the first fill shows everything.)
            Filter(true);
            box.TextChanged += (s, e) => Filter(false);

            box.KeyDown += (s, e) =>
            {
                if ((e.KeyCode == Keys.Down || e.KeyCode == Keys.Up) && shown.Count > 0)
                {
                    int i = Math.Max(0, Math.Min(shown.Count - 1, list.SelectedIndex + (e.KeyCode == Keys.Down ? 1 : -1)));
                    list.SelectedIndex = i;
                    e.Handled = e.SuppressKeyPress = true;
                }
                else if (e.KeyCode == Keys.Enter)
                {
                    Pick();
                    e.Handled = e.SuppressKeyPress = true;
                }
            };
            // Click a sequence to run it; the row under the mouse is highlighted like a menu
            list.Cursor = Cursors.Hand;
            list.MouseMove += (s, e) =>
            {
                int i = list.IndexFromPoint(e.Location);
                if (i >= 0 && i < shown.Count && i != list.SelectedIndex) list.SelectedIndex = i;
            };
            list.MouseClick += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                int i = list.IndexFromPoint(e.Location);
                if (i < 0 || i >= shown.Count) return;       // clicked below the last row
                list.SelectedIndex = i;
                Pick();
            };
            list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { Pick(); e.Handled = true; } };
            form.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) { form.DialogResult = DialogResult.Cancel; e.Handled = true; }
            };

            // Open near the cursor (where the dynamic-input prompt would be): just below and to the
            // right of it, not under it. Near the right or bottom edge of the screen it flips to the
            // left of / above the cursor instead, so it always stays on screen and clear of the cursor.
            const int Gap = 24;
            Point at = Cursor.Position;
            Rectangle area = Screen.FromPoint(at).WorkingArea;
            void PlaceNearCursor()
            {
                int x = at.X + Gap;
                if (x + form.Width > area.Right) x = at.X - Gap - form.Width;
                int y = at.Y + Gap;
                if (y + form.Height > area.Bottom) y = at.Y - Gap - form.Height;
                x = Math.Max(area.Left, Math.Min(x, area.Right - form.Width));
                y = Math.Max(area.Top, Math.Min(y, area.Bottom - form.Height));
                form.Location = new Point(x, y);
            }
            form.Load += (s, e) => PlaceNearCursor();

            bool ready = false;
            form.Shown += (s, e) =>
            {
                PlaceNearCursor();                // again, in case AutoCAD moved the window while showing it
                box.Focus();
                box.SelectAll();                  // typing replaces the pre-filled name
                ready = true;
            };
            // Clicking away from the prompt cancels it. Not once a sequence has been picked: the
            // window loses focus while it closes after a pick, and that must not undo the pick.
            form.Deactivate += (s, e) =>
            {
                if (ready && result == null && !form.IsDisposed) form.DialogResult = DialogResult.Cancel;
            };

            // Owned by the AutoCAD window (like the builder), so focus returns to AutoCAD when it closes.
            // persist: false - otherwise AutoCAD restores the window's last saved position (top left)
            AcApp.ShowModalDialog(new AcadWindowOwner(AcApp.MainWindow.Handle), form, false);

            // Give the keyboard and mouse back to the drawing, so the steps' prompts and picks work
            if (result != null)
            {
                try { Autodesk.AutoCAD.Internal.Utils.SetFocusToDwgView(); } catch { }
            }
            return result;                                 // null if cancelled (Esc or clicked away)
        }

        // Wraps the AutoCAD main window handle so it can own a WinForms window
        sealed class AcadWindowOwner : IWin32Window
        {
            public AcadWindowOwner(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }

        // ---------------- Run ----------------
        static void RunSequence(Document doc, KhaSequence seq)
        {
            Editor ed = doc.Editor;
            var steps = seq.Steps.Where(s => s.Enabled && !string.IsNullOrWhiteSpace(s.Command)).ToList();
            string title = string.IsNullOrWhiteSpace(seq.Name) ? "unsaved sequence" : "\"" + seq.Name + "\"";

            if (steps.Count == 0)
            {
                ed.WriteMessage("\nKHASEQUENCE: " + title + " has no enabled steps.\n");
                return;
            }

            ed.WriteMessage("\nKHASEQUENCE: running " + title + " (" + steps.Count + " step(s))...");
            int done = 0;
            var problems = new List<string>();
            bool stopped = false;

            for (int i = 0; i < steps.Count; i++)
            {
                SequenceStep st = steps[i];
                string presetText = string.IsNullOrWhiteSpace(st.Preset) ? "current settings" : "preset \"" + st.Preset + "\"";
                if (st.PromptUser.HasValue) presetText += ", Prompt User " + (st.PromptUser.Value ? "on" : "off");
                ed.WriteMessage("\n\n=== Step " + (i + 1) + " of " + steps.Count + ": " + st.Command + " (" + presetText + ") ===");

                SequenceCommandInfo info = SequenceRegistry.Find(st.Command);
                string problem = info == null
                    ? "command not found in the KHA Ribbon DLL."
                    : SequenceRegistry.RunStep(info, st.Preset, st.PromptUser);

                if (problem == null) { done++; continue; }

                ed.WriteMessage("\n   Step " + (i + 1) + " " + st.Command + ": " + problem);
                problems.Add("Step " + (i + 1) + " " + st.Command + ": " + problem);
                if (seq.StopOnError)
                {
                    stopped = true;
                    break;
                }
            }

            string msg = "\n\nKHASEQUENCE: " + title + " finished - " + done + " of " + steps.Count + " step(s) ran.";
            if (stopped) msg += " Stopped at the first problem (Stop If A Step Fails is on).";
            if (problems.Count > 0) msg += "\n   Problems:\n   - " + string.Join("\n   - ", problems);
            ed.WriteMessage(msg + "\n");
        }

        // ---------------- Builder window ----------------
        static KhaSequence ShowDialog()
        {
            List<KhaSequence> saved = KhaSequenceStore.Load();
            KhaSequence working = KhaSequenceStore.LoadLast();
            List<string> commandNames = SequenceRegistry.Commands.Select(c => c.Name).ToList();

            using var form = new KhaForm
            {
                Text = "KHA Command Sequence",
                Size = new Size(1440, 520),
                MinimumSize = new Size(1320, 400),
                StartPosition = FormStartPosition.CenterScreen,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false
            };

            // ---- Top bar: saved sequences ----
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 38, Padding = new Padding(5), WrapContents = false };
            var seqLabel = new Label { Text = "Sequence:", AutoSize = true, Margin = new Padding(3, 8, 3, 3) };
            var seqNameBox = new KhaDisplayBox { Width = 240, Margin = new Padding(3, 5, 3, 3) };   // display only: can't be selected or typed in
            var browseSeq = new Button { Text = "Browse...", Width = 75 };
            var newSeq = new Button { Text = "New Sequence", Width = 100 };
            var saveSeq = new Button { Text = "Save Sequence", Width = 105 };
            var deleteSeq = new Button { Text = "Delete Sequence", Width = 110, Enabled = false };
            var exportSeq = new Button { Text = "Export Sequence", Width = 110 };
            var importSeq = new Button { Text = "Import Sequence", Width = 110 };
            top.Controls.AddRange(new Control[] { seqLabel, seqNameBox, browseSeq, newSeq, saveSeq, deleteSeq, exportSeq, importSeq });

            // ---- Step grid ----
            var grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                EditMode = DataGridViewEditMode.EditOnEnter,
                BackgroundColor = SystemColors.Window,
                BorderStyle = BorderStyle.None
            };
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Step", HeaderText = "Step", ReadOnly = true, Width = 45 });
            grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Run", HeaderText = "Run", Width = 45 });
            grid.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "PromptUser",
                HeaderText = "Prompt User",
                ThreeState = true,                              // filled square = use the preset's setting
                TrueValue = CheckState.Checked,
                FalseValue = CheckState.Unchecked,
                IndeterminateValue = CheckState.Indeterminate,
                Width = 80
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Command", HeaderText = "Command", ReadOnly = true, Width = 200 });
            grid.Columns.Add(new DataGridViewButtonColumn
            {
                Name = "Browse",
                HeaderText = "",
                Text = "Browse...",
                UseColumnTextForButtonValue = true,
                Width = 75,
                FlatStyle = FlatStyle.System
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Description",
                HeaderText = "Command Description",
                ReadOnly = true,
                Width = 300,
                DefaultCellStyle = { ForeColor = SystemColors.GrayText }
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Preset",
                HeaderText = "Settings Preset",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            });
            grid.Columns.Add(new DataGridViewButtonColumn
            {
                Name = "Edit",
                HeaderText = "",
                Text = "Edit Preset",
                UseColumnTextForButtonValue = true,
                Width = 90,
                FlatStyle = FlatStyle.System
            });
            foreach (DataGridViewColumn c in grid.Columns) c.SortMode = DataGridViewColumnSortMode.NotSortable;

            // Command and Settings Preset are light yellow (the columns you fill in), like the settings window.
            // The Browse... button sits inside the Command column and the Edit Preset button inside the
            // Settings Preset column: same yellow, no divider between them, and one heading across both.
            Color inputBack = Color.FromArgb(255, 255, 210);
            foreach (string name in new[] { "Command", "Browse", "Preset", "Edit" })
                grid.Columns[name].DefaultCellStyle.BackColor = inputBack;

            // Selected step: a blue outline around the row instead of a blue fill.
            // Selected cells keep their normal colours; RowPostPaint draws the outline.
            foreach (DataGridViewColumn c in grid.Columns)
            {
                Color back = c.DefaultCellStyle.BackColor.IsEmpty ? SystemColors.Window : c.DefaultCellStyle.BackColor;
                Color fore = c.DefaultCellStyle.ForeColor.IsEmpty ? SystemColors.WindowText : c.DefaultCellStyle.ForeColor;
                c.DefaultCellStyle.SelectionBackColor = back;
                c.DefaultCellStyle.SelectionForeColor = fore;
            }
            grid.RowPostPaint += (s, e) =>
            {
                if (!grid.Rows[e.RowIndex].Selected) return;
                int width = Math.Min(grid.Columns.GetColumnsWidth(DataGridViewElementStates.Visible) - grid.HorizontalScrollingOffset,
                                     e.RowBounds.Width);
                var r = new Rectangle(e.RowBounds.X + 1, e.RowBounds.Y + 1, width - 3, e.RowBounds.Height - 3);
                using (var pen = new Pen(SystemColors.Highlight, 2f))
                    e.Graphics.DrawRectangle(pen, r);
            };
            grid.SelectionChanged += (s, e) => grid.Invalidate();   // clear the outline from the old row

            int commandCol = grid.Columns["Command"].Index, browseCol = grid.Columns["Browse"].Index;
            int presetCol = grid.Columns["Preset"].Index, editCol = grid.Columns["Edit"].Index;
            grid.CellPainting += (s, e) =>
            {
                bool isMain = e.ColumnIndex == commandCol || e.ColumnIndex == presetCol;      // text part
                bool isButton = e.ColumnIndex == browseCol || e.ColumnIndex == editCol;       // its button part
                if (e.RowIndex >= 0)
                {
                    if (isMain)
                        e.AdvancedBorderStyle.Right = DataGridViewAdvancedCellBorderStyle.None;
                    return;
                }
                if (e.RowIndex == -1 && (isMain || isButton))
                {
                    Rectangle r = e.CellBounds;
                    e.Graphics.FillRectangle(SystemBrushes.Window, r);
                    using (var pen = new Pen(grid.GridColor))
                    {
                        e.Graphics.DrawLine(pen, r.Left, r.Bottom - 1, r.Right - 1, r.Bottom - 1);
                        if (isButton)
                            e.Graphics.DrawLine(pen, r.Right - 1, r.Top, r.Right - 1, r.Bottom - 1);
                    }
                    if (isMain)
                        TextRenderer.DrawText(e.Graphics, grid.Columns[e.ColumnIndex].HeaderText,
                            grid.ColumnHeadersDefaultCellStyle.Font ?? grid.Font,
                            new Rectangle(r.X + 4, r.Y, r.Width - 4, r.Height), SystemColors.ControlText,
                            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                    e.Handled = true;
                }
            };

            DataGridViewComboBoxCell NewCombo() => new DataGridViewComboBoxCell
            {
                DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton,
                FlatStyle = FlatStyle.Flat
            };

            CheckState ToState(bool? v) => v == null ? CheckState.Indeterminate : v.Value ? CheckState.Checked : CheckState.Unchecked;
            bool? FromState(object v) => v is CheckState cs && cs != CheckState.Indeterminate ? cs == CheckState.Checked : (bool?)null;

            // Command Description: what the selected command does (tooltip = full text)
            void SetDescription(DataGridViewRow row, SequenceCommandInfo info)
            {
                string d = info == null ? "(Command not found in the KHA Ribbon DLL)" : info.ShortDescription;
                if (string.IsNullOrWhiteSpace(d)) d = "(No description)";
                row.Cells["Description"].Value = d;
                row.Cells["Description"].ToolTipText = info == null ? d : info.Name + " - " + d;
            }

            // A step added with Add Step has no command yet: it shows "Select command" (grey)
            // until one is picked with Browse...
            const string SelectCommandText = "Select command";
            bool NoCommand(DataGridViewRow row) => string.IsNullOrWhiteSpace(row.Cells["Command"].Value as string);
            grid.CellFormatting += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex != commandCol) return;
                if (!string.IsNullOrWhiteSpace(e.Value as string)) return;
                e.Value = SelectCommandText;
                e.CellStyle.ForeColor = SystemColors.GrayText;
                e.CellStyle.SelectionForeColor = SystemColors.GrayText;          // selection is an outline, not a fill
                e.FormattingApplied = true;
            };

            void SetPresetCell(DataGridViewRow row, string want)
            {
                if (NoCommand(row))
                {
                    row.Cells["Description"].Value = "Click Browse... to choose the command for this step";
                    row.Cells["Description"].ToolTipText = "";
                    row.Cells["PromptUser"].Value = CheckState.Indeterminate;
                    row.Cells["PromptUser"].ReadOnly = true;
                    row.Cells["Preset"] = new DataGridViewTextBoxCell { Value = "" };
                    row.Cells["Preset"].ReadOnly = true;
                    return;
                }
                SequenceCommandInfo info = SequenceRegistry.Find(row.Cells["Command"].Value as string);
                SetDescription(row, info);
                // Prompt User only applies to commands that have settings
                row.Cells["PromptUser"].ReadOnly = info?.SettingsType == null;
                if (info?.SettingsType == null) row.Cells["PromptUser"].Value = CheckState.Indeterminate;
                var pc = NewCombo();
                if (info?.SettingsType == null)
                {
                    pc.Items.Add(SequenceRegistry.NoSettingsLabel);
                    pc.Value = SequenceRegistry.NoSettingsLabel;
                    row.Cells["Preset"] = pc;
                    row.Cells["Preset"].ReadOnly = true;
                    return;
                }
                pc.Items.Add(SequenceRegistry.CurrentLabel);
                foreach (string n in SequenceRegistry.PresetNames(info)) pc.Items.Add(n);
                string match = null;
                if (!string.IsNullOrWhiteSpace(want))
                {
                    foreach (object item in pc.Items)
                        if (((string)item).Equals(want, StringComparison.OrdinalIgnoreCase)) match = (string)item;
                    if (match == null) { pc.Items.Add(want); match = want; }   // keep it; reported when run
                }
                pc.Value = match ?? SequenceRegistry.CurrentLabel;
                row.Cells["Preset"] = pc;
                row.Cells["Preset"].ReadOnly = false;
            }

            bool loadingRow = false;
            void AddRow(SequenceStep st)
            {
                int i = grid.Rows.Add();
                DataGridViewRow row = grid.Rows[i];
                row.Cells["Run"].Value = st.Enabled;
                row.Cells["PromptUser"].Value = ToState(st.PromptUser);
                string cmd = SequenceRegistry.Find(st.Command)?.Name;
                if (cmd == null && !string.IsNullOrWhiteSpace(st.Command)) cmd = st.Command;   // unknown name: keep it, shown as "not found"
                loadingRow = true;                                  // don't let this set reset the preset below
                row.Cells["Command"].Value = cmd ?? "";               // blank = "Select command"
                loadingRow = false;
                SetPresetCell(row, st.Preset);
            }

            void Renumber()
            {
                for (int i = 0; i < grid.Rows.Count; i++) grid.Rows[i].Cells[0].Value = i + 1;
            }

            List<SequenceStep> ReadSteps()
            {
                var list = new List<SequenceStep>();
                foreach (DataGridViewRow row in grid.Rows)
                {
                    string preset = row.Cells["Preset"].Value as string ?? "";
                    if (preset == SequenceRegistry.CurrentLabel || preset == SequenceRegistry.NoSettingsLabel) preset = "";
                    list.Add(new SequenceStep
                    {
                        Enabled = row.Cells["Run"].Value is bool b && b,
                        Command = row.Cells["Command"].Value as string ?? "",
                        Preset = preset,
                        PromptUser = FromState(row.Cells["PromptUser"].Value)
                    });
                }
                return list;
            }

            void FillGrid(List<SequenceStep> steps, int select = -1)
            {
                grid.Rows.Clear();
                foreach (var st in steps) AddRow(st);
                Renumber();
                if (select >= 0 && select < grid.Rows.Count)
                {
                    grid.ClearSelection();
                    grid.Rows[select].Selected = true;
                    grid.CurrentCell = grid.Rows[select].Cells[0];
                }
            }

            grid.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (grid.IsCurrentCellDirty &&
                    (grid.CurrentCell is DataGridViewComboBoxCell || grid.CurrentCell is DataGridViewCheckBoxCell))
                    grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.CellValueChanged += (s, e) =>
            {
                if (loadingRow || e.RowIndex < 0 || e.ColumnIndex != grid.Columns["Command"].Index) return;
                // command changed (picked with Browse) -> reload that command's presets
                form.BeginInvoke((Action)(() =>
                {
                    if (e.RowIndex < grid.Rows.Count)
                    {
                        grid.Rows[e.RowIndex].Cells["PromptUser"].Value = CheckState.Indeterminate;
                        SetPresetCell(grid.Rows[e.RowIndex], "");
                    }
                }));
            };
            grid.DataError += (s, e) => { e.ThrowException = false; };

            // ---- Edit Preset: open the command's settings window on the selected preset ----
            // ---- Browse: search commands by keyword and put the pick in this step ----
            grid.CellContentClick += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex != grid.Columns["Browse"].Index) return;
                grid.EndEdit();
                DataGridViewRow row = grid.Rows[e.RowIndex];
                string picked = BrowseCommands(form, row.Cells["Command"].Value as string);
                if (picked == null) return;
                if (string.Equals(row.Cells["Command"].Value as string, picked, StringComparison.OrdinalIgnoreCase)) return;
                row.Cells["Command"].Value = picked;            // CellValueChanged reloads the presets
                grid.CurrentCell = row.Cells["Command"];
            };

            grid.CellContentClick += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex != grid.Columns["Edit"].Index) return;
                grid.EndEdit();
                DataGridViewRow row = grid.Rows[e.RowIndex];
                if (NoCommand(row))
                {
                    MessageBox.Show(form, "Select a command for this step first (Browse...).",
                        "Edit Preset", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                SequenceCommandInfo info = SequenceRegistry.Find(row.Cells["Command"].Value as string);
                if (info?.SettingsType == null)
                {
                    MessageBox.Show(form, (row.Cells["Command"].Value as string ?? "This command") + " has no settings to edit.",
                        "Edit Preset", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string preset = row.Cells["Preset"].Value as string ?? "";
                if (preset == SequenceRegistry.CurrentLabel || preset == SequenceRegistry.NoSettingsLabel) preset = "";

                string chosen;
                try { chosen = SequenceRegistry.EditSettings(info, preset); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not open the settings for " + info.Name + ":\n" + ex.Message,
                        "Edit Preset", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Presets may have been saved, renamed or deleted - refresh every row for this command.
                foreach (DataGridViewRow r in grid.Rows)
                {
                    if (!string.Equals(r.Cells["Command"].Value as string, info.Name, StringComparison.OrdinalIgnoreCase)) continue;
                    string keep;
                    if (r.Index == row.Index && chosen != null) keep = chosen;     // OK: use what the window ended on
                    else
                    {
                        keep = r.Cells["Preset"].Value as string ?? "";
                        if (keep == SequenceRegistry.CurrentLabel) keep = "";
                    }
                    SetPresetCell(r, keep);
                }
            };

            // Before Run / Save / Export: every step needs a command. Selects the first blank step.
            bool AllStepsHaveCommands(string title)
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (!NoCommand(row)) continue;
                    grid.ClearSelection();
                    row.Selected = true;
                    grid.CurrentCell = row.Cells["Command"];
                    MessageBox.Show(form, "Step " + (row.Index + 1) + " has no command.\n\nClick Browse... on that step to select one, or remove the step.",
                        title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
                return true;
            }

            // ---- Side buttons: edit steps ----
            var side = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                Width = 120,
                FlowDirection = FlowDirection.TopDown,
                Padding = new Padding(5)
            };
            var addStep = new Button { Text = "Add Step", Width = 105 };
            var removeStep = new Button { Text = "Remove Step", Width = 105 };
            var moveUp = new Button { Text = "Move Up", Width = 105 };
            var moveDown = new Button { Text = "Move Down", Width = 105 };
            side.Controls.AddRange(new Control[] { addStep, removeStep, moveUp, moveDown });

            // Side column: the step buttons on top, the Help button (with the duck) at the bottom
            side.Dock = DockStyle.Fill;
            var sideHost = new Panel { Dock = DockStyle.Right, Width = 120 };
            var duckIcon = KhaIcons.Load("duck_64.png");          // Icons\duck_64.png, shown on the Help button
            if (duckIcon != null) form.FormClosed += (s, e) => duckIcon.Dispose();
            sideHost.Controls.Add(side);

            int SelectedIndex() => grid.CurrentRow?.Index ?? -1;

            addStep.Click += (s, e) =>
            {
                grid.EndEdit();
                var steps = ReadSteps();
                int at = SelectedIndex() >= 0 ? SelectedIndex() + 1 : steps.Count;
                steps.Insert(at, new SequenceStep { Command = "" });    // blank until a command is picked
                FillGrid(steps, at);
            };
            removeStep.Click += (s, e) =>
            {
                int i = SelectedIndex();
                if (i < 0) return;
                grid.EndEdit();
                var steps = ReadSteps();
                steps.RemoveAt(i);
                FillGrid(steps, Math.Min(i, steps.Count - 1));
            };
            void Move(int delta)
            {
                int i = SelectedIndex();
                int j = i + delta;
                if (i < 0 || j < 0 || j >= grid.Rows.Count) return;
                grid.EndEdit();
                var steps = ReadSteps();
                (steps[i], steps[j]) = (steps[j], steps[i]);
                FillGrid(steps, j);
            }
            moveUp.Click += (s, e) => Move(-1);
            moveDown.Click += (s, e) => Move(1);

            // ---- Bottom bar ----
            var bottom = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,                       // fills the bottom bar, right of the left panel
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
            var commandLabel = KhaCommandLabel.Create("KHASEQUENCE", form);   // "Command | KHASEQUENCE", name in bold blue
            var close = new Button { Text = "Close", DialogResult = DialogResult.Cancel };
            var run = new Button { Text = "Run", Width = 80, Margin = new Padding(3, 8, 3, 3) };
            var runTip = new ToolTip();
            runTip.SetToolTip(run, "Run the sequence shown below");
            var stopOnError = new CheckBox
            {
                Text = "Stop if a step fails",
                AutoSize = true,
                Checked = working.StopOnError,
                Margin = new Padding(10, 12, 10, 0)          // vertically centred next to Run
            };
            // Help button at the bottom of the side column, with the duck on it above the word Help
            var help = new Button
            {
                Text = "Help",
                Width = 105,
                Height = duckIcon != null ? 104 : 26,
                Location = new Point(8, 4),
                Image = duckIcon,
                ImageAlign = ContentAlignment.MiddleCenter,
                TextAlign = ContentAlignment.MiddleCenter,
                TextImageRelation = TextImageRelation.ImageAboveText
            };
            help.Click += (s, e) => ShowHelp(form);
            var helpRow = new Panel { Dock = DockStyle.Bottom, Height = help.Height + 8 };
            helpRow.Controls.Add(help);
            sideHost.Controls.Add(helpRow);   // added after the step buttons, so it docks at the bottom
            // Right side of the bottom bar: [Close]
            bottom.Controls.Add(close);
            // Left side: [Command | KHASEQUENCE] [Run] [x Stop if a step fails]
            leftPanel.Controls.Add(commandLabel);
            leftPanel.Controls.Add(run);
            leftPanel.Controls.Add(stopOnError);
            bottomBar.Controls.Add(bottom);
            bottomBar.Controls.Add(leftPanel);               // added last so it docks first, at the far left

            // ---- Loaded sequence: shown in the text box, picked with Browse... ----
            string currentName = "";             // "" = new (unsaved) sequence
            int CurrentIndex() => currentName.Length == 0 ? -1
                : saved.FindIndex(x => x.Name.Equals(currentName, StringComparison.OrdinalIgnoreCase));
            string CurrentName() { int i = CurrentIndex(); return i >= 0 ? saved[i].Name : ""; }

            // Shows the sequence called selectName (null = "-- New Sequence --"). Does not touch the grid.
            void RefreshSeqBox(string selectName = null)
            {
                int idx = selectName == null ? -1
                    : saved.FindIndex(x => x.Name.Equals(selectName, StringComparison.OrdinalIgnoreCase));
                currentName = idx >= 0 ? saved[idx].Name : "";
                seqNameBox.Text = currentName.Length > 0 ? currentName : NewSequenceLabel;
                deleteSeq.Enabled = idx >= 0;
            }

            // Puts the loaded sequence's steps in the grid ("New Sequence" = empty grid)
            void LoadCurrent()
            {
                int i = CurrentIndex();
                if (i < 0) { FillGrid(new List<SequenceStep>()); return; }
                KhaSequence seqToLoad = saved[i].Clone();
                stopOnError.Checked = seqToLoad.StopOnError;
                FillGrid(seqToLoad.Steps, 0);
            }

            browseSeq.Click += (s, e) =>
            {
                grid.EndEdit();
                string pickedName = BrowseSequences(form, saved, CurrentName());
                if (pickedName == null) return;                         // cancelled
                grid.CancelEdit();
                RefreshSeqBox(pickedName.Length == 0 ? null : pickedName);
                LoadCurrent();
            };

            // New Sequence: empty grid, "-- New Sequence --" in the box (saved sequences are not touched)
            newSeq.Click += (s, e) =>
            {
                grid.EndEdit();
                if (grid.Rows.Count > 0 &&
                    MessageBox.Show(form, "Start a new, empty sequence?\n\nSteps that are not saved will be cleared.",
                        "New Sequence", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                    return;
                grid.CancelEdit();
                RefreshSeqBox(null);
                LoadCurrent();
            };

            saveSeq.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                var steps = ReadSteps();
                if (steps.Count == 0)
                {
                    MessageBox.Show(form, "Add at least one step first.", "Save Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (!AllStepsHaveCommands("Save Sequence")) return;
                string suggested = CurrentName().Length > 0 ? CurrentName()
                                 : !string.IsNullOrWhiteSpace(working.Name) ? working.Name
                                 : "Sequence " + (saved.Count + 1);
                string name = PromptName(form, suggested);
                if (name == null) return;

                var seq = new KhaSequence { Name = name, StopOnError = stopOnError.Checked, Steps = steps };
                int existing = saved.FindIndex(x => x.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
                if (existing >= 0)
                {
                    if (MessageBox.Show(form, "Overwrite sequence \"" + saved[existing].Name + "\"?", "Save Sequence",
                            MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return;
                    saved[existing] = seq;
                }
                else saved.Add(seq);

                try { KhaSequenceStore.Save(saved); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not save sequences:\n" + ex.Message, "Save Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                working.Name = name;
                RefreshSeqBox(name);
            };

            deleteSeq.Click += (s, e) =>
            {
                int i = CurrentIndex();
                if (i < 0) return;
                if (MessageBox.Show(form, "Delete sequence \"" + saved[i].Name + "\"?\n\nThis cannot be undone.",
                        "Delete Sequence", MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    return;
                var removed = saved[i];
                saved.RemoveAt(i);
                try { KhaSequenceStore.Save(saved); }
                catch (System.Exception ex)
                {
                    saved.Insert(i, removed);
                    MessageBox.Show(form, "Could not delete sequence:\n" + ex.Message, "Delete Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshSeqBox();        // keep the steps on screen; only the saved copy is removed
            };

            // ---- Export Sequence (steps + every preset they use -> .xlsx) ----
            exportSeq.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                var steps = ReadSteps();
                if (steps.Count == 0)
                {
                    MessageBox.Show(form, "Add at least one step first.", "Export Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (!AllStepsHaveCommands("Export Sequence")) return;
                string seqName = CurrentName().Length > 0 ? CurrentName()
                               : !string.IsNullOrWhiteSpace(working.Name) ? working.Name : "";
                if (seqName.Length == 0)
                {
                    seqName = PromptName(form, "Sequence " + (saved.Count + 1), "Export Sequence", "Export");
                    if (seqName == null) return;
                }

                var presets = new List<SequencePresetData>();
                var missing = new List<string>();
                foreach (var st in steps.Where(x => !string.IsNullOrWhiteSpace(x.Preset)))
                {
                    if (presets.Any(p => p.Command.Equals(st.Command, StringComparison.OrdinalIgnoreCase) &&
                                         p.PresetName.Equals(st.Preset, StringComparison.OrdinalIgnoreCase)))
                        continue;
                    SequenceCommandInfo info = SequenceRegistry.Find(st.Command);
                    object ps = info == null ? null : SequenceRegistry.PresetSettings(info, st.Preset);
                    if (ps == null) { missing.Add(st.Command + " - " + st.Preset); continue; }
                    presets.Add(new SequencePresetData { Command = info.Name, PresetName = st.Preset, Settings = ps });
                }
                if (missing.Count > 0 &&
                    MessageBox.Show(form, "These presets were not found and will not be in the file:\n\n" +
                                          string.Join("\n", missing) + "\n\nExport anyway?",
                                    "Export Sequence", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                    return;

                using var dlg = new SaveFileDialog
                {
                    Title = "Export Sequence",
                    Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                    DefaultExt = "xlsx",
                    AddExtension = true,
                    OverwritePrompt = true,
                    FileName = KhaSequenceExcel.SuggestFileName(seqName)
                };
                if (dlg.ShowDialog(form) != DialogResult.OK) return;

                try
                {
                    KhaSequenceExcel.Export(dlg.FileName,
                        new KhaSequence { Name = seqName, StopOnError = stopOnError.Checked, Steps = steps }, presets);
                }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not export the sequence:\n" + ex.Message +
                        "\n\nIf the file is open in Excel, close it and try again.",
                        "Export Sequence", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                MessageBox.Show(form, "Sequence \"" + seqName + "\" exported with " + presets.Count +
                                      " preset(s) to:\n" + dlg.FileName,
                    "Export Sequence", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            // ---- Import Sequence (.xlsx -> presets added to each command + sequence saved) ----
            importSeq.Click += (s, e) =>
            {
                grid.EndEdit();
                using var dlg = new OpenFileDialog
                {
                    Title = "Import Sequence",
                    Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                    CheckFileExists = true
                };
                if (dlg.ShowDialog(form) != DialogResult.OK) return;

                var presets = new List<SequencePresetData>();
                var warnings = new List<string>();
                KhaSequence imported;
                try { imported = KhaSequenceExcel.Import(dlg.FileName, presets, warnings); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not import the sequence:\n" + ex.Message,
                        "Import Sequence", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (warnings.Count > 0)
                {
                    string list = string.Join("\n", warnings.Take(15)) +
                                  (warnings.Count > 15 ? "\n... and " + (warnings.Count - 15) + " more." : "");
                    if (MessageBox.Show(form, "Some items were not imported:\n\n" + list + "\n\nContinue with the import?",
                            "Import Sequence", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        return;
                }

                // Presets with the same name already saved: ask once for all of them
                var clashes = presets.Where(p =>
                        SequenceRegistry.PresetNames(SequenceRegistry.Find(p.Command))
                            .Any(n => n.Equals(p.PresetName, StringComparison.OrdinalIgnoreCase)))
                    .ToList();
                bool overwrite = true;
                if (clashes.Count > 0)
                {
                    var answer = MessageBox.Show(form,
                        "These presets already exist:\n\n" +
                        string.Join("\n", clashes.Select(p => p.Command + " - " + p.PresetName)) +
                        "\n\nYes = replace them with the presets in the file\n" +
                        "No = keep your existing presets\nCancel = stop the import",
                        "Import Sequence", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (answer == DialogResult.Cancel) return;
                    overwrite = answer == DialogResult.Yes;
                }

                string name = PromptName(form,
                    string.IsNullOrWhiteSpace(imported.Name) ? Path.GetFileNameWithoutExtension(dlg.FileName) : imported.Name,
                    "Import Sequence", "Import");
                if (name == null) return;
                int existing = saved.FindIndex(x => x.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
                if (existing >= 0 &&
                    MessageBox.Show(form, "Overwrite sequence \"" + saved[existing].Name + "\"?", "Import Sequence",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;

                int added = 0;
                var failed = new List<string>();
                foreach (var p in presets)
                {
                    if (!overwrite && clashes.Contains(p)) continue;
                    try { SequenceRegistry.PutPreset(SequenceRegistry.Find(p.Command), p.PresetName, p.Settings); added++; }
                    catch (System.Exception ex) { failed.Add(p.Command + " - " + p.PresetName + ": " + (ex.InnerException?.Message ?? ex.Message)); }
                }

                imported.Name = name;
                if (existing >= 0) saved[existing] = imported; else saved.Add(imported);
                try { KhaSequenceStore.Save(saved); }
                catch (System.Exception ex)
                {
                    MessageBox.Show(form, "Could not save sequences:\n" + ex.Message, "Import Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                working.Name = name;
                RefreshSeqBox(name);                    // selects it (steps are loaded below)
                stopOnError.Checked = imported.StopOnError;
                FillGrid(imported.Steps, 0);

                MessageBox.Show(form, "Sequence \"" + name + "\" imported with " + imported.Steps.Count + " step(s). " +
                                      added + " preset(s) saved" +
                                      (!overwrite && clashes.Count > 0 ? ", " + clashes.Count + " existing preset(s) kept" : "") + "." +
                                      (failed.Count > 0 ? "\n\nCould not save:\n" + string.Join("\n", failed) : ""),
                    "Import Sequence", MessageBoxButtons.OK,
                    failed.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            };

            KhaSequence result = null;
            run.Click += (s, e) =>
            {
                if (!grid.EndEdit()) return;
                var steps = ReadSteps();
                if (!steps.Any(x => x.Enabled))
                {
                    MessageBox.Show(form, "Add at least one step and check Run.", "Run Sequence",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (!AllStepsHaveCommands("Run Sequence")) return;
                result = new KhaSequence
                {
                    Name = CurrentName(),
                    StopOnError = stopOnError.Checked,
                    Steps = steps
                };
                form.DialogResult = DialogResult.OK;
            };

            form.Controls.Add(grid);
            form.Controls.Add(sideHost);
            form.Controls.Add(top);
            form.Controls.Add(bottomBar);
            form.FormClosed += (s, e) => runTip.Dispose();
            form.CancelButton = close;

            RefreshSeqBox(saved.Any(x => x.Name.Equals(working.Name, StringComparison.OrdinalIgnoreCase)) ? working.Name : null);
            FillGrid(working.Steps, working.Steps.Count > 0 ? 0 : -1);

            DialogResult dr = AcApp.ShowModalDialog(form);

            // remember what was on screen for next time (run or close)
            grid.EndEdit();
            KhaSequenceStore.SaveLast(new KhaSequence
            {
                Name = CurrentName(),
                StopOnError = stopOnError.Checked,
                Steps = ReadSteps()
            });

            return dr == DialogResult.OK ? result : null;
        }

        // ---- Help popup ----
        const string HelpText =
            "KHASEQUENCE - Run a sequence of KHA Ribbon commands\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   KHASEQUENCE          - Run a saved sequence by name (no builder window).\r\n" +
            "                          A small prompt opens at the cursor - see RUNNING A\r\n" +
            "                          SEQUENCE BY NAME below.\r\n" +
            "   KHASEQUENCEBUILDER   - Open this window\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Click Add Step, then click Browse... on the step to search for a\r\n" +
            "      command by keyword.\r\n" +
            "   2. The Command Description column shows what the selected command does.\r\n" +
            "      Pick the Settings Preset that step should use. The list shows the\r\n" +
            "      presets saved in that command's settings window.\r\n" +
            "      (Current settings) = whatever is saved in the settings window now.\r\n" +
            "      (No settings)      = the command has no settings window.\r\n" +
            "   3. Use Move Up / Move Down to set the order. Uncheck Run to skip a step\r\n" +
            "      without removing it.\r\n" +
            "   4. Set Prompt User for the step if you want to override the preset's own\r\n" +
            "      setting (see PROMPT USER below).\r\n" +
            "   5. Click Save Sequence to keep it, then click Run (bottom-left corner,\r\n" +
            "      next to the command name) to run the sequence shown.\r\n" +
            "   6. Next time, type KHASEQUENCE and the sequence name to run it\r\n" +
            "      without opening this window.\r\n" +
            "\r\n" +
            "RUNNING A SEQUENCE BY NAME (KHASEQUENCE):\r\n" +
            "   - A prompt opens next to the cursor, pre-filled with the last sequence\r\n" +
            "     you ran or edited. Press Enter to run it again.\r\n" +
            "   - Start typing to search. The matching sequences drop down below the\r\n" +
            "     box: every word you type must be in the sequence name, one of its\r\n" +
            "     commands or one of its presets. Name matches are listed first.\r\n" +
            "   - Click a sequence in the list to run it (the row under the mouse is\r\n" +
            "     highlighted), or use Up / Down and press Enter. Esc or clicking away\r\n" +
            "     cancels.\r\n" +
            "\r\n" +
            "SEQUENCES (top bar):\r\n" +
            "   - The Sequence box shows the sequence that is loaded (-- New Sequence --\r\n" +
            "     when none). Click Browse... next to it to pick a saved sequence, or\r\n" +
            "     New Sequence to start an empty one (saved sequences are not changed).\r\n" +
            "   - In the Browse window, type to filter by sequence name, command or\r\n" +
            "     preset. Double-click a sequence (or select it and press Enter / Select)\r\n" +
            "     to load it. New Sequence starts an empty one. Cancel changes nothing.\r\n" +
            "   - Save / Delete / Export Sequence work on the loaded sequence.\r\n" +
            "\r\n" +
            "PROMPT USER (checkbox between Run and Command):\r\n" +
            "   Overrides the Prompt User setting of the step's preset (or current\r\n" +
            "   settings) for that step only. Click it to cycle through:\r\n" +
            "      filled square - use the preset's own Prompt User setting (default)\r\n" +
            "      checked       - Prompt User ON: the command asks its usual questions\r\n" +
            "      unchecked     - Prompt User OFF: the command runs without stopping\r\n" +
            "   The preset itself is never changed. Greyed out for commands that have\r\n" +
            "   no settings. Exported to Excel in the \"Prompt User\" column\r\n" +
            "   ((Preset) / True / False).\r\n" +
            "\r\n" +
            "HOW PRESETS ARE USED:\r\n" +
            "   The chosen preset is applied only while that step runs. Afterwards the\r\n" +
            "   command's saved settings are restored - nothing in its settings window\r\n" +
            "   changes.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Each command shows its own prompts. To run a step without stopping,\r\n" +
            "     set its Prompt User checkbox to unchecked (or save a preset with Prompt\r\n" +
            "     User turned off).\r\n" +
            "   - Commands that need a layout tab (TEXTFLIP, RWEOP, SHEETNUMFIELD...)\r\n" +
            "     must be run with a layout tab active.\r\n" +
            "   - Stop If A Step Fails: stops at the first step that errors, or whose\r\n" +
            "     preset no longer exists. Off = report it and keep going.\r\n" +
            "   - The whole sequence is one UNDO.\r\n" +
            "   - Results for every step print to the command line (F2 to see them).\r\n" +
            "   - New commands added to the KHA Ribbon DLL appear in the list\r\n" +
            "     automatically.\r\n" +
            "   - To remove a sequence, select it and click Delete Sequence.\r\n" +
            "\r\n" +
            "BROWSE (button next to each Command - the only way to change a step's command):\r\n" +
            "   - Type keywords to filter the command list as you type, e.g. \"text\",\r\n" +
            "     \"dimension\", \"parcel\", \"layout\". Every word must match.\r\n" +
            "   - Searches the command name, its settings window title and its Help.\r\n" +
            "   - Double-click a command (or select it and press Enter / Select) to\r\n" +
            "     put it in the step. The step's preset resets to (Current settings).\r\n" +
            "\r\n" +
            "EDIT PRESET (button on each step):\r\n" +
            "   - Opens that command's settings window with the step's preset loaded.\r\n" +
            "     The title shows what you are editing.\r\n" +
            "   - OK saves the values to the preset selected in the window's preset\r\n" +
            "     dropdown, and the step switches to that preset. With no preset\r\n" +
            "     selected (Select Preset), OK saves the command's current settings and\r\n" +
            "     the step uses (Current settings).\r\n" +
            "   - You can also Save, Delete, Export or Import presets from the window;\r\n" +
            "     the Settings Preset lists update when it closes. Cancel = no change.\r\n" +
            "\r\n" +
            "EXPORT / IMPORT (Excel .xlsx):\r\n" +
            "   - Export Sequence saves the steps in this window AND every preset the\r\n" +
            "     steps use to one Excel file:\r\n" +
            "        Sequence sheet - name, Stop If A Step Fails, and the step list\r\n" +
            "        P1, P2, ...    - one sheet per preset (same layout as a preset\r\n" +
            "                         exported from a settings window)\r\n" +
            "     Steps set to (Current settings) have no preset sheet.\r\n" +
            "   - In Excel you can edit Run, the step order, and preset Values. Don't\r\n" +
            "     change the Key column or the first three rows of a preset sheet.\r\n" +
            "   - Import Sequence adds the presets to each command's preset list, saves\r\n" +
            "     the sequence (you can rename it), and loads it here. If a preset name\r\n" +
            "     already exists you choose to replace it or keep yours.\r\n" +
            "   - Use it to share a sequence and its presets with coworkers.\r\n" +
            "   - Close the file in Excel before importing or re-exporting it.";

        static void ShowHelp(IWin32Window owner) =>
            KhaHelpView.Show(owner, "KHA Command Sequence Help", HelpText, new Size(640, 600));

        // ---- Browse: keyword search for a command ----
        // Returns the picked command name, or null if cancelled.
        static string BrowseCommands(IWin32Window owner, string current)
        {
            List<SequenceCommandInfo> all = SequenceRegistry.Commands;

            using var dlg = new KhaForm
            {
                Text = "Browse KHA Commands",
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(640, 440),
                MinimumSize = new Size(460, 300),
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
            list.Columns.Add("Command", 150);
            list.Columns.Add("Description", 440);

            var status = new Label { Dock = DockStyle.Bottom, Height = 20, Padding = new Padding(6, 3, 0, 0), ForeColor = SystemColors.GrayText };

            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(5) };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var select = new Button { Text = "Select", Enabled = false };
            bar.Controls.AddRange(new Control[] { cancel, select });

            void Filter()
            {
                string[] words = search.Text.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                string keep = list.SelectedItems.Count > 0 ? list.SelectedItems[0].Text : current;

                list.BeginUpdate();
                list.Items.Clear();
                foreach (var c in all)
                {
                    string hay = c.SearchText;
                    if (!words.All(w => hay.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0)) continue;
                    var item = new ListViewItem(c.Name) { Tag = c.Name };
                    item.SubItems.Add(c.Description);
                    list.Items.Add(item);
                }
                list.EndUpdate();

                ListViewItem sel = list.Items.Cast<ListViewItem>()
                    .FirstOrDefault(i => string.Equals(i.Text, keep, StringComparison.OrdinalIgnoreCase))
                    ?? (list.Items.Count > 0 ? list.Items[0] : null);
                if (sel != null) { sel.Selected = true; sel.EnsureVisible(); }
                select.Enabled = list.SelectedItems.Count > 0;

                status.Text = words.Length == 0
                    ? all.Count + " command(s)"
                    : list.Items.Count + " of " + all.Count + " command(s) match \"" + search.Text.Trim() + "\"";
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
            list.SelectedIndexChanged += (s, e) => select.Enabled = list.SelectedItems.Count > 0;
            list.DoubleClick += (s, e) => Pick();
            list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { Pick(); e.Handled = true; } };
            select.Click += (s, e) => Pick();

            dlg.Controls.Add(list);
            dlg.Controls.Add(topBar);
            dlg.Controls.Add(status);
            dlg.Controls.Add(bar);
            dlg.CancelButton = cancel;
            dlg.Resize += (s, e) => list.Columns[1].Width = Math.Max(150, list.ClientSize.Width - list.Columns[0].Width - 4);
            dlg.Shown += (s, e) => { Filter(); search.Focus(); };

            return dlg.ShowDialog(owner) == DialogResult.OK ? result : null;
        }

        // ---- Browse: pick a saved sequence ----
        // Returns the sequence name, "" for a new (empty) sequence, or null if cancelled.
        static string BrowseSequences(IWin32Window owner, List<KhaSequence> saved, string current)
        {
            using var dlg = new KhaForm
            {
                Text = "Browse Sequences",
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(680, 440),
                MinimumSize = new Size(480, 300),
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
            list.Columns.Add("Sequence", 190);
            list.Columns.Add("Steps", 50);
            list.Columns.Add("Commands", 400);

            var status = new Label { Dock = DockStyle.Bottom, Height = 20, Padding = new Padding(6, 3, 0, 0), ForeColor = SystemColors.GrayText };

            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(5) };
            var cancelBtn = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var selectBtn = new Button { Text = "Select", Enabled = false };
            var newBtn = new Button { Text = "New Sequence", Width = 100 };
            bar.Controls.AddRange(new Control[] { cancelBtn, selectBtn, newBtn });   // shows as [New Sequence] [Select] [Cancel]

            void Filter()
            {
                string[] words = search.Text.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                string keep = list.SelectedItems.Count > 0 ? list.SelectedItems[0].Text : current;

                list.BeginUpdate();
                list.Items.Clear();
                foreach (var sq in saved)
                {
                    string cmds = string.Join(", ", sq.Steps.Select(x => x.Command));
                    string hay = sq.Name + " " + cmds + " " + string.Join(" ", sq.Steps.Select(x => x.Preset));
                    if (!words.All(w => hay.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0)) continue;
                    var item = new ListViewItem(sq.Name) { Tag = sq.Name };
                    item.SubItems.Add(sq.Steps.Count.ToString(CultureInfo.InvariantCulture));
                    item.SubItems.Add(cmds);
                    list.Items.Add(item);
                }
                list.EndUpdate();

                ListViewItem sel = list.Items.Cast<ListViewItem>()
                    .FirstOrDefault(i => string.Equals(i.Text, keep, StringComparison.OrdinalIgnoreCase))
                    ?? (list.Items.Count > 0 ? list.Items[0] : null);
                if (sel != null) { sel.Selected = true; sel.EnsureVisible(); }
                selectBtn.Enabled = list.SelectedItems.Count > 0;

                status.Text = saved.Count == 0
                    ? "No saved sequences yet - build one and click Save Sequence."
                    : words.Length == 0
                        ? saved.Count + " saved sequence(s)"
                        : list.Items.Count + " of " + saved.Count + " sequence(s) match \"" + search.Text.Trim() + "\"";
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
            newBtn.Click += (s, e) => { result = ""; dlg.DialogResult = DialogResult.OK; };

            dlg.Controls.Add(list);
            dlg.Controls.Add(topBar);
            dlg.Controls.Add(status);
            dlg.Controls.Add(bar);
            dlg.CancelButton = cancelBtn;
            dlg.Resize += (s, e) => list.Columns[2].Width = Math.Max(120, list.ClientSize.Width - list.Columns[0].Width - list.Columns[1].Width - 4);
            dlg.Shown += (s, e) => { Filter(); search.Focus(); };

            return dlg.ShowDialog(owner) == DialogResult.OK ? result : null;
        }

        // ---- Name entry for saving a sequence ----
        static string PromptName(IWin32Window owner, string suggested,
                                 string title = "Save Sequence", string okText = "Save")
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
            var lbl = new Label { Text = "Sequence name:", Location = new Point(12, 12), AutoSize = true };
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
                if (name.Length == 0 || name == NewSequenceLabel)
                {
                    MessageBox.Show(dlg, "Enter a sequence name.", title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    continue;
                }
                return name;
            }
            return null;
        }
    }

    // =====================================================================
    //  SEQUENCE EXCEL EXPORT / IMPORT
    //  Sheet 1 "Sequence"  - sequence name, Stop If A Step Fails, and the step list.
    //  One sheet per preset used by the steps (P1, P2, ...) - same layout as a single
    //  preset export: Setting | Value | Description | Category | Key.
    // =====================================================================
    internal class SequencePresetData
    {
        public string Command;
        public string PresetName;
        public object Settings;          // a settings object (e.g. TextFlipSettings)
    }

    internal static class KhaSequenceExcel
    {
        const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string NsRel  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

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

        static string Esc(string s) =>
            (s ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

        public static string SuggestFileName(string sequenceName)
        {
            string raw = "KHASEQUENCE - " + (string.IsNullOrWhiteSpace(sequenceName) ? "Sequence" : sequenceName);
            foreach (char c in Path.GetInvalidFileNameChars()) raw = raw.Replace(c, '_');
            return raw + ".xlsx";
        }

        // ---------------- EXPORT ----------------
        public static void Export(string path, KhaSequence seq, List<SequencePresetData> presets)
        {
            var sheets = new List<(string Name, string Xml)>();

            // ---- Sequence sheet ----
            var sb = new SheetBuilder();
            sb.Row(sb.Cell("A", "KHA Ribbon Sequence", 1), sb.Cell("B", seq.Name ?? ""));
            sb.Row(sb.Cell("A", "Sequence Name", 1), sb.Cell("B", seq.Name ?? ""));
            sb.Row(sb.Cell("A", "Stop If A Step Fails", 1), sb.Cell("B", seq.StopOnError ? "True" : "False"));
            sb.ListValidation("B", sb.CurrentRow, "True,False");
            sb.Row();
            sb.Row(sb.Cell("A", "Step", 1), sb.Cell("B", "Run", 1), sb.Cell("C", "Command", 1),
                   sb.Cell("D", "Preset", 1), sb.Cell("E", "Preset Sheet", 1), sb.Cell("F", "Prompt User", 1));

            int n = 0;
            foreach (SequenceStep st in seq.Steps)
            {
                n++;
                string sheet = "";
                if (!string.IsNullOrWhiteSpace(st.Preset))
                {
                    int pi = presets.FindIndex(p => p.Command.Equals(st.Command, StringComparison.OrdinalIgnoreCase) &&
                                                    p.PresetName.Equals(st.Preset, StringComparison.OrdinalIgnoreCase));
                    if (pi >= 0) sheet = "P" + (pi + 1);
                }
                sb.Row(sb.Cell("A", n.ToString(CultureInfo.InvariantCulture)),
                       sb.Cell("B", st.Enabled ? "True" : "False"),
                       sb.Cell("C", st.Command ?? ""),
                       sb.Cell("D", string.IsNullOrWhiteSpace(st.Preset) ? SequenceRegistry.CurrentLabel : st.Preset),
                       sb.Cell("E", sheet),
                       sb.Cell("F", st.PromptUser.HasValue ? (st.PromptUser.Value ? "True" : "False") : "(Preset)"));
                sb.ListValidation("B", sb.CurrentRow, "True,False");
                sb.ListValidation("F", sb.CurrentRow, "(Preset),True,False");
            }
            sheets.Add(("Sequence", sb.Build(new[] { 8, 10, 22, 30, 14, 14 })));

            // ---- One sheet per preset ----
            for (int i = 0; i < presets.Count; i++)
            {
                SequencePresetData pd = presets[i];
                Type t = pd.Settings.GetType();
                var ps = new SheetBuilder();
                ps.Row(ps.Cell("A", "KHA Ribbon Preset", 1), ps.Cell("B", pd.Command));
                ps.Row(ps.Cell("A", "Preset Name", 1), ps.Cell("B", pd.PresetName));
                ps.Row(ps.Cell("A", "Settings Type", 1), ps.Cell("B", t.Name));
                ps.Row();
                ps.Row(ps.Cell("A", "Setting", 1), ps.Cell("B", "Value", 1), ps.Cell("C", "Description", 1),
                       ps.Cell("D", "Category", 1), ps.Cell("E", "Key", 1));
                foreach (PropertyInfo p in SettingProps(t))
                {
                    string disp = p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name;
                    string desc = p.GetCustomAttribute<DescriptionAttribute>()?.Description ?? "";
                    string cat  = p.GetCustomAttribute<CategoryAttribute>().Category;
                    ps.Row(ps.Cell("A", disp), ps.Cell("B", ValueText(p, p.GetValue(pd.Settings))),
                           ps.Cell("C", desc, 2), ps.Cell("D", cat), ps.Cell("E", p.Name));
                    if (p.PropertyType == typeof(bool)) ps.ListValidation("B", ps.CurrentRow, "True,False");
                    else if (p.PropertyType.IsEnum)
                        ps.ListValidation("B", ps.CurrentRow, string.Join(",", Enum.GetNames(p.PropertyType).Select(EnumLabel)));
                }
                sheets.Add(("P" + (i + 1), ps.Build(new[] { 30, 28, 80, 20, 24 })));
            }

            WriteWorkbook(path, sheets);
        }

        class SheetBuilder
        {
            readonly System.Text.StringBuilder _rows = new System.Text.StringBuilder();
            readonly List<string> _valid = new List<string>();
            public int CurrentRow;

            public string Cell(string col, string text, int style = 0) =>
                "<c r=\"" + col + (CurrentRow + 1) + "\" t=\"inlineStr\"" + (style > 0 ? " s=\"" + style + "\"" : "") +
                "><is><t xml:space=\"preserve\">" + Esc(text) + "</t></is></c>";

            public void Row(params string[] cells)
            {
                CurrentRow++;
                _rows.Append("<row r=\"").Append(CurrentRow).Append("\">");
                foreach (string c in cells) _rows.Append(c);
                _rows.Append("</row>");
            }

            public void ListValidation(string col, int row, string list)
            {
                if (list.Length >= 250) return;
                _valid.Add("<dataValidation type=\"list\" allowBlank=\"1\" showErrorMessage=\"1\" sqref=\"" + col + row +
                           "\"><formula1>\"" + Esc(list) + "\"</formula1></dataValidation>");
            }

            public string Build(int[] widths)
            {
                var cols = new System.Text.StringBuilder("<cols>");
                for (int i = 0; i < widths.Length; i++)
                    cols.Append("<col min=\"").Append(i + 1).Append("\" max=\"").Append(i + 1)
                        .Append("\" width=\"").Append(widths[i]).Append("\" customWidth=\"1\"/>");
                cols.Append("</cols>");
                return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                       "<worksheet xmlns=\"" + NsMain + "\" xmlns:r=\"" + NsRel + "\">" + cols +
                       "<sheetData>" + _rows + "</sheetData>" +
                       (_valid.Count > 0 ? "<dataValidations count=\"" + _valid.Count + "\">" + string.Concat(_valid) + "</dataValidations>" : "") +
                       "</worksheet>";
            }
        }

        static void WriteWorkbook(string path, List<(string Name, string Xml)> sheets)
        {
            if (File.Exists(path)) File.Delete(path);
            using var zip = ZipFile.Open(path, ZipArchiveMode.Create);

            var ct = new System.Text.StringBuilder(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            var wbSheets = new System.Text.StringBuilder();
            var wbRels = new System.Text.StringBuilder(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");

            for (int i = 0; i < sheets.Count; i++)
            {
                int n = i + 1;
                ct.Append("<Override PartName=\"/xl/worksheets/sheet").Append(n)
                  .Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                wbSheets.Append("<sheet name=\"").Append(Esc(sheets[i].Name)).Append("\" sheetId=\"").Append(n)
                        .Append("\" r:id=\"rId").Append(n).Append("\"/>");
                wbRels.Append("<Relationship Id=\"rId").Append(n)
                      .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet")
                      .Append(n).Append(".xml\"/>");
                Add(zip, "xl/worksheets/sheet" + n + ".xml", sheets[i].Xml);
            }
            wbRels.Append("<Relationship Id=\"rId").Append(sheets.Count + 1)
                  .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>")
                  .Append("</Relationships>");
            ct.Append("</Types>");

            Add(zip, "[Content_Types].xml", ct.ToString());
            Add(zip, "_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");
            Add(zip, "xl/workbook.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"" + NsMain + "\" xmlns:r=\"" + NsRel + "\"><sheets>" + wbSheets + "</sheets></workbook>");
            Add(zip, "xl/_rels/workbook.xml.rels", wbRels.ToString());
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
        }

        static void Add(ZipArchive zip, string name, string content)
        {
            var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(entry.Open(), new System.Text.UTF8Encoding(false));
            w.Write(content);
        }

        // ---------------- IMPORT ----------------
        // Returns the sequence and the presets found in the file. Problems go into warnings.
        public static KhaSequence Import(string path, List<SequencePresetData> presets, List<string> warnings)
        {
            Dictionary<string, Dictionary<int, Dictionary<string, string>>> book = ReadAllSheets(path);

            var seqSheet = book.FirstOrDefault(kv => kv.Key.Equals("Sequence", StringComparison.OrdinalIgnoreCase)).Value
                        ?? book.Values.FirstOrDefault(s => Get(s, 1, "A").Equals("KHA Ribbon Sequence", StringComparison.OrdinalIgnoreCase));
            if (seqSheet == null)
                throw new InvalidDataException("This file is not a KHA Ribbon sequence (no \"Sequence\" sheet found).");

            var seq = new KhaSequence();
            int header = -1;
            var colOf = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (int r in seqSheet.Keys.OrderBy(k => k))
            {
                string a = Get(seqSheet, r, "A");
                if (a.Equals("Sequence Name", StringComparison.OrdinalIgnoreCase)) seq.Name = Get(seqSheet, r, "B");
                else if (a.Equals("Stop If A Step Fails", StringComparison.OrdinalIgnoreCase))
                    seq.StopOnError = ParseBool(Get(seqSheet, r, "B"), true);
                if (header < 0 && seqSheet[r].Values.Any(v => (v ?? "").Trim().Equals("Command", StringComparison.OrdinalIgnoreCase)))
                {
                    header = r;
                    foreach (var kv in seqSheet[r]) colOf[(kv.Value ?? "").Trim()] = kv.Key;
                }
            }
            if (header < 0 || !colOf.ContainsKey("Command"))
                throw new InvalidDataException("The Sequence sheet has no Command column.");

            // ---- presets: every sheet that starts with "KHA Ribbon Preset" ----
            foreach (var kv in book)
            {
                var sh = kv.Value;
                if (!Get(sh, 1, "A").Equals("KHA Ribbon Preset", StringComparison.OrdinalIgnoreCase)) continue;
                string cmd = Get(sh, 1, "B");
                string pname = "";
                foreach (int r in sh.Keys)
                    if (Get(sh, r, "A").Equals("Preset Name", StringComparison.OrdinalIgnoreCase)) pname = Get(sh, r, "B");

                SequenceCommandInfo info = SequenceRegistry.Find(cmd);
                if (info == null) { warnings.Add("Sheet " + kv.Key + ": command " + cmd + " is not in the KHA Ribbon DLL - preset skipped."); continue; }
                if (info.SettingsType == null) { warnings.Add("Sheet " + kv.Key + ": " + cmd + " has no settings - preset skipped."); continue; }
                if (string.IsNullOrWhiteSpace(pname)) { warnings.Add("Sheet " + kv.Key + ": no Preset Name - preset skipped."); continue; }

                object settings = ReadSettings(sh, info.SettingsType, kv.Key, warnings);
                if (settings != null)
                    presets.Add(new SequencePresetData { Command = info.Name, PresetName = pname.Trim(), Settings = settings });
            }

            // ---- steps ----
            string cmdCol = colOf["Command"];
            colOf.TryGetValue("Run", out string runCol);
            colOf.TryGetValue("Preset", out string presetCol);
            colOf.TryGetValue("Prompt User", out string promptCol);
            foreach (int r in seqSheet.Keys.Where(k => k > header).OrderBy(k => k))
            {
                string cmd = Get(seqSheet, r, cmdCol);
                if (cmd.Length == 0) continue;
                string preset = presetCol != null ? Get(seqSheet, r, presetCol) : "";
                if (preset.Equals(SequenceRegistry.CurrentLabel, StringComparison.OrdinalIgnoreCase) ||
                    preset.Equals(SequenceRegistry.NoSettingsLabel, StringComparison.OrdinalIgnoreCase))
                    preset = "";

                SequenceCommandInfo info = SequenceRegistry.Find(cmd);
                if (info == null) warnings.Add("Step " + (seq.Steps.Count + 1) + ": command " + cmd + " is not in the KHA Ribbon DLL.");

                seq.Steps.Add(new SequenceStep
                {
                    Enabled = runCol == null || ParseBool(Get(seqSheet, r, runCol), true),
                    Command = info?.Name ?? cmd.ToUpperInvariant(),
                    Preset = preset,
                    PromptUser = promptCol == null ? (bool?)null : ParseOptionalBool(Get(seqSheet, r, promptCol))
                });
            }
            if (seq.Steps.Count == 0) throw new InvalidDataException("The Sequence sheet has no steps.");
            return seq;
        }

        static object ReadSettings(Dictionary<int, Dictionary<string, string>> sh, Type t, string sheetName, List<string> warnings)
        {
            int header = -1;
            var colOf = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (int r in sh.Keys.OrderBy(k => k))
                if (sh[r].Values.Any(v => (v ?? "").Trim().Equals("Key", StringComparison.OrdinalIgnoreCase)))
                {
                    header = r;
                    foreach (var kv in sh[r]) colOf[(kv.Value ?? "").Trim()] = kv.Key;
                    break;
                }
            if (header < 0 || !colOf.ContainsKey("Key") || !colOf.ContainsKey("Value"))
            {
                warnings.Add("Sheet " + sheetName + ": no Key / Value header - preset skipped.");
                return null;
            }

            var props = SettingProps(t);
            object result = Activator.CreateInstance(t);
            foreach (int r in sh.Keys.Where(k => k > header))
            {
                string key = Get(sh, r, colOf["Key"]);
                if (key.Length == 0) continue;
                PropertyInfo p = props.FirstOrDefault(x => x.Name.Equals(key, StringComparison.OrdinalIgnoreCase));
                if (p == null) { warnings.Add("Sheet " + sheetName + ": unknown setting " + key + " - ignored."); continue; }
                string raw = Get(sh, r, colOf["Value"]);
                if (!TryParse(p.PropertyType, raw, out object value))
                {
                    warnings.Add("Sheet " + sheetName + ": " + (p.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? p.Name) +
                                 " = \"" + raw + "\" is not valid - default used.");
                    continue;
                }
                try { p.SetValue(result, value); } catch { }
            }
            return result;
        }

        // "True" / "False" -> bool, anything else ("(Preset)", blank) -> null = use the preset's setting
        static bool? ParseOptionalBool(string s)
        {
            s = (s ?? "").Trim().ToLowerInvariant();
            if (s == "true" || s == "yes" || s == "1" || s == "y" || s == "on") return true;
            if (s == "false" || s == "no" || s == "0" || s == "n" || s == "off") return false;
            return null;
        }

        static bool ParseBool(string s, bool fallback)
        {
            s = (s ?? "").Trim().ToLowerInvariant();
            if (s == "true" || s == "yes" || s == "1" || s == "y") return true;
            if (s == "false" || s == "no" || s == "0" || s == "n") return false;
            return fallback;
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
                if (s == "true" || s == "yes" || s == "1" || s == "y") { value = true; return true; }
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

        static string Get(Dictionary<int, Dictionary<string, string>> sh, int row, string col) =>
            sh != null && sh.TryGetValue(row, out var cells) && cells.TryGetValue(col, out var v) ? (v ?? "").Trim() : "";

        // sheet name -> row -> column letter -> text
        static Dictionary<string, Dictionary<int, Dictionary<string, string>>> ReadAllSheets(string path)
        {
            XNamespace m = NsMain;
            XNamespace rel = NsRel;
            XNamespace pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
            var book = new Dictionary<string, Dictionary<int, Dictionary<string, string>>>(StringComparer.OrdinalIgnoreCase);

            ZipArchive zip;
            try { zip = ZipFile.OpenRead(path); }
            catch (System.Exception ex)
            {
                throw new InvalidDataException("Could not open the file. Make sure it is an .xlsx file and is closed in Excel.\n" + ex.Message);
            }

            using (zip)
            {
                var shared = new List<string>();
                var ss = zip.GetEntry("xl/sharedStrings.xml");
                if (ss != null)
                {
                    using var s = ss.Open();
                    foreach (var si in XDocument.Load(s).Root.Elements(m + "si"))
                        shared.Add(string.Concat(si.Descendants(m + "t").Select(x => x.Value)));
                }

                var wbEntry = zip.GetEntry("xl/workbook.xml");
                var relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                if (wbEntry == null || relEntry == null) throw new InvalidDataException("The file is not a valid Excel workbook.");
                XDocument wb, rl;
                using (var s = wbEntry.Open()) wb = XDocument.Load(s);
                using (var s = relEntry.Open()) rl = XDocument.Load(s);

                foreach (var sheet in wb.Root.Element(m + "sheets")?.Elements(m + "sheet") ?? Enumerable.Empty<XElement>())
                {
                    string name = (string)sheet.Attribute("name") ?? "";
                    string rid = (string)sheet.Attribute(rel + "id");
                    string target = rl.Root.Elements(pkg + "Relationship")
                                      .FirstOrDefault(x => (string)x.Attribute("Id") == rid)?.Attribute("Target")?.Value;
                    if (string.IsNullOrEmpty(target)) continue;
                    string sheetPath = target.StartsWith("/") ? target.TrimStart('/') : "xl/" + target;
                    var entry = zip.GetEntry(sheetPath);
                    if (entry == null) continue;

                    XDocument doc;
                    using (var s = entry.Open()) doc = XDocument.Load(s);
                    var rows = new Dictionary<int, Dictionary<string, string>>();
                    int autoRow = 0;
                    foreach (var row in doc.Descendants(m + "row"))
                    {
                        int rn = int.TryParse((string)row.Attribute("r"), out int n) ? n : autoRow + 1;
                        autoRow = rn;
                        var cells = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var c in row.Elements(m + "c"))
                        {
                            string col = Regex.Match((string)c.Attribute("r") ?? "", "^[A-Za-z]+").Value.ToUpperInvariant();
                            if (col.Length == 0) continue;
                            string type = (string)c.Attribute("t") ?? "";
                            string v = c.Element(m + "v")?.Value ?? "";
                            string text = type switch
                            {
                                "s" => int.TryParse(v, out int i) && i >= 0 && i < shared.Count ? shared[i] : "",
                                "inlineStr" => string.Concat(c.Element(m + "is")?.Descendants(m + "t").Select(x => x.Value) ?? Enumerable.Empty<string>()),
                                "b" => v == "1" ? "True" : "False",
                                _ => v
                            };
                            cells[col] = text;
                        }
                        rows[rn] = cells;
                    }
                    book[name] = rows;
                }
            }
            return book;
        }
    }
}
