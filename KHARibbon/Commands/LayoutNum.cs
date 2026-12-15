// LAYOUTNUM - Number Layouts in Tab Order
// C# (AutoCAD .NET) conversion of the KH_LAYOUTNUM KHA script.
//
// WHAT IT DOES:
//   Renames every paper-space layout so it starts with its position in the
//   layout tab order, for example:
//       Cover Sheet, General Notes, Key Sheet, Plan Sheet
//   becomes
//       1 - Cover Sheet, 2 - General Notes, 3 - Key Sheet, 4 - Plan Sheet
//   Existing number prefixes ("3 - ", "03 - ", "4. ", "5: ", etc.) are removed
//   first, so it can be run again any time tabs are added, deleted, or
//   reordered and the numbers will be consecutive again.
//
// HOW TO USE:
//   1. Drag the layout tabs into the order you want them numbered.
//   2. Run LAYOUTNUM and answer the prompts (Enter = default from settings):
//        - Starting number
//        - Test mode (report only, no changes)? [Yes/No]
//      Turn off Prompt User (LAYOUTNUMSETTINGS) to skip the prompts.
//   3. Review the old -> new name list printed in the command line.
//
// NOTES:
//   - The Model tab is never renamed or counted.
//   - Excluded Layouts keep their name and are not counted
//     (matched on the name with or without its number prefix).
//   - Tab order is not changed; only the names are.
//
// Ask For Preset on (LAYOUTNUMSETTINGS): the command line first asks for a saved preset
// name to run with (Enter = Skip, use the current settings; ? = list presets).
// The preset is used for that run only.
//
// This one file holds the LAYOUTNUM command, the LAYOUTNUMSETTINGS command and the
// options unique to LAYOUTNUM (LayoutNumSettings class at the bottom). The settings
// window, Prompt Defaults, presets and Excel export/import come from KhaSettingsMenu.cs
// and KhaSettingsBase.cs.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: CommandClass(typeof(KHARibbon.LayoutNumCommand))]

namespace KHARibbon
{
    public class LayoutNumCommand
    {
        const string ScriptName = "LAYOUTNUM";

        // Opens the universal settings window with the LAYOUTNUM options
        [CommandMethod("LAYOUTNUMSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<LayoutNumSettings>();

        [CommandMethod("LAYOUTNUM", CommandFlags.Modal)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            string result;
            try { result = Execute(doc); }
            catch (System.Exception ex) { result = ScriptName + " error: " + ex.Message; }
            if (!string.IsNullOrEmpty(result)) doc.Editor.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with LAYOUTNUMSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            LayoutNumSettings S = LayoutNumSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " canceled.";
            int    DefaultStartNumber    = S.StartNumber;
            string Separator             = S.Separator ?? " - ";
            int    PadDigits             = S.PadDigits;
            bool   StripExistingNumbers  = S.StripExistingNumbers;
            string ExistingNumberPattern = string.IsNullOrWhiteSpace(S.ExistingNumberPattern)
                                           ? LayoutNumSettings.DefaultPattern : S.ExistingNumberPattern;
            string ExcludedLayoutsText   = S.ExcludedLayouts ?? "";
            bool   PromptUser            = S.PromptUser;
            bool   DefaultTestMode       = S.DefaultTestMode;
            // -------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";

            Regex prefixRx;
            try { prefixRx = new Regex(ExistingNumberPattern, RegexOptions.CultureInvariant); }
            catch (ArgumentException ex)
            {
                return ScriptName + " stopped: Existing Number Pattern is not a valid pattern (" + ex.Message + ").";
            }

            var excluded = new List<string>();
            foreach (string raw in ExcludedLayoutsText.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                if (raw.Trim().Length > 0) excluded.Add(raw.Trim());

            Func<string, string> StripPrefix = name =>
                StripExistingNumbers ? prefixRx.Replace(name, "").Trim() : name.Trim();

            Func<string, bool> IsExcluded = name =>
            {
                string stripped = prefixRx.Replace(name, "").Trim();
                foreach (string ex in excluded)
                    if (name.Trim().Equals(ex, StringComparison.OrdinalIgnoreCase) ||
                        stripped.Equals(ex, StringComparison.OrdinalIgnoreCase))
                        return true;
                return false;
            };

            Func<string, string> InvalidCharacter = name =>
            {
                const string invalid = "<>/\\\":;?*|,=`";
                foreach (char ch in name)
                    if (invalid.IndexOf(ch) >= 0 || char.IsControl(ch)) return ch.ToString();
                return "";
            };

            // ---------- Prompts ----------
            int startNumber = DefaultStartNumber;
            bool testMode = DefaultTestMode;
            if (PromptUser)
            {
                var startOptions = new PromptIntegerOptions("\nStarting number <" + DefaultStartNumber + ">: ")
                {
                    AllowNone = true,
                    AllowNegative = false,
                    AllowZero = true
                };
                PromptIntegerResult startPrompt = ed.GetInteger(startOptions);
                if (startPrompt.Status == PromptStatus.Cancel) return ScriptName + " canceled.";
                if (startPrompt.Status == PromptStatus.OK) startNumber = startPrompt.Value;

                var ko = new PromptKeywordOptions(
                    "\nTest mode: report new names only, no changes? [Yes/No] <" + (DefaultTestMode ? "Yes" : "No") + ">: ");
                ko.Keywords.Add("Yes");
                ko.Keywords.Add("No");
                ko.AllowNone = true;
                PromptResult kr = ed.GetKeywords(ko);
                if (kr.Status == PromptStatus.Cancel) return ScriptName + " canceled.";
                if (kr.Status == PromptStatus.OK && !string.IsNullOrEmpty(kr.StringResult))
                    testMode = kr.StringResult == "Yes";
            }

            string separatorProblem = InvalidCharacter(Separator);
            if (separatorProblem.Length > 0)
                return ScriptName + " stopped: Separator contains an invalid layout-name character ( " +
                       separatorProblem + " ).";

            // ---------- Collect layouts in tab order ----------
            var layouts = new List<(string Name, int Tab)>();
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                var dict = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                foreach (DBDictionaryEntry entry in dict)
                {
                    var layout = (Layout)tr.GetObject(entry.Value, OpenMode.ForRead);
                    if (layout.ModelType) continue;
                    layouts.Add((layout.LayoutName, layout.TabOrder));
                }
                tr.Commit();
            }
            if (layouts.Count == 0) return ScriptName + ": no paper-space layouts found.";
            layouts.Sort((a, b) => a.Tab.CompareTo(b.Tab));

            // ---------- Build new names ----------
            var plan = new List<(string OldName, string NewName, bool Excluded)>();
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int number = startNumber;
            foreach (var layout in layouts)
            {
                if (IsExcluded(layout.Name))
                {
                    plan.Add((layout.Name, layout.Name, true));
                    usedNames.Add(layout.Name);
                    continue;
                }
                string baseName = StripPrefix(layout.Name);
                if (baseName.Length == 0) baseName = "Layout";
                string numberText = PadDigits > 0 ? number.ToString().PadLeft(PadDigits, '0') : number.ToString();
                string newName = numberText + Separator + baseName;
                if (newName.Length > 255) newName = newName.Substring(0, 255).TrimEnd();
                plan.Add((layout.Name, newName, false));
                number++;
            }

            foreach (var item in plan)
            {
                if (item.Excluded) continue;
                if (!usedNames.Add(item.NewName))
                    return ScriptName + " stopped: the new name \"" + item.NewName +
                           "\" would duplicate another layout. Rename or exclude that layout and run again.";
            }

            // ---------- Report ----------
            var report = new StringBuilder();
            int changeCount = 0;
            foreach (var item in plan)
            {
                bool changes = !string.Equals(item.OldName, item.NewName, StringComparison.Ordinal);
                if (changes) changeCount++;
                string line = item.Excluded ? item.OldName + "   (excluded)" :
                              changes ? item.OldName + "  ->  " + item.NewName :
                              item.OldName + "   (no change)";
                report.AppendLine(line);
                ed.WriteMessage("\n" + line);
            }

            if (testMode)
                return ScriptName + " TEST MODE - no layouts renamed. " + changeCount + " of " + plan.Count +
                       " layout(s) would change." + PresetNote(presetUsed);

            if (changeCount == 0)
                return ScriptName + ": layouts are already numbered in tab order." + PresetNote(presetUsed);

            // ---------- Rename (two passes so names can swap without collisions) ----------
            int renamed = 0;
            string stamp = Guid.NewGuid().ToString("N").Substring(0, 8);
            var pending = new List<(string TempName, string NewName)>();

            using (doc.LockDocument())
            {
                LayoutManager manager = LayoutManager.Current;
                try
                {
                    // Pass 1: move every changing layout to a unique temporary name
                    for (int i = 0; i < plan.Count; i++)
                    {
                        if (plan[i].Excluded ||
                            string.Equals(plan[i].OldName, plan[i].NewName, StringComparison.Ordinal))
                            continue;
                        string tempName = "~KHTMP_" + stamp + "_" + i;
                        manager.RenameLayout(plan[i].OldName, tempName);
                        pending.Add((tempName, plan[i].NewName));
                    }

                    // Pass 2: temporary name -> final numbered name
                    foreach (var item in pending)
                    {
                        manager.RenameLayout(item.TempName, item.NewName);
                        renamed++;
                    }
                }
                catch (System.Exception error)
                {
                    return ScriptName + " stopped after renaming " + renamed + " layout(s): " + error.Message +
                           "\nAny tabs named ~KHTMP_" + stamp + "_# can be renamed manually or fixed by running " +
                           ScriptName + " again.";
                }
            }

            ed.Regen();
            return ScriptName + ": renamed " + renamed + " of " + plan.Count + " layouts (starting at " +
                   startNumber + ")." + PresetNote(presetUsed);
        }

        static string PresetNote(string presetUsed) =>
            string.IsNullOrEmpty(presetUsed) ? "" : " Preset \"" + presetUsed + "\".";
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO LAYOUTNUM  (shown in the LAYOUTNUMSETTINGS window)
    // =====================================================================
    public class LayoutNumSettings : KhaSettingsBase<LayoutNumSettings>
    {
        public const string DefaultPattern = @"^\s*\d+[A-Za-z]?\s*[-–—.:)]\s*";

        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "LAYOUTNUM";
        [JsonIgnore] public override string FileKey => "LayoutNum";
        [JsonIgnore] public override string WindowTitle => "Layout Numbering Settings";
        [JsonIgnore] public override string HelpText => Help;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask for Starting Number and Test Mode each run. Unchecked = no prompts; uses Start Number and Default Test Mode."
                : null;

        // ---------- Numbering ----------
        int _start = 1;
        [Category("1. Numbering"), DisplayName("Start Number"), Description("First layout number (0 or higher). Can be changed at the prompt when Prompt User is on.")]
        public int StartNumber { get => _start; set => _start = Math.Max(0, value); }

        [Category("1. Numbering"), DisplayName("Separator"), Description("Text between the number and the name, e.g. \" - \" gives \"1 - Cover Sheet\". Cannot contain < > / \\ \" : ; ? * | , = `")]
        public string Separator { get; set; } = " - ";

        int _pad = 0;
        [Category("1. Numbering"), DisplayName("Pad Digits"), Description("0 = 1, 2, 3...   2 = 01, 02, 03...   3 = 001, 002, 003... (0 to 4).")]
        public int PadDigits { get => _pad; set => _pad = Math.Clamp(value, 0, 4); }

        // ---------- Existing numbers ----------
        [Category("2. Existing Numbers"), DisplayName("Strip Existing Numbers"), Description("True = remove the old number prefix before renumbering, so the command can be re-run after tabs are added, deleted, or reordered.")]
        public bool StripExistingNumbers { get; set; } = true;

        [Category("2. Existing Numbers"), DisplayName("Existing Number Pattern"), Description("Regular expression for what counts as an old prefix. The default matches \"3 - \", \"03 - \", \"4. \", \"5: \", \"6) \", \"2A - \". Blank = default.")]
        public string ExistingNumberPattern { get; set; } = DefaultPattern;

        // ---------- Exclusions ----------
        [Category("3. Exclusions"), DisplayName("Excluded Layouts"), ListSetting(ItemName = "Layout"), Description("Layouts that keep their name and are not counted. Separate names with commas, e.g. Cover Sheet, Template. Matches the name with or without its number prefix. Not case-sensitive. Blank = none.")]
        public string ExcludedLayouts { get; set; } = "";

        // ---------- Prompt Defaults (shown with the shared Prompt User / Ask For Preset) ----------
        [Category(PromptCategory), DisplayName("Default Test Mode"), Description("True = report the new names only, no changes (default answer at the Test Mode prompt).")]
        public bool DefaultTestMode { get; set; } = false;

        // ---------- Help (LAYOUTNUM part - preset/export help is added by the menu) ----------
        const string Help =
            "LAYOUTNUM - Number Layouts in Tab Order\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   LAYOUTNUM           - Number the layouts\r\n" +
            "   LAYOUTNUMSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Renames every paper-space layout so it starts with its position in the\r\n" +
            "   layout tab order, for example:\r\n" +
            "      Cover Sheet, General Notes, Key Sheet, Plan Sheet\r\n" +
            "   becomes\r\n" +
            "      1 - Cover Sheet, 2 - General Notes, 3 - Key Sheet, 4 - Plan Sheet\r\n" +
            "   Old number prefixes are removed first, so you can run it again any time\r\n" +
            "   tabs are added, deleted, or reordered and the numbers stay consecutive.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Drag the layout tabs into the order you want them numbered.\r\n" +
            "   2. Type LAYOUTNUM and press Enter.\r\n" +
            "   3. If Prompt User is on, answer the prompts (Enter = default):\r\n" +
            "      - Starting number\r\n" +
            "      - Test mode (report new names only, no changes)? [Yes/No]\r\n" +
            "      If Prompt User is off, Start Number and Default Test Mode are used.\r\n" +
            "   4. Review the old -> new name list printed in the command line.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - The Model tab is never renamed or counted.\r\n" +
            "   - Tab order is never changed - only the names.\r\n" +
            "   - Excluded Layouts keep their name and are skipped in the count.\r\n" +
            "     Separate names with commas, e.g.  Cover Sheet, Template\r\n" +
            "     A name matches with or without its number prefix.\r\n" +
            "   - Pad Digits = 2 gives 01, 02, 03... so tabs sort cleanly past 9.\r\n" +
            "   - Run in Test Mode first to preview the new names.\r\n" +
            "   - If a new name would duplicate an existing layout, nothing is renamed.\r\n" +
            "   - Existing Number Pattern is a regular expression. Leave it blank to\r\n" +
            "     use the default, which removes prefixes like 3 - , 03 - , 4. , 5: , 6)\r\n" +
            "   - Use UNDO to reverse a run.\r\n";
    }
}
