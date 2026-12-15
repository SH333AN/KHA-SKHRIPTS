// KhaSettingsBase.cs - Shared base for every KHA Ribbon command's settings.
//
// A command's settings class only lists the options unique to that command:
//
//     public class TextFlipSettings : KhaSettingsBase<TextFlipSettings>
//     {
//         public override string CommandName => "TEXTFLIP";
//         public override string FileKey     => "TextFlip";      // TextFlipSettings.json / TextFlipPresets.json
//         public override string WindowTitle => "Text Flipper Settings";
//
//         [Category("1. Scope"), DisplayName("All Layouts"), Description("...")]
//         public bool AllLayouts { get; set; } = false;
//         ...
//     }
//
// Everything below is shared and comes for free:
//   - "Prompt Defaults" options (Prompt User, Ask For Preset) - always the first section
//   - Load / save of the settings file (%APPDATA%\KHARibbon\<FileKey>Settings.json)
//   - Presets (no limit) in %APPDATA%\KHARibbon\<FileKey>Presets.json
//   - ForRun(): handles the Ask For Preset command-line prompt for the command
//   - The settings window itself is KhaSettingsMenu.Show<T>() (KhaSettingsMenu.cs)

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.EditorInput;

namespace KHARibbon
{
    public abstract class KhaSettingsBase<T> where T : KhaSettingsBase<T>, new()
    {
        public const string PromptCategory = "Prompt Defaults";

        // ---------- Identity (each command overrides these) ----------
        [JsonIgnore] public abstract string CommandName { get; }      // e.g. "TEXTFLIP"
        [JsonIgnore] public abstract string FileKey { get; }          // e.g. "TextFlip"
        // FileKey the command used before a rename (null = never renamed). If the new settings or
        // presets file does not exist yet, the old one is copied to the new name the first time.
        [JsonIgnore] public virtual string PreviousFileKey => null;
        [JsonIgnore] public abstract string WindowTitle { get; }      // e.g. "Text Flipper Settings"
        [JsonIgnore] public virtual string HelpText => "";            // command-specific part of Help
        [JsonIgnore] public virtual int WindowWidth => 940;
        [JsonIgnore] public virtual int WindowHeight => 540;

        // Categories (exactly as written in [Category], e.g. "1. Layers") that start folded in
        // the settings window - use it for set-once sections. The user can unfold them.
        [JsonIgnore] public virtual string[] StartCollapsed => Array.Empty<string>();

        // Return a command-specific description for a shared option (e.g. Prompt User), or null.
        public virtual string DescriptionFor(string propertyName) => null;

        // ---------- Shared options (red section) ----------
        [Category(PromptCategory), DisplayName("Prompt User"), Description("Checked = the command asks its usual questions each run. Unchecked = no prompts; the command runs with these settings.")]
        public bool PromptUser { get; set; } = true;

        [Category(PromptCategory), DisplayName("Ask For Preset"), Description("Checked = when the command starts, the command line asks you to type a saved preset name (or its number) to run with. Enter = Skip and use the settings in this window; ? = list presets. The chosen preset is used for that run only. Unchecked = no preset prompt.")]
        public bool AskForPreset { get; set; } = false;

        // ---------- Files ----------
        static readonly JsonSerializerOptions Indented = new JsonSerializerOptions { WriteIndented = true };
        internal static T Proto => new T();

        static string Folder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "KHARibbon");
        static string FilePath => Path.Combine(Folder, Proto.FileKey + "Settings.json");
        static string PresetPath => Path.Combine(Folder, Proto.FileKey + "Presets.json");

        // ---------- Current settings ----------
        static T _current;
        public static T Current
        {
            get => _current ??= Load();
            set => _current = value;          // in memory only (used by KHASEQUENCE)
        }

        // After a rename: copy <PreviousFileKey><suffix> to the new file name once (nothing is deleted)
        static void CarryOver(string newPath, string suffix)
        {
            try
            {
                string old = Proto.PreviousFileKey;
                if (string.IsNullOrWhiteSpace(old) || File.Exists(newPath)) return;
                string oldPath = Path.Combine(Folder, old + suffix);
                if (File.Exists(oldPath)) File.Copy(oldPath, newPath);
            }
            catch { }
        }

        static T Load()
        {
            CarryOver(FilePath, "Settings.json");
            try
            {
                if (File.Exists(FilePath))
                    return JsonSerializer.Deserialize<T>(File.ReadAllText(FilePath)) ?? new T();
            }
            catch { }
            return new T();
        }

        public static void Apply(T s)
        {
            _current = s;
            Directory.CreateDirectory(Folder);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(s, Indented));
        }

        public T Clone() => JsonSerializer.Deserialize<T>(JsonSerializer.Serialize((T)this));

        // ---------- Presets (no limit) ----------
        public static List<KhaPreset<T>> LoadPresets()
        {
            CarryOver(PresetPath, "Presets.json");
            try
            {
                if (File.Exists(PresetPath))
                {
                    var list = JsonSerializer.Deserialize<List<KhaPreset<T>>>(File.ReadAllText(PresetPath));
                    if (list != null)
                        return list.Where(p => !string.IsNullOrWhiteSpace(p.Name) && p.Settings != null).ToList();
                }
            }
            catch { }
            return new List<KhaPreset<T>>();
        }

        public static void SavePresets(List<KhaPreset<T>> presets)
        {
            Directory.CreateDirectory(Folder);
            File.WriteAllText(PresetPath, JsonSerializer.Serialize(presets, Indented));
        }

        // ---------- Settings for one run of the command ----------
        // Ask For Preset off -> Current.
        // Ask For Preset on  -> command-line prompt; returns the chosen preset (this run only),
        //                       or Current if the user skips. cancelled = true if Esc.
        public static T ForRun(Editor ed, out string presetUsed, out bool cancelled)
        {
            presetUsed = "";
            cancelled = false;
            T s = Current;
            if (!s.AskForPreset) return s;

            List<KhaPreset<T>> presets = LoadPresets();
            if (presets.Count == 0) return s;

            int choice = KhaPresetPrompt.Ask(ed, presets.Select(p => p.Name).ToList());
            if (choice == -2) { cancelled = true; return s; }
            if (choice < 0) return s;

            presetUsed = presets[choice].Name;
            ed.WriteMessage("\n" + s.CommandName + ": using preset \"" + presetUsed + "\".");
            return presets[choice].Settings.Clone();      // nothing is saved
        }
    }

    // Same JSON shape as the old <Command>Preset classes, so existing preset files still load.
    public class KhaPreset<T> where T : KhaSettingsBase<T>, new()
    {
        public string Name { get; set; } = "";
        public T Settings { get; set; } = new T();
    }

    // =====================================================================
    //  Ask For Preset - command-line prompt
    // =====================================================================
    internal static class KhaPresetPrompt
    {
        // Type a preset name (or its list number). Enter / S = Skip, ? = list presets.
        // Partial names work if they match only one preset.
        // Returns the preset index, -1 = Skip, -2 = cancelled (Esc).
        public static int Ask(Editor ed, List<string> names)
        {
            void List()
            {
                ed.WriteMessage("\nSaved presets:");
                for (int i = 0; i < names.Count; i++)
                    ed.WriteMessage("\n   " + (i + 1) + ". " + names[i]);
            }

            List();
            while (true)
            {
                var opts = new PromptStringOptions("\nEnter preset name or number [?=List/Skip] <Skip>: ")
                {
                    AllowSpaces = true
                };
                PromptResult pr = ed.GetString(opts);
                if (pr.Status == PromptStatus.Cancel) return -2;
                if (pr.Status != PromptStatus.OK) return -1;

                string text = (pr.StringResult ?? "").Trim();
                if (text.Length == 0 || text.Equals("S", StringComparison.OrdinalIgnoreCase)
                                     || text.Equals("Skip", StringComparison.OrdinalIgnoreCase))
                    return -1;
                if (text == "?") { List(); continue; }

                if (int.TryParse(text, out int n) && n >= 1 && n <= names.Count
                    && !names.Any(x => x.Equals(text, StringComparison.OrdinalIgnoreCase)))
                    return n - 1;

                int exact = names.FindIndex(x => x.Equals(text, StringComparison.OrdinalIgnoreCase));
                if (exact >= 0) return exact;

                var hits = names.Select((x, i) => (x, i))
                                .Where(h => h.x.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0)
                                .ToList();
                if (hits.Count == 1) return hits[0].i;

                if (hits.Count > 1)
                    ed.WriteMessage("\n\"" + text + "\" matches more than one preset: " +
                                    string.Join(", ", hits.Select(h => h.x)) + ". Type more of the name.");
                else
                    ed.WriteMessage("\nNo preset named \"" + text + "\". Type ? to list presets.");
            }
        }
    }
}
