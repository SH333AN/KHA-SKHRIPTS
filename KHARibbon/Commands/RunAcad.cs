// RUNACAD - Run an existing AutoCAD / Civil 3D command chosen in the settings
//
// WHAT IT DOES:
//   Runs the command line set in RUNACADSETTINGS, exactly as if you typed it.
//   Examples of Command Line values:
//       REGEN
//       _.ZOOM _E
//       _.LAYER _T 0 ""                 ("" = press Enter)
//       _.REGENALL ; _.QSAVE            (; = run several commands in order)
//       _.ZOOM \                        (\  = pause for you to pick / type)
//
// HOW TO USE:
//   1. Run RUNACADSETTINGS and type the command line to run.
//   2. Run RUNACAD (or click its ribbon button).
//   Prompt User on: asks "Command to run <current>:" first (Enter = the setting).
//   Ask For Preset on: asks for a saved preset first - handy for keeping several
//   commands (one preset each) behind one button or in a KHASEQUENCE.
//
// RUN MODE:
//   Inline - runs the command right away and waits for it to finish. Use this in
//            KHASEQUENCE so the steps run in order. Tokens are split on spaces;
//            put a token in quotes if it contains spaces ("My Layer").
//   Queued - sends the text to the command line after RUNACAD ends (like typing it).
//            Use it for LISP expressions, e.g. (load "x.lsp") or commands that do not
//            work inline. In a sequence it runs AFTER the whole sequence finishes.
//
// This one file holds the RUNACAD command, the RUNACADSETTINGS command and the options
// unique to RUNACAD (RunAcadSettings class at the bottom). The settings window, Prompt
// Defaults, presets and Excel export/import come from KhaSettingsMenu.cs and
// KhaSettingsBase.cs.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: CommandClass(typeof(KHARibbon.RunAcadCommand))]

namespace KHARibbon
{
    public class RunAcadCommand
    {
        const string ScriptName = "RUNACAD";

        // Opens the universal settings window with the RUNACAD options
        [CommandMethod("RUNACADSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<RunAcadSettings>();

        [CommandMethod("RUNACAD", CommandFlags.Modal | CommandFlags.UsePickSet)]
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
            // ---------------- SETTINGS (edit with RUNACADSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            RunAcadSettings S = RunAcadSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " canceled.";

            string   CommandLine   = (S.CommandLine ?? "").Trim();
            RunMode  Mode          = S.Mode;
            bool     CancelFirst   = S.CancelActiveCommand;
            bool     HideEcho      = S.HideCommandEcho;
            bool     PromptUser    = S.PromptUser;
            // -----------------------------------------------------------------------

            Editor ed = doc.Editor;

            // ---- Optional prompt for the command line ----
            if (PromptUser)
            {
                var opts = new PromptStringOptions("\nCommand to run" +
                    (CommandLine.Length > 0 ? " <" + CommandLine + ">" : "") + ": ")
                { AllowSpaces = true };
                PromptResult pr = ed.GetString(opts);
                if (pr.Status != PromptStatus.OK) return ScriptName + " canceled.";
                string typed = (pr.StringResult ?? "").Trim();
                if (typed.Length > 0) CommandLine = typed;
            }

            if (CommandLine.Length == 0)
                return ScriptName + ": no command set. Type one in RUNACADSETTINGS (Command Line).";

            string presetNote = presetUsed.Length > 0 ? " (preset \"" + presetUsed + "\")" : "";

            // ================= QUEUED: like typing it on the command line =================
            if (Mode == RunMode.Queued)
            {
                string text = CommandLine;
                if (!text.EndsWith(" ") && !text.EndsWith("\n")) text += " ";
                // ";" separates commands -> Enter between them (LISP expressions are left alone)
                if (!text.TrimStart().StartsWith("(")) text = text.Replace(";", "\n");
                doc.SendStringToExecute((CancelFirst ? "\x03\x03" : "") + text, true, false, !HideEcho);
                return ScriptName + ": queued \"" + CommandLine + "\"" + presetNote + ".";
            }

            // ================= INLINE: run now and wait =================
            List<string> commands = SplitCommands(CommandLine);
            object oldEcho = null;
            if (HideEcho)
            {
                oldEcho = AcApp.GetSystemVariable("CMDECHO");
                AcApp.SetSystemVariable("CMDECHO", 0);
            }

            int ran = 0;
            try
            {
                foreach (string cmd in commands)
                {
                    object[] tokens = Tokenize(cmd);
                    if (tokens.Length == 0) continue;
                    ed.Command(tokens);
                    ran++;
                }
            }
            catch (System.Exception ex)
            {
                return ScriptName + " stopped at \"" + commands[Math.Min(ran, commands.Count - 1)] + "\": " + ex.Message +
                       (ran > 0 ? " (" + ran + " command(s) ran first)" : "") +
                       ". If this command doesn't work inline, set Run Mode to Queued.";
            }
            finally
            {
                if (oldEcho != null) AcApp.SetSystemVariable("CMDECHO", oldEcho);
            }

            return ScriptName + ": ran \"" + CommandLine + "\"" + presetNote + ".";
        }

        // "REGENALL ; QSAVE" -> ["REGENALL", "QSAVE"]  (a ; inside quotes is kept)
        static List<string> SplitCommands(string line)
        {
            var list = new List<string>();
            var cur = new StringBuilder();
            bool quoted = false;
            foreach (char ch in line)
            {
                if (ch == '"') quoted = !quoted;
                if (ch == ';' && !quoted)
                {
                    if (cur.ToString().Trim().Length > 0) list.Add(cur.ToString().Trim());
                    cur.Clear();
                }
                else cur.Append(ch);
            }
            if (cur.ToString().Trim().Length > 0) list.Add(cur.ToString().Trim());
            return list;
        }

        // Splits one command into Editor.Command arguments.
        //   _.ZOOM _E        -> "_.ZOOM", "_E"
        //   "My Layer"       -> one token with the space kept
        //   ""               -> Enter
        //   \                -> pause for user input
        static object[] Tokenize(string cmd)
        {
            var tokens = new List<object>();
            var cur = new StringBuilder();
            bool quoted = false, hadQuotes = false;

            void Flush()
            {
                string t = cur.ToString();
                if (hadQuotes) tokens.Add(t);                         // "" = Enter, "a b" = text with space
                else if (t == "\\") tokens.Add(Editor.PauseToken);    // pause for the user
                else if (t.Length > 0) tokens.Add(t);
                cur.Clear();
                hadQuotes = false;
            }

            foreach (char ch in cmd)
            {
                if (ch == '"') { quoted = !quoted; hadQuotes = true; continue; }
                if (char.IsWhiteSpace(ch) && !quoted) { Flush(); continue; }
                cur.Append(ch);
            }
            Flush();
            return tokens.ToArray();
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO RUNACAD  (shown in the RUNACADSETTINGS window)
    // =====================================================================
    public class RunAcadSettings : KhaSettingsBase<RunAcadSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "RUNACAD";
        [JsonIgnore] public override string FileKey => "RunAcad";
        [JsonIgnore] public override string WindowTitle => "Run AutoCAD Command Settings";
        [JsonIgnore] public override string HelpText => Help;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask \"Command to run\" each time (Enter = Command Line below). Unchecked = run Command Line with no prompt."
                : null;

        // Runs without asking by default
        public RunAcadSettings() { PromptUser = false; }

        // ---------- Command ----------
        [Category("1. Command"), DisplayName("Command Line"), Description("What to run, typed like the command line. e.g. REGEN  or  _.ZOOM _E  or  _.LAYER _T 0 \"\". Separate several commands with ; to run them in order. \"\" = Enter, \\ = pause for input, quotes keep spaces (\"My Layer\").")]
        public string CommandLine { get; set; } = "_.REGEN";

        [Category("1. Command"), DisplayName("Run Mode"), Description("Inline = run now and wait for it to finish (use this in KHASEQUENCE so steps stay in order). Queued = send to the command line after RUNACAD ends (use for LISP expressions or commands that won't run inline).")]
        public RunMode Mode { get; set; } = RunMode.Inline;

        // ---------- Options ----------
        [Category("2. Options"), DisplayName("Cancel Active Command"), Description("Queued mode: press Esc twice first so nothing else is running. (Inline mode always runs inside RUNACAD.)")]
        public bool CancelActiveCommand { get; set; } = true;

        [Category("2. Options"), DisplayName("Hide Command Echo"), Description("True = don't show the command's prompts on the command line while it runs (CMDECHO 0, restored afterward).")]
        public bool HideCommandEcho { get; set; } = false;

        // ---------- Help (RUNACAD part - preset/export help is added by the menu) ----------
        const string Help =
            "RUNACAD - Run an existing AutoCAD / Civil 3D command\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   RUNACAD           - Run the command set below\r\n" +
            "   RUNACADSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "COMMAND LINE EXAMPLES:\r\n" +
            "   REGEN\r\n" +
            "   _.ZOOM _E\r\n" +
            "   _.LAYER _T 0 \"\"              (\"\" = press Enter)\r\n" +
            "   _.REGENALL ; _.QSAVE          (; = several commands in order)\r\n" +
            "   _.ZOOM \\                      (\\ = pause for you to pick or type)\r\n" +
            "   _.LAYER _M \"New Layer\" \"\"     (quotes keep spaces)\r\n" +
            "   (load \"MyTool.lsp\")           (LISP - set Run Mode to Queued)\r\n" +
            "\r\n" +
            "   Start commands with _. so they work in any language and even if the\r\n" +
            "   command has been redefined. Anything a command asks that you don't\r\n" +
            "   supply is asked on the command line as usual.\r\n" +
            "\r\n" +
            "RUN MODE:\r\n" +
            "   Inline - runs right away and waits for the command to finish. Use this\r\n" +
            "            in KHASEQUENCE so the steps run in order.\r\n" +
            "   Queued - sends the text to the command line after RUNACAD ends, exactly\r\n" +
            "            like typing it. Use for LISP or commands that won't run inline.\r\n" +
            "            In a sequence it runs after the whole sequence finishes.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Save one preset per command (e.g. \"Zoom Extents\", \"Purge All\") and\r\n" +
            "     turn on Ask For Preset to pick which one to run - or use the presets\r\n" +
            "     as steps in KHASEQUENCEBUILDER.\r\n" +
            "   - Prompt User on: RUNACAD asks for the command each time, with the\r\n" +
            "     Command Line setting as the default.\r\n" +
            "   - If a command errors inline, try Run Mode = Queued.";
    }

    public enum RunMode
    {
        Inline = 0,
        Queued = 1
    }
}
