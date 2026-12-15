// EGPROFILES - Create existing ground (EG) surface profiles for gas main alignments
// C# (AutoCAD / Civil 3D .NET) conversion of the "Create EG Profiles for Gas Main Alignments" KHA script
// (KH_EGPROFILES, Create EG Profiles for Gas Main Alignments_v2).
// Creates a full-length existing ground profile from a surface for each alignment you choose (named
// <alignment>-EG), and logs every step to a text file next to the drawing for crash diagnosis.
// Alignments that already have a profile with that name are skipped, not replaced.
//
// COMMANDS:
//   EGPROFILES          - run the command
//   EGPROFILESSETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask which alignments and which surface each run
//   (as the script does). Unchecked = every alignment in the drawing, and the surface is picked
//   automatically when the drawing has only one (with several surfaces it still asks).
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the EGPROFILES command, the EGPROFILESSETTINGS command and the options unique
// to EGPROFILES (EgProfilesSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\EgProfilesSettings.json
//
// HOW TO USE:
//   1. Open the drawing that holds (or data-references) the gas main alignments and the EG surface.
//   2. Run EGPROFILES. If the drawing looks like a source drawing (name starts with oPipe, oSurface or
//      oAlignment, or it has a native pipe network), answer Yes to continue (default is No).
//   3. A numbered list of alignments appears. Type the numbers separated by commas (e.g. 1,3,4),
//      or press Enter for ALL alignments in the drawing.
//   4. A numbered list of surfaces appears. Type the number of the EG surface (Enter = 1 if there is
//      only one surface). Esc at either prompt cancels without creating anything.
//   5. The report lists each alignment with CREATED / SKIPPED / FAILED, its length and the min/max
//      ground elevation. The log file path is written at the end of the log.
//
// NOTES:
//   - The profile style in Profile Style must exist in the drawing; if it does not, the command stops
//     and lists the available profile styles.
//   - The profile goes on the drawing's default profile layer and uses the first profile label set,
//     unless Profile Layer / Label Set are set.
//   - The log file (Log File Name) is written in the drawing's folder and overwritten on each run.
//   - Pressing Enter at the alignment prompt selects every alignment in the drawing, not only gas mains.
//   - Needs Civil 3D: the project must reference AeccDbMgd.dll and AecBaseMgd.dll.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Text;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using Autodesk.Civil.ApplicationServices;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using CivilDb = Autodesk.Civil.DatabaseServices;

[assembly: CommandClass(typeof(KHARibbon.EgProfilesCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (EGPROFILES)
    // =====================================================================
    public class EgProfilesCommand
    {
        // Opens the universal settings window with the EGPROFILES options
        [CommandMethod("EGPROFILESSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<EgProfilesSettings>();

        [CommandMethod("EGPROFILES", CommandFlags.Modal)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            Editor ed = doc.Editor;
            string result;
            try
            {
                result = Execute(doc);
            }
            catch (System.Exception ex)
            {
                result = "EGPROFILES error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with EGPROFILESSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            EgProfilesSettings S = EgProfilesSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "EGPROFILES cancelled.";
            string ProfileStyleName   = S.ProfileStyleName ?? "";   // profile style for the new EG profiles (must exist in the drawing)
            string ProfileSuffix      = S.ProfileSuffix ?? "";      // profile name = alignment name + this; an existing profile with that name is skipped
            string LabelSetName       = S.LabelSetName ?? "";       // profile label set; "" = the first profile label set in the drawing
            string ProfileLayerName   = S.ProfileLayerName ?? "";   // layer for the profiles; "" = the drawing's default profile layer
            double SampleOffset       = S.SampleOffset;             // surface sample offset from the alignment (0 = on the alignment)
            bool   CheckSourceDrawing = S.CheckSourceDrawing;       // true = ask before running in a source drawing
            string SourcePrefixes     = S.SourcePrefixes ?? "";     // drawing-name prefixes treated as source drawings, comma separated
            bool   WriteLog           = S.WriteLog;                 // true = write the step-by-step log file
            string LogFileName        = S.LogFileName ?? "";        // log file name, saved in the drawing's folder
            int    ReportDecimals     = S.ReportDecimals;           // decimal places for length and elevations in the report
            bool   PromptForSelection = S.PromptUser;               // true = ask for alignments and surface
            // -----------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;
            CivilDocument civilDoc = CivilApplication.ActiveDocument;
            if (civilDoc == null) return "EGPROFILES: This command needs Civil 3D.";

            string note = "";
            if (presetUsed.Length > 0) note += " Preset \"" + presetUsed + "\".";
            string fmt = "F" + ReportDecimals;
            CultureInfo inv = CultureInfo.InvariantCulture;

            string drawingName = System.IO.Path.GetFileName(doc.Name);
            string drawingPath = db.Filename;
            string drawingFolder = !string.IsNullOrWhiteSpace(drawingPath) && System.IO.Path.IsPathRooted(drawingPath)
                ? System.IO.Path.GetDirectoryName(drawingPath)
                : Environment.CurrentDirectory;
            string logPath = System.IO.Path.Combine(drawingFolder, LogFileName);

            void LogStep(string step, string alignment, string phase, string detail)
            {
                if (!WriteLog) return;
                using (var writer = new System.IO.StreamWriter(logPath, true, new UTF8Encoding(false)))
                {
                    writer.WriteLine(
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", inv)
                        + " | " + phase + " | " + step + " | " + alignment + " | " + detail);
                    writer.Flush();
                }
            }

            // ======================= 1. START LOG AND CHECK THE DRAWING =======================
            if (WriteLog) System.IO.File.WriteAllText(logPath, "", new UTF8Encoding(false));
            LogStep("Start", "-", "BEFORE", drawingName);
            LogStep("Start", "-", "AFTER", "Drawing: " + drawingName);

            ObjectId profileStyleId = ObjectId.Null;
            ObjectId labelSetId = ObjectId.Null;
            ObjectId profileLayerId = ObjectId.Null;
            string profileLayerName = "";
            bool sourceDrawing = false;
            foreach (string prefix in SourcePrefixes.Split(','))
                if (prefix.Trim().Length > 0 &&
                    drawingName.StartsWith(prefix.Trim(), StringComparison.OrdinalIgnoreCase))
                    sourceDrawing = true;

            var availableStyles = new List<string>();
            var alignments = new List<KeyValuePair<ObjectId, string>>();
            var surfaces = new List<KeyValuePair<ObjectId, string>>();

            LogStep("Profile style check", "-", "BEFORE", ProfileStyleName);
            using (Transaction inventory = db.TransactionManager.StartTransaction())
            {
                for (int i = 0; i < civilDoc.Styles.ProfileStyles.Count; i++)
                {
                    ObjectId id = civilDoc.Styles.ProfileStyles[i];
                    var style = (CivilDb.Styles.ProfileStyle)inventory.GetObject(id, OpenMode.ForRead);
                    availableStyles.Add(style.Name);
                    if (string.Equals(style.Name, ProfileStyleName, StringComparison.OrdinalIgnoreCase))
                        profileStyleId = id;
                }
                LogStep("Profile style check", "-", "AFTER", profileStyleId.IsNull ? "MISSING" : "FOUND");

                if (profileStyleId.IsNull)
                {
                    string missing = "EGPROFILES: Profile style " + ProfileStyleName + " was not found."
                        + Environment.NewLine + "Available profile styles:"
                        + Environment.NewLine
                        + (availableStyles.Count == 0 ? "(none)" : string.Join(Environment.NewLine, availableStyles));
                    LogStep("Stop: missing profile style", "-", "BEFORE", "");
                    LogStep("Stop: missing profile style", "-", "AFTER", missing);
                    return missing;
                }

                LogStep("Creation settings", "-", "BEFORE", "Profile label set and drawing default profile layer");
                if (civilDoc.Styles.LabelSetStyles.ProfileLabelSetStyles.Count > 0)
                    labelSetId = civilDoc.Styles.LabelSetStyles.ProfileLabelSetStyles[0];
                if (!string.IsNullOrWhiteSpace(LabelSetName))
                {
                    bool labelSetFound = false;
                    foreach (ObjectId lsId in civilDoc.Styles.LabelSetStyles.ProfileLabelSetStyles)
                    {
                        var ls = inventory.GetObject(lsId, OpenMode.ForRead) as CivilDb.Styles.StyleBase;
                        if (ls != null && string.Equals(ls.Name, LabelSetName.Trim(), StringComparison.OrdinalIgnoreCase))
                        {
                            labelSetId = lsId;
                            labelSetFound = true;
                            break;
                        }
                    }
                    if (!labelSetFound)
                        note += " Profile label set \"" + LabelSetName + "\" not found - the first label set was used.";
                }

                Autodesk.Civil.Settings.SettingsObjectLayer profileLayerSetting =
                    civilDoc.Settings.DrawingSettings.ObjectLayerSettings.GetObjectLayerSetting(
                        Autodesk.Civil.Settings.SettingsObjectLayerType.Profile);
                profileLayerId = profileLayerSetting.LayerId;
                profileLayerName = profileLayerSetting.LayerName;
                if (!string.IsNullOrWhiteSpace(ProfileLayerName))
                {
                    var layers = (LayerTable)inventory.GetObject(db.LayerTableId, OpenMode.ForRead);
                    if (layers.Has(ProfileLayerName.Trim()))
                    {
                        profileLayerId = layers[ProfileLayerName.Trim()];
                        profileLayerName = ProfileLayerName.Trim();
                    }
                    else
                        note += " Layer \"" + ProfileLayerName + "\" not found - the default profile layer was used.";
                }
                LogStep("Creation settings", "-", "AFTER",
                    "Default profile layer: " + profileLayerName + "; label set available: " + !labelSetId.IsNull);

                LogStep("Source drawing check", "-", "BEFORE", drawingName);
                foreach (ObjectId networkId in civilDoc.GetPipeNetworkIds())
                {
                    var network = (CivilDb.Network)inventory.GetObject(networkId, OpenMode.ForRead);
                    LogStep("Classify pipe network", network.Name, "BEFORE", "");
                    LogStep("Classify pipe network", network.Name, "AFTER",
                        network.IsReferenceObject ? "DATA REFERENCE" : "NATIVE");
                    if (!network.IsReferenceObject)
                        sourceDrawing = true;
                }
                LogStep("Source drawing check", "-", "AFTER",
                    sourceDrawing ? "POSSIBLE SOURCE DRAWING" : "No source-drawing indicator found");

                LogStep("Alignment inventory", "-", "BEFORE", "");
                foreach (ObjectId id in civilDoc.GetAlignmentIds())
                {
                    var alignment = (CivilDb.Alignment)inventory.GetObject(id, OpenMode.ForRead);
                    LogStep("Classify alignment", alignment.Name, "BEFORE", "");
                    alignments.Add(new KeyValuePair<ObjectId, string>(id, alignment.Name));
                    LogStep("Classify alignment", alignment.Name, "AFTER",
                        alignment.IsReferenceObject ? "DATA REFERENCE" : "NATIVE");
                }
                LogStep("Alignment inventory", "-", "AFTER", alignments.Count.ToString(inv));

                LogStep("Surface inventory", "-", "BEFORE", "");
                foreach (ObjectId id in civilDoc.GetSurfaceIds())
                {
                    var surface = (CivilDb.Surface)inventory.GetObject(id, OpenMode.ForRead);
                    LogStep("Classify surface", surface.Name, "BEFORE", "");
                    surfaces.Add(new KeyValuePair<ObjectId, string>(id, surface.Name));
                    LogStep("Classify surface", surface.Name, "AFTER",
                        surface.IsReferenceObject ? "DATA REFERENCE" : "NATIVE");
                }
                LogStep("Surface inventory", "-", "AFTER", surfaces.Count.ToString(inv));
                inventory.Commit();
            }

            if (labelSetId.IsNull || profileLayerId.IsNull)
            {
                string settingsMessage = "EGPROFILES: A profile label set or the drawing's default profile layer is unavailable; no profiles were created.";
                LogStep("Stop: creation settings unavailable", "-", "BEFORE", "");
                LogStep("Stop: creation settings unavailable", "-", "AFTER", settingsMessage);
                return settingsMessage;
            }

            if (alignments.Count == 0 || surfaces.Count == 0)
            {
                string emptyMessage = "EGPROFILES: No profiles created. Alignments: "
                    + alignments.Count + "; surfaces: " + surfaces.Count + ".";
                LogStep("Stop: empty inventory", "-", "BEFORE", "");
                LogStep("Stop: empty inventory", "-", "AFTER", emptyMessage);
                return emptyMessage;
            }

            // ======================= 2. ASK FOR ALIGNMENTS AND SURFACE =======================
            if (sourceDrawing && CheckSourceDrawing)
            {
                LogStep("Source drawing confirmation", "-", "BEFORE", "Default: No");
                var sourceOptions = new PromptStringOptions("\nThis looks like a source drawing. Continue? [Yes/No] <No>: ");
                PromptResult sourceAnswer = ed.GetString(sourceOptions);
                bool continueFromSource = sourceAnswer.Status == PromptStatus.OK
                    && (string.Equals(sourceAnswer.StringResult.Trim(), "Yes", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(sourceAnswer.StringResult.Trim(), "Y", StringComparison.OrdinalIgnoreCase));
                LogStep("Source drawing confirmation", "-", "AFTER", continueFromSource ? "Yes" : "No");
                if (!continueFromSource)
                    return "EGPROFILES: Stopped; source drawing confirmation was not Yes.";
            }

            var selectedAlignments = new List<KeyValuePair<ObjectId, string>>();
            if (!PromptForSelection)
            {
                // Prompt User unchecked: every alignment, as if Enter were pressed
                selectedAlignments.AddRange(alignments);
                LogStep("Alignment selection", "-", "AFTER", "Prompt User off - all " + alignments.Count);
            }
            else
            {
                var alignmentPrompt = new StringBuilder("\nAlignments:");
                for (int i = 0; i < alignments.Count; i++)
                    alignmentPrompt.Append("\n").Append(i + 1).Append(". ").Append(alignments[i].Value);
                alignmentPrompt.Append("\nEnter alignment numbers separated by commas, or press Enter for all: ");

                bool alignmentSelectionValid = false;
                while (!alignmentSelectionValid)
                {
                    LogStep("Alignment selection", "-", "BEFORE", "Awaiting selection");
                    var alignmentOptions = new PromptStringOptions(alignmentPrompt.ToString()) { AllowSpaces = true };
                    PromptResult alignmentAnswer = ed.GetString(alignmentOptions);
                    if (alignmentAnswer.Status == PromptStatus.Cancel)
                    {
                        LogStep("Alignment selection", "-", "AFTER", "CANCELLED");
                        return "EGPROFILES: Cancelled before creating profiles.";
                    }

                    selectedAlignments.Clear();
                    if (alignmentAnswer.Status == PromptStatus.None || string.IsNullOrWhiteSpace(alignmentAnswer.StringResult))
                    {
                        selectedAlignments.AddRange(alignments);
                        alignmentSelectionValid = true;
                    }
                    else
                    {
                        var selectedIndices = new HashSet<int>();
                        alignmentSelectionValid = true;
                        foreach (string entry in alignmentAnswer.StringResult.Split(','))
                        {
                            if (!int.TryParse(entry.Trim(), out int number) || number < 1 || number > alignments.Count)
                            {
                                alignmentSelectionValid = false;
                                break;
                            }
                            selectedIndices.Add(number - 1);
                        }
                        if (alignmentSelectionValid)
                        {
                            for (int i = 0; i < alignments.Count; i++)
                                if (selectedIndices.Contains(i))
                                    selectedAlignments.Add(alignments[i]);
                        }
                    }
                    LogStep("Alignment selection", "-", "AFTER",
                        alignmentSelectionValid ? "Selected " + selectedAlignments.Count : "Invalid selection; prompting again");
                }
            }

            int selectedSurfaceIndex = -1;
            if (!PromptForSelection && surfaces.Count == 1)
            {
                // Prompt User unchecked and only one surface: use it
                selectedSurfaceIndex = 0;
                LogStep("Surface selection", "-", "AFTER", "Prompt User off - only surface " + surfaces[0].Value);
            }
            else
            {
                var surfacePrompt = new StringBuilder("\nSurfaces:");
                for (int i = 0; i < surfaces.Count; i++)
                    surfacePrompt.Append("\n").Append(i + 1).Append(". ").Append(surfaces[i].Value);
                surfacePrompt.Append(surfaces.Count == 1 ? "\nSelect surface number <1>: " : "\nSelect surface number: ");

                while (selectedSurfaceIndex < 0)
                {
                    LogStep("Surface selection", "-", "BEFORE", "Awaiting selection");
                    var surfaceOptions = new PromptStringOptions(surfacePrompt.ToString());
                    PromptResult surfaceAnswer = ed.GetString(surfaceOptions);
                    if (surfaceAnswer.Status == PromptStatus.Cancel)
                    {
                        LogStep("Surface selection", "-", "AFTER", "CANCELLED");
                        return "EGPROFILES: Cancelled before creating profiles.";
                    }

                    if ((surfaceAnswer.Status == PromptStatus.None || string.IsNullOrWhiteSpace(surfaceAnswer.StringResult))
                        && surfaces.Count == 1)
                        selectedSurfaceIndex = 0;
                    else if (surfaceAnswer.Status == PromptStatus.OK
                        && int.TryParse(surfaceAnswer.StringResult.Trim(), out int number)
                        && number >= 1 && number <= surfaces.Count)
                        selectedSurfaceIndex = number - 1;

                    LogStep("Surface selection", "-", "AFTER",
                        selectedSurfaceIndex >= 0 ? surfaces[selectedSurfaceIndex].Value : "Invalid selection; prompting again");
                }
            }

            // ======================= 3. CREATE THE EG PROFILES =======================
            ObjectId surfaceId = surfaces[selectedSurfaceIndex].Key;
            var report = new StringBuilder();
            report.AppendLine("EGPROFILES");
            report.AppendLine("Surface: " + surfaces[selectedSurfaceIndex].Value);
            report.AppendLine("Default profile layer: " + profileLayerName);
            report.AppendLine("Alignment\tStatus\tLength\tMin Ground Elevation\tMax Ground Elevation");

            using (doc.LockDocument())
            {
                foreach (KeyValuePair<ObjectId, string> item in selectedAlignments)
                {
                    string alignmentName = item.Value;
                    string step = "Open alignment";
                    string status = "FAILED";
                    string lengthText = "";
                    string minText = "";
                    string maxText = "";

                    LogStep("Process alignment", alignmentName, "BEFORE", "");
                    try
                    {
                        using (Transaction tr = db.TransactionManager.StartTransaction())
                        {
                            LogStep(step, alignmentName, "BEFORE", "");
                            var alignment = (CivilDb.Alignment)tr.GetObject(item.Key, OpenMode.ForRead);
                            alignmentName = alignment.Name;
                            double length = alignment.Length;
                            lengthText = length.ToString(fmt, inv);
                            LogStep(step, alignmentName, "AFTER",
                                (alignment.IsReferenceObject ? "DATA REFERENCE" : "NATIVE") + "; length " + lengthText);

                            step = "Open surface";
                            LogStep(step, alignmentName, "BEFORE", surfaces[selectedSurfaceIndex].Value);
                            var surface = (CivilDb.Surface)tr.GetObject(surfaceId, OpenMode.ForRead);
                            LogStep(step, alignmentName, "AFTER",
                                surface.Name + "; " + (surface.IsReferenceObject ? "DATA REFERENCE" : "NATIVE"));

                            string targetName = alignmentName + ProfileSuffix;
                            ObjectId existingId = ObjectId.Null;
                            step = "Check existing profile";
                            LogStep(step, alignmentName, "BEFORE", targetName);
                            foreach (ObjectId profileId in alignment.GetProfileIds())
                            {
                                var candidate = (CivilDb.Profile)tr.GetObject(profileId, OpenMode.ForRead);
                                if (string.Equals(candidate.Name, targetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    existingId = profileId;
                                    break;
                                }
                            }
                            LogStep(step, alignmentName, "AFTER", existingId.IsNull ? "Not found" : "EXISTS - SKIPPED");

                            CivilDb.Profile resultProfile;
                            if (existingId.IsNull)
                            {
                                step = "Create full-length surface profile";
                                LogStep(step, alignmentName, "BEFORE", targetName);
                                ObjectId createdId = CivilDb.Profile.CreateFromSurface(
                                    targetName, item.Key, surfaceId, profileLayerId, profileStyleId,
                                    labelSetId, SampleOffset, alignment.StartingStation, alignment.EndingStation);
                                resultProfile = (CivilDb.Profile)tr.GetObject(createdId, OpenMode.ForRead);
                                LogStep(step, alignmentName, "AFTER", "Created in transaction");
                                status = "CREATED";
                            }
                            else
                            {
                                resultProfile = (CivilDb.Profile)tr.GetObject(existingId, OpenMode.ForRead);
                                status = "SKIPPED";
                                LogStep("Existing profile", alignmentName, "EXISTS - SKIPPED", targetName);
                            }

                            step = "Read ground elevations";
                            LogStep(step, alignmentName, "BEFORE", "");
                            minText = resultProfile.ElevationMin.ToString(fmt, inv);
                            maxText = resultProfile.ElevationMax.ToString(fmt, inv);
                            LogStep(step, alignmentName, "AFTER", "Minimum " + minText + "; maximum " + maxText);

                            step = "Commit alignment transaction";
                            LogStep(step, alignmentName, "BEFORE", status);
                            tr.Commit();
                            LogStep(step, alignmentName, "AFTER", status);
                        }
                    }
                    catch (System.Exception ex)
                    {
                        status = "FAILED";
                        minText = "";
                        maxText = "";
                        string error = alignmentName + " | " + step + " | " + ex.GetType().FullName + " | " + ex;
                        LogStep(step, alignmentName, "ERROR", error);
                        LogStep(step, alignmentName, "AFTER", "FAILED");
                        ed.WriteMessage("\nEGPROFILES: " + error);
                    }

                    report.Append(alignmentName).Append('\t').Append(status).Append('\t')
                          .Append(lengthText).Append('\t').Append(minText).Append('\t')
                          .Append(maxText).AppendLine();
                    LogStep("Process alignment", alignmentName, "AFTER", status);
                }
            }

            LogStep("Final report", "-", "BEFORE", selectedAlignments.Count + " alignments");
            LogStep("Final report", "-", "AFTER", "Log: " + logPath);

            // ======================= 4. REPORT =======================
            if (note.Length > 0) report.AppendLine("Notes:" + note);
            return report.ToString();
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO EGPROFILES  (shown in the EGPROFILESSETTINGS window)
    // =====================================================================
    public class EgProfilesSettings : KhaSettingsBase<EgProfilesSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "EGPROFILES";
        [JsonIgnore] public override string FileKey => "EgProfiles";
        [JsonIgnore] public override string WindowTitle => "EG Profiles Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 500;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask which alignments and which surface each run. Unchecked = every alignment in the drawing; the surface is picked automatically when there is only one (with several surfaces it still asks)."
                : null;

        // ---------- Profiles ----------
        [Category("1. Profiles"), DisplayName("Profile Style"), Description("Profile style for the new EG profiles. It must exist in the drawing; if not, the command stops and lists the available styles.")]
        public string ProfileStyleName { get; set; } = "_V-Center-kha";

        [Category("1. Profiles"), DisplayName("Profile Suffix"), Description("Profile name = alignment name + this. An alignment that already has a profile with that name is skipped.")]
        public string ProfileSuffix { get; set; } = "-EG";

        [Category("1. Profiles"), DisplayName("Label Set"), Description("Profile label set. Blank = the first profile label set in the drawing.")]
        public string LabelSetName { get; set; } = "";

        [Category("1. Profiles"), DisplayName("Profile Layer"), Description("Layer for the profiles. Blank = the drawing's default profile layer (Drawing Settings > Object Layers).")]
        public string ProfileLayerName { get; set; } = "";

        [Category("1. Profiles"), DisplayName("Sample Offset"), Description("Surface sample offset from the alignment (0 = on the alignment).")]
        public double SampleOffset { get; set; } = 0.0;

        // ---------- Source drawing check ----------
        [Category("2. Source Drawing Check"), DisplayName("Check Source Drawing"), Description("Checked = ask before running in a source drawing (Yes/No, default No).")]
        public bool CheckSourceDrawing { get; set; } = true;

        [Category("2. Source Drawing Check"), DisplayName("Source Prefixes"), ListSetting(ItemName = "Prefix"), Description("Drawing-name prefixes treated as source drawings, comma separated. A drawing with a native pipe network also counts.")]
        [EnabledWhen(nameof(CheckSourceDrawing), true)]
        public string SourcePrefixes { get; set; } = "oPipe,oSurface,oAlignment";

        // ---------- Log and report ----------
        [Category("3. Log and Report"), DisplayName("Write Log"), Description("Checked = write a step-by-step log file in the drawing's folder (overwritten each run).")]
        public bool WriteLog { get; set; } = true;

        [Category("3. Log and Report"), DisplayName("Log File Name"), Description("Log file name, saved in the drawing's folder.")]
        [EnabledWhen(nameof(WriteLog), true)]
        public string LogFileName { get; set; } = "EGProfiles_log.txt";

        int _reportDecimals = 2;
        [Category("3. Log and Report"), DisplayName("Report Decimals"), Description("Decimal places for length and elevations in the report. 0 to 8.")]
        public int ReportDecimals { get => _reportDecimals; set => _reportDecimals = Math.Clamp(value, 0, 8); }

        // ---------- Help (EGPROFILES part - preset/export help is added by the menu) ----------
        const string Help =
            "EGPROFILES - Create existing ground (EG) profiles for gas main alignments\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   EGPROFILES           - Run the command\r\n" +
            "   EGPROFILESSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   For each alignment you choose, creates a full-length profile from the EG\r\n" +
            "   surface named <alignment>-EG. Alignments that already have a profile with\r\n" +
            "   that name are skipped, not replaced.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Open the drawing that holds (or data-references) the alignments and\r\n" +
            "      the EG surface.\r\n" +
            "   2. Type EGPROFILES and press Enter. In a source drawing (name starts with\r\n" +
            "      oPipe, oSurface or oAlignment, or a native pipe network) answer Yes to\r\n" +
            "      continue.\r\n" +
            "   3. Type the alignment numbers separated by commas (e.g. 1,3,4), or press\r\n" +
            "      Enter for ALL alignments.\r\n" +
            "   4. Type the number of the EG surface (Enter = 1 if there is only one).\r\n" +
            "      Esc at either prompt cancels without creating anything.\r\n" +
            "   5. The report on the command line lists each alignment with CREATED /\r\n" +
            "      SKIPPED / FAILED, its length and min/max ground elevation.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Profile Style must exist in the drawing.\r\n" +
            "   - Enter at the alignment prompt means every alignment, not only gas mains.\r\n" +
            "   - The log file (Log File Name) is in the drawing's folder - send it along\r\n" +
            "     if the command fails or crashes.\r\n";
    }
}
