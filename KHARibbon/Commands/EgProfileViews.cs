// EGPROFILEVIEWS - Create 750-foot gas main profile views with crossing pipes
// C# (AutoCAD / Civil 3D .NET) conversion of the "Create Gas Main Profile Views with Crossing Pipes"
// KHA script (KH_PROFILEVIEWS, Create Gas Main Profile Views with Crossing Pipes_v2).
// For each gas main alignment you choose, builds a row of profile views (750 ft of station each) from its
// existing ground profile (<alignment>-EG), sets one recommended elevation range for every view, adds the
// crossing pipes (including data-referenced pipes), lines the views up in rows and reports the result.
// Alignments are processed in order of the last number in their names (ALIGNMENT 2 before ALIGNMENT 10,
// ties broken by full name). Every step is written to a crash log next to the drawing.
//
// COMMANDS:
//   EGPROFILEVIEWS          - run the command
//   EGPROFILEVIEWSSETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = Test mode, Set elevation ranges, Add crossing pipes, the crossing network (the one
//   whose name contains Crossing Network Keyword) and the first profile number use their defaults
//   without asking. Build/Update, the source-drawing check, the alignment picks and the insertion
//   point are always asked.
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the EGPROFILEVIEWS command, the EGPROFILEVIEWSSETTINGS command and the options unique
// to EGPROFILEVIEWS (EgProfileViewsSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\EgProfileViewsSettings.json
//
// HOW TO USE:
//   1. Run EGPROFILES first so each alignment has its <alignment>-EG profile.
//   2. Build or Update: Build creates new profile views; Update only re-sets elevation ranges and adds pipes
//      to the alignment's existing views.
//   3. If the drawing looks like a source drawing (name starts with oPipe, oSurface or oAlignment, or it
//      has a native pipe network), answer Yes to continue (default No).
//   4. Test mode (default Yes) builds only the first selected alignment and adds only one pipe - answer
//      No for a full run.
//   5. Select the alignments one at a time, Enter to finish; Enter at the first pick selects all.
//   6. Set recommended elevation ranges (default Yes): pick the crossing pipe network by number (the one
//      with CROSSINGS in its name is the default), then the first profile number (Build only).
//   7. Build only: pick the insertion point for the first profile view.
//   8. Add crossing pipes (default Yes). Esc at any prompt cancels without changing profile views.
//
// NOTES:
//   - The profile view style (View Style) and band set (Band Set) must exist, or the command stops
//     and lists the available ones.
//   - Crossing pipes must be named <Crossing Pipe Prefix><alignment name>-... (e.g. XING-ALIGNMENT 1-3);
//     they are located on the alignment by their midpoint, and their bottom = midpoint elevation - half
//     the outer diameter.
//   - Elevation range: bottom = lowest crossing pipe bottom - Bottom Clearance (rounded down), top = highest
//     EG elevation + Top Clearance (rounded up), sampled every Ground Sample Interval ft. One range is used
//     for ALL views so their heights match. With no ground data or no crossing pipes, ranges stay automatic.
//   - Views that already cover the same station range are skipped. Pipes already drawn in a view are
//     skipped; data-referenced pipes that cannot be added are listed as "DATA REF - ADD MANUALLY".
//   - The crash log (Log File Name) is overwritten on each run.
//   - Needs Civil 3D: the project must reference AeccDbMgd.dll and AecBaseMgd.dll.
//
// The code inside Execute() is carried over from the script almost line for line (same steps, prompts,
// log lines and report) so the crash log reads the same as the script's.

#nullable disable

using System;
using System.ComponentModel;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using Autodesk.Civil;
using Autodesk.Civil.ApplicationServices;
using Autodesk.Civil.DatabaseServices;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using Alignment = Autodesk.Civil.DatabaseServices.Alignment;
using Profile = Autodesk.Civil.DatabaseServices.Profile;
using ProfileView = Autodesk.Civil.DatabaseServices.ProfileView;
using Network = Autodesk.Civil.DatabaseServices.Network;
using Pipe = Autodesk.Civil.DatabaseServices.Pipe;

[assembly: CommandClass(typeof(KHARibbon.EgProfileViewsCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (EGPROFILEVIEWS)
    // =====================================================================
    public class EgProfileViewsCommand
    {
        // Opens the universal settings window with the EGPROFILEVIEWS options
        [CommandMethod("EGPROFILEVIEWSSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<EgProfileViewsSettings>();

        [CommandMethod("EGPROFILEVIEWS", CommandFlags.Modal)]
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
                result = "EGPROFILEVIEWS error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with EGPROFILEVIEWSSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            EgProfileViewsSettings S = EgProfileViewsSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "EGPROFILEVIEWS cancelled.";
            string ViewStyleName          = S.ViewStyleName ?? "";          // profile view style (must exist)
            string BandSetName            = S.BandSetName ?? "";            // profile view band set (must exist)
            string EgProfileSuffix        = S.EgProfileSuffix ?? "";        // EG profile name = alignment name + this (made by EGPROFILES)
            string ViewNamePrefix         = S.ViewNamePrefix ?? "";         // view name = prefix + number + " - " + alignment name
            double ViewLength             = S.ViewLength;                   // station length of each profile view (ft)
            string CrossingPipePrefix     = S.CrossingPipePrefix ?? "";     // crossing pipes are named prefix + alignment name + "-..."
            string CrossingNetworkKeyword = S.CrossingNetworkKeyword ?? ""; // default network in the network prompt = name containing this
            double GroundSampleInterval   = S.GroundSampleInterval;         // EG sampling interval for the highest ground (ft)
            double BottomClearance        = S.BottomClearance;              // range bottom = lowest pipe bottom - this (then rounded down)
            double TopClearance           = S.TopClearance;                 // range top = highest ground + this (then rounded up)
            double ViewGap                = S.ViewGap;                      // horizontal gap between views in a row (drawing units)
            double RowGap                 = S.RowGap;                       // vertical gap between alignment rows (drawing units)
            bool   DefaultTestMode        = S.DefaultTestMode;              // default answer to "Test mode" (true = Yes)
            bool   DefaultSetRanges       = S.DefaultSetRanges;             // default answer to "Set recommended elevation ranges"
            bool   DefaultAddPipes        = S.DefaultAddPipes;              // default answer to "Add crossing pipes to profile views"
            int    FirstProfileNumber     = S.FirstProfileNumber;           // default answer to "First profile number"
            string SourcePrefixes         = S.SourcePrefixes ?? "";         // drawing-name prefixes treated as source drawings
            string LogFileName            = S.LogFileName ?? "";            // crash log name, saved in the drawing's folder
            int    ReportDecimals         = S.ReportDecimals;               // decimal places in the log and report
            bool   PromptForAnswers       = S.PromptUser;                   // false = Yes/No and number questions use their defaults
            // ---------------------------------------------------------------------------

            Editor ed = doc.Editor;
            Database db = doc.Database;
            CivilDocument civilDoc = CivilApplication.ActiveDocument;
            if (civilDoc == null) return "EGPROFILEVIEWS: This command needs Civil 3D.";
            if (presetUsed.Length > 0) ed.WriteMessage("\nEGPROFILEVIEWS: preset \"" + presetUsed + "\".");

            string drawingFile = db.Filename;
            string drawingFolder = string.IsNullOrWhiteSpace(drawingFile)
                ? System.Environment.CurrentDirectory
                : System.IO.Path.GetDirectoryName(drawingFile);
            if (string.IsNullOrWhiteSpace(drawingFolder))
                drawingFolder = System.Environment.CurrentDirectory;

            string logPath = System.IO.Path.Combine(drawingFolder, LogFileName);
            System.IO.File.WriteAllText(logPath, "");

            void Log(string position, string step, string alignment, string view, string detail = "")
            {
                string line = System.DateTime.Now.ToString(
                    "yyyy-MM-dd HH:mm:ss.fff", System.Globalization.CultureInfo.InvariantCulture)
                    + " | " + position + " | " + step
                    + " | alignment=" + alignment + " | view=" + view
                    + (detail.Length == 0 ? "" : " | " + detail)
                    + System.Environment.NewLine;
                System.IO.File.AppendAllText(logPath, line);
            }

            string Failure(string step, string alignment, string view, System.Exception exception)
            {
                string detail = exception.GetType().FullName + ": " + exception.Message;
                Log("ERROR", step, alignment, view, detail + System.Environment.NewLine + exception);
                ed.WriteMessage("\n" + alignment + " | " + view + " | " + step + " | " + detail);
                return alignment + " | " + view + " | " + step + " | " + detail;
            }

            // Prompt User off: a number prompt with a default returns the default without asking
            (PromptStatus Status, int Value) AskInteger(PromptIntegerOptions options)
            {
                if (!PromptForAnswers && options.UseDefaultValue)
                    return (PromptStatus.OK, options.DefaultValue);
                PromptIntegerResult result = ed.GetInteger(options);
                return (result.Status, result.Value);
            }

            PromptStatus AskYesNo(string message, bool defaultYes, out bool answer, bool alwaysAsk = false)
            {
                if (!PromptForAnswers && !alwaysAsk)
                {
                    answer = defaultYes;          // Prompt User off: use the default answer
                    return PromptStatus.None;
                }
                PromptKeywordOptions options = new PromptKeywordOptions(
                    "\n" + message + " [Yes/No] <" + (defaultYes ? "Yes" : "No") + ">: ");
                options.AllowNone = true;
                options.Keywords.Add("Yes");
                options.Keywords.Add("No");
                options.Keywords.Default = defaultYes ? "Yes" : "No";
                PromptResult result = ed.GetKeywords(options);
                answer = result.Status == PromptStatus.None
                    ? defaultYes
                    : result.Status == PromptStatus.OK
                      && string.Equals(result.StringResult, "Yes",
                          System.StringComparison.OrdinalIgnoreCase);
                return result.Status;
            }

            void RemoveIncompleteView(ObjectId id, string alignment, string name)
            {
                if (id.IsNull)
                    return;

                Log("BEFORE", "Remove incomplete view", alignment, name);
                try
                {
                    using (Transaction transaction = db.TransactionManager.StartTransaction())
                    {
                        ProfileView view = transaction.GetObject(id, OpenMode.ForWrite) as ProfileView;
                        if (view != null && !view.IsErased)
                            view.Erase();
                        transaction.Commit();
                    }
                    Log("AFTER", "Remove incomplete view", alignment, name);
                }
                catch (System.Exception exception)
                {
                    Failure("Remove incomplete view", alignment, name, exception);
                }
            }

            string F(double value)
            {
                return value.ToString("F" + ReportDecimals, System.Globalization.CultureInfo.InvariantCulture);
            }

            bool Finite(double value)
            {
                return !double.IsNaN(value) && !double.IsInfinity(value);
            }

            Point3d AlignmentPoint(Alignment alignment, double station)
            {
                double x = 0;
                double y = 0;
                alignment.PointLocation(station, 0, ref x, ref y);
                return new Point3d(x, y, 0);
            }

            string NetworkKey(string name)
            {
                System.Text.StringBuilder key = new System.Text.StringBuilder();
                foreach (char character in name)
                {
                    if (character != ' ' && character != '-' && character != '_')
                        key.Append(char.ToUpperInvariant(character));
                }
                return key.ToString();
            }

            int CompareAlignmentNames(string left, string right)
            {
                int leftEnd = left.Length;
                while (leftEnd > 0 && !char.IsDigit(left[leftEnd - 1]))
                    leftEnd--;
                int leftStart = leftEnd;
                while (leftStart > 0 && char.IsDigit(left[leftStart - 1]))
                    leftStart--;
                while (leftStart < leftEnd && left[leftStart] == '0')
                    leftStart++;

                int rightEnd = right.Length;
                while (rightEnd > 0 && !char.IsDigit(right[rightEnd - 1]))
                    rightEnd--;
                int rightStart = rightEnd;
                while (rightStart > 0 && char.IsDigit(right[rightStart - 1]))
                    rightStart--;
                while (rightStart < rightEnd && right[rightStart] == '0')
                    rightStart++;

                bool leftHasNumber = leftEnd > 0;
                bool rightHasNumber = rightEnd > 0;
                if (leftHasNumber != rightHasNumber)
                    return leftHasNumber ? -1 : 1;

                if (leftHasNumber)
                {
                    int leftLength = leftEnd - leftStart;
                    int rightLength = rightEnd - rightStart;
                    if (leftLength != rightLength)
                        return leftLength.CompareTo(rightLength);

                    for (int i = 0; i < leftLength; i++)
                    {
                        int difference = left[leftStart + i].CompareTo(right[rightStart + i]);
                        if (difference != 0)
                            return difference;
                    }
                }

                int textOrder = string.Compare(
                    left, right, System.StringComparison.OrdinalIgnoreCase);
                return textOrder != 0
                    ? textOrder
                    : string.Compare(left, right, System.StringComparison.Ordinal);
            }

            void CollectAssignedPipes(
                Transaction transaction, Alignment alignment, string alignmentName,
                System.Collections.Generic.List<KhProfileViewPlan> alignmentPlans,
                ObjectId networkId,
                System.Collections.Generic.Dictionary<ObjectId,
                    System.Collections.Generic.List<KhAssignedPipe>> assignedPipesByView)
            {
                Network network =
                    (Network)transaction.GetObject(networkId, OpenMode.ForRead);
                System.Collections.Generic.List<ObjectId> pipeIds =
                    new System.Collections.Generic.List<ObjectId>();
                foreach (ObjectId id in network.GetPipeIds())
                    pipeIds.Add(id);

                string requiredPrefix = CrossingPipePrefix + alignmentName + "-";

                foreach (ObjectId pipeId in pipeIds)
                {
                    string name = pipeId.ToString();

                    try
                    {
                        Pipe pipe = (Pipe)transaction.GetObject(pipeId, OpenMode.ForRead);
                        name = pipe.Name;
                        if (name == null || !name.StartsWith(
                            requiredPrefix, System.StringComparison.OrdinalIgnoreCase))
                            continue;

                        Point3d start = pipe.StartPoint;
                        Point3d end = pipe.EndPoint;
                        Point3d midpoint = new Point3d(
                            (start.X + end.X) / 2.0,
                            (start.Y + end.Y) / 2.0,
                            (start.Z + end.Z) / 2.0);
                        double diameter = pipe.OuterDiameterOrWidth;
                        if (!Finite(midpoint.X) || !Finite(midpoint.Y)
                            || !Finite(midpoint.Z)
                            || !Finite(diameter) || diameter <= 0)
                            continue;

                        double station = double.NaN;
                        double offset = double.NaN;
                        try
                        {
                            alignment.StationOffset(
                                midpoint.X, midpoint.Y, ref station, ref offset);
                        }
                        catch (System.Exception exception)
                        {
                            Log("ERROR", "Locate crossing pipe", alignmentName, "",
                                name + " | " + exception.GetType().FullName
                                + ": " + exception.Message);
                            continue;
                        }

                        double bottomElevation = midpoint.Z - diameter / 2.0;
                        if (!Finite(station) || !Finite(offset)
                            || !Finite(bottomElevation))
                            continue;

                        foreach (KhProfileViewPlan view in alignmentPlans)
                        {
                            if (station >= view.Start && station <= view.End)
                            {
                                assignedPipesByView[view.ViewId].Add(new KhAssignedPipe
                                {
                                    Id = pipeId,
                                    Name = name,
                                    Station = station,
                                    Offset = offset,
                                    BottomElevation = bottomElevation
                                });
                                break;
                            }
                        }
                    }
                    catch (System.Exception exception)
                    {
                        Log("ERROR", "Read crossing pipe", alignmentName, "",
                            name + " | " + exception.GetType().FullName
                            + ": " + exception.Message);
                    }
                }
            }

            // ======================= 1. INVENTORY AND STYLE CHECK =======================
            Log("BEFORE", "Start", "", "", "drawing=" + doc.Name);
            Log("AFTER", "Start", "", "", "drawing=" + doc.Name + "; log=" + logPath);

            ObjectId viewStyleId = ObjectId.Null;
            ObjectId bandSetId = ObjectId.Null;
            System.Collections.Generic.List<string> availableViewStyles =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.List<string> availableBandSets =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.List<(string Name, ObjectId Id)> allAlignments =
                new System.Collections.Generic.List<(string Name, ObjectId Id)>();
            System.Collections.Generic.List<(string Name, ObjectId Id, int PipeCount)> networks =
                new System.Collections.Generic.List<(string Name, ObjectId Id, int PipeCount)>();
            System.Collections.Generic.List<string> errors =
                new System.Collections.Generic.List<string>();
            bool nativeNetworkFound = false;

            Log("BEFORE", "Inventory and style check", "", "");
            try
            {
                using (Transaction transaction = db.TransactionManager.StartTransaction())
                {
                    foreach (ObjectId id in civilDoc.Styles.ProfileViewStyles)
                    {
                        Autodesk.Civil.DatabaseServices.Styles.ProfileViewStyle style =
                            (Autodesk.Civil.DatabaseServices.Styles.ProfileViewStyle)
                            transaction.GetObject(id, OpenMode.ForRead);
                        availableViewStyles.Add(style.Name);
                        if (string.Equals(style.Name, ViewStyleName,
                            System.StringComparison.OrdinalIgnoreCase))
                            viewStyleId = id;
                    }

                    foreach (ObjectId id in civilDoc.Styles.ProfileViewBandSetStyles)
                    {
                        Autodesk.Civil.DatabaseServices.Styles.ProfileViewBandSetStyle style =
                            (Autodesk.Civil.DatabaseServices.Styles.ProfileViewBandSetStyle)
                            transaction.GetObject(id, OpenMode.ForRead);
                        availableBandSets.Add(style.Name);
                        if (string.Equals(style.Name, BandSetName,
                            System.StringComparison.OrdinalIgnoreCase))
                            bandSetId = id;
                    }

                    foreach (ObjectId id in civilDoc.GetAlignmentIds())
                    {
                        Alignment alignment = (Alignment)transaction.GetObject(id, OpenMode.ForRead);
                        allAlignments.Add((alignment.Name, id));
                        Log("FOUND", "Alignment", alignment.Name, "",
                            alignment.IsReferenceObject ? "data reference" : "native");
                    }

                    foreach (ObjectId id in civilDoc.GetPipeNetworkIds())
                    {
                        Network network = (Network)transaction.GetObject(id, OpenMode.ForRead);
                        int pipeCount = network.GetPipeIds().Count;
                        networks.Add((network.Name, id, pipeCount));
                        if (!network.IsReferenceObject)
                            nativeNetworkFound = true;
                        Log("FOUND", "Pipe network", "", "",
                            network.Name + " | "
                            + (network.IsReferenceObject ? "data reference" : "native")
                            + " | pipes=" + pipeCount);
                    }

                    transaction.Commit();
                }
                Log("AFTER", "Inventory and style check", "", "");
            }
            catch (System.Exception exception)
            {
                string error = Failure("Inventory and style check", "", "", exception);
                return $"Inventory failed: {error}\nCrash log: {logPath}";
            }

            if (viewStyleId.IsNull || bandSetId.IsNull)
            {
                string missing =
                    (viewStyleId.IsNull ? "Missing profile view style: " + ViewStyleName + "\n" : "")
                    + (bandSetId.IsNull ? "Missing profile view band set: " + BandSetName + "\n" : "")
                    + "Available profile view styles: "
                    + (availableViewStyles.Count == 0 ? "(none)" : string.Join(", ", availableViewStyles))
                    + "\nAvailable profile view band sets: "
                    + (availableBandSets.Count == 0 ? "(none)" : string.Join(", ", availableBandSets))
                    + "\nCrash log: " + logPath;
                Log("STOP", "Missing required style", "", "", missing);
                return $"{missing}";
            }

            // ======================= 2. PROMPTS =======================
            Log("BEFORE", "Build or update prompt", "", "");
            PromptKeywordOptions actionOptions = new PromptKeywordOptions(
                "\nBuild views or update elevations only? [Build/Update] <Build>: ");
            actionOptions.AllowNone = true;
            actionOptions.Keywords.Add("Build");
            actionOptions.Keywords.Add("Update");
            actionOptions.Keywords.Default = "Build";
            PromptResult actionResult = ed.GetKeywords(actionOptions);
            if (actionResult.Status != PromptStatus.OK
                && actionResult.Status != PromptStatus.None)
                return $"Canceled without changing profile views. Crash log: {logPath}";
            bool updateOnly = actionResult.Status == PromptStatus.OK
                && string.Equals(actionResult.StringResult, "Update",
                    System.StringComparison.OrdinalIgnoreCase);
            Log("AFTER", "Build or update prompt", "", "",
                updateOnly ? "Update" : "Build");

            allAlignments.Sort((left, right) =>
                CompareAlignmentNames(left.Name, right.Name));
            networks.Sort((left, right) =>
                System.StringComparer.OrdinalIgnoreCase.Compare(left.Name, right.Name));

            string drawingBaseName = System.IO.Path.GetFileNameWithoutExtension(doc.Name);
            bool looksLikeSource = nativeNetworkFound;
            foreach (string prefix in (SourcePrefixes ?? "").Split(new[] { ',' }))
                if (prefix.Trim().Length > 0
                    && drawingBaseName.StartsWith(prefix.Trim(), System.StringComparison.OrdinalIgnoreCase))
                    looksLikeSource = true;

            if (looksLikeSource)
            {
                Log("BEFORE", "Source drawing confirmation", "", "");
                bool continueInSource;
                PromptStatus status = AskYesNo(
                    "This appears to be a source drawing. Continue", false, out continueInSource, true);
                Log("AFTER", "Source drawing confirmation", "", "",
                    status + "; continue=" + continueInSource);
                if ((status != PromptStatus.OK && status != PromptStatus.None) || !continueInSource)
                    return $"Stopped without creating profile views. Crash log: {logPath}";
            }

            if (allAlignments.Count == 0)
            {
                Log("STOP", "No alignments", "", "");
                return $"No alignments were found. Crash log: {logPath}";
            }

            Log("BEFORE", "Test-mode prompt", "", "");
            bool testMode;
            PromptStatus testStatus = AskYesNo(
                "Test mode: build only the first selected alignment", DefaultTestMode, out testMode);
            Log("AFTER", "Test-mode prompt", "", "", testStatus + "; test=" + testMode);
            if (testStatus != PromptStatus.OK && testStatus != PromptStatus.None)
                return $"Canceled without creating profile views. Crash log: {logPath}";

            System.Collections.Generic.List<(string Name, ObjectId Id)> selected =
                new System.Collections.Generic.List<(string Name, ObjectId Id)>();
            System.Collections.Generic.HashSet<ObjectId> selectedIds =
                new System.Collections.Generic.HashSet<ObjectId>();

            Log("BEFORE", "Select alignments", "", "");
            for (int selectionIndex = 0; selectionIndex < allAlignments.Count; selectionIndex++)
            {
                PromptEntityOptions options = new PromptEntityOptions(
                    selected.Count == 0
                        ? "\nSelect alignments in order; Enter selects all in name order: "
                        : "\nSelect next alignment; Enter finishes: ");
                options.AllowNone = true;
                options.SetRejectMessage("\nSelect a Civil 3D alignment.");
                options.AddAllowedClass(typeof(Alignment), false);
                PromptEntityResult result = ed.GetEntity(options);

                if (result.Status == PromptStatus.None)
                {
                    if (selected.Count == 0)
                        selected.AddRange(allAlignments);
                    break;
                }

                if (result.Status != PromptStatus.OK)
                {
                    Log("AFTER", "Select alignments", "", "", "canceled");
                    return $"Canceled without creating profile views. Crash log: {logPath}";
                }

                if (!selectedIds.Add(result.ObjectId))
                    continue;

                foreach ((string Name, ObjectId Id) candidate in allAlignments)
                {
                    if (candidate.Id == result.ObjectId)
                    {
                        selected.Add(candidate);
                        break;
                    }
                }
            }

            if (testMode && selected.Count > 1)
                selected.RemoveRange(1, selected.Count - 1);
            selected.Sort((left, right) =>
                CompareAlignmentNames(left.Name, right.Name));
            System.Collections.Generic.List<string> sortedAlignmentNames =
                new System.Collections.Generic.List<string>();
            foreach ((string Name, ObjectId Id) item in selected)
                sortedAlignmentNames.Add(item.Name);
            Log("INFO", "ORDER: " + string.Join(", ", sortedAlignmentNames), "", "");
            Log("AFTER", "Select alignments", "", "", "count=" + selected.Count);

            if (selected.Count == 0)
                return $"No alignments selected. Crash log: {logPath}";

            Log("BEFORE", "Elevation-range prompt", "", "");
            bool setRanges;
            PromptStatus rangeStatus = AskYesNo(
                "Set recommended elevation ranges", DefaultSetRanges, out setRanges);
            Log("AFTER", "Elevation-range prompt", "", "",
                rangeStatus + "; enabled=" + setRanges);
            if (rangeStatus != PromptStatus.OK && rangeStatus != PromptStatus.None)
                return $"Canceled without creating profile views. Crash log: {logPath}";

            ObjectId crossingNetworkId = ObjectId.Null;
            string crossingNetworkName = "(none)";
            int nextNumber = 1;

            if (setRanges)
            {
                if (networks.Count > 0)
                {
                    int defaultNetwork = 0;
                    System.Text.StringBuilder choices = new System.Text.StringBuilder();
                    for (int i = 0; i < networks.Count; i++)
                    {
                        if (networks[i].Name.IndexOf(
                            CrossingNetworkKeyword, System.StringComparison.OrdinalIgnoreCase) >= 0)
                            defaultNetwork = i;
                        choices.Append("\n").Append(i + 1).Append(" = ")
                            .Append(networks[i].Name).Append(" (")
                            .Append(networks[i].PipeCount).Append(" pipes)");
                    }

                    Log("BEFORE", "Crossing-network prompt", "", "");
                    PromptIntegerOptions networkOptions = new PromptIntegerOptions(
                        "\nCrossing pipe network:" + choices
                        + "\nNetwork number <" + (defaultNetwork + 1) + ">: ");
                    networkOptions.LowerLimit = 1;
                    networkOptions.UpperLimit = networks.Count;
                    networkOptions.UseDefaultValue = true;
                    networkOptions.DefaultValue = defaultNetwork + 1;
                    var networkResult = AskInteger(networkOptions);
                    if (networkResult.Status != PromptStatus.OK)
                        return $"Canceled without creating profile views. Crash log: {logPath}";

                    crossingNetworkName = networks[networkResult.Value - 1].Name;
                    string selectedNetworkKey = NetworkKey(crossingNetworkName);
                    foreach ((string Name, ObjectId Id, int PipeCount) candidate in networks)
                    {
                        if (NetworkKey(candidate.Name) == selectedNetworkKey
                            && candidate.Id == networks[networkResult.Value - 1].Id)
                        {
                            crossingNetworkId = candidate.Id;
                            break;
                        }
                    }

                    if (crossingNetworkId.IsNull
                        || networks[networkResult.Value - 1].PipeCount == 0)
                    {
                        string message = "Selected pipe network "
                            + crossingNetworkName + " has 0 pipes or could not be found. "
                            + "No profile views were changed.";
                        Log("STOP", "Crossing-network prompt", "", "", message);
                        return $"{message}\nCrash log: {logPath}";
                    }

                    Log("AFTER", "Crossing-network prompt", "", "",
                        crossingNetworkName + "; pipes="
                        + networks[networkResult.Value - 1].PipeCount);
                }
                else
                {
                    Log("WARNING", "Crossing-network prompt", "", "",
                        "No gravity pipe networks found; ranges will remain automatic.");
                }

                if (!updateOnly)
                {
                    Log("BEFORE", "First profile number prompt", "", "");
                    PromptIntegerOptions numberOptions =
                        new PromptIntegerOptions("\nFirst profile number <" + FirstProfileNumber + ">: ");
                    numberOptions.LowerLimit = 1;
                    numberOptions.UseDefaultValue = true;
                    numberOptions.DefaultValue = FirstProfileNumber;
                    var numberResult = AskInteger(numberOptions);
                    if (numberResult.Status != PromptStatus.OK)
                        return $"Canceled without creating profile views. Crash log: {logPath}";
                    nextNumber = numberResult.Value;
                    Log("AFTER", "First profile number prompt", "", "", "number=" + nextNumber);
                }
            }

            Point3d firstInsertion = Point3d.Origin;
            if (!updateOnly)
            {
                Log("BEFORE", "Insertion-point prompt", "", "");
                PromptPointResult pointResult =
                    ed.GetPoint(new PromptPointOptions("\nInsertion point for first profile view: "));
                if (pointResult.Status != PromptStatus.OK)
                    return $"Canceled without creating profile views. Crash log: {logPath}";
                firstInsertion = pointResult.Value;
                Log("AFTER", "Insertion-point prompt", "", "", firstInsertion.ToString());
            }

            Log("BEFORE", "Add crossing pipes prompt", "", "");
            bool addCrossingPipes;
            PromptStatus addPipesStatus = AskYesNo(
                "Add crossing pipes to profile views", DefaultAddPipes, out addCrossingPipes);
            Log("AFTER", "Add crossing pipes prompt", "", "",
                addPipesStatus + "; add=" + addCrossingPipes);
            if (addPipesStatus != PromptStatus.OK
                && addPipesStatus != PromptStatus.None)
                return $"Canceled without creating profile views. Crash log: {logPath}";

            if (addCrossingPipes && crossingNetworkId.IsNull && !setRanges
                && networks.Count > 0)
            {
                int defaultNetwork = 0;
                System.Text.StringBuilder choices = new System.Text.StringBuilder();
                for (int i = 0; i < networks.Count; i++)
                {
                    if (networks[i].Name.IndexOf(
                        CrossingNetworkKeyword, System.StringComparison.OrdinalIgnoreCase) >= 0)
                        defaultNetwork = i;
                    choices.Append("\n").Append(i + 1).Append(" = ")
                        .Append(networks[i].Name).Append(" (")
                        .Append(networks[i].PipeCount).Append(" pipes)");
                }

                Log("BEFORE", "Crossing-network prompt for Phase 3", "", "");
                PromptIntegerOptions networkOptions = new PromptIntegerOptions(
                    "\nCrossing pipe network:" + choices
                    + "\nNetwork number <" + (defaultNetwork + 1) + ">: ");
                networkOptions.LowerLimit = 1;
                networkOptions.UpperLimit = networks.Count;
                networkOptions.UseDefaultValue = true;
                networkOptions.DefaultValue = defaultNetwork + 1;
                var networkResult = AskInteger(networkOptions);
                if (networkResult.Status != PromptStatus.OK)
                    return $"Canceled without creating profile views. Crash log: {logPath}";

                int networkIndex = networkResult.Value - 1;
                crossingNetworkId = networks[networkIndex].Id;
                crossingNetworkName = networks[networkIndex].Name;
                if (networks[networkIndex].PipeCount == 0)
                {
                    string message = "Selected pipe network "
                        + crossingNetworkName + " has 0 pipes. No profile views were changed.";
                    Log("STOP", "Crossing-network prompt for Phase 3", "", "", message);
                    return $"{message}\nCrash log: {logPath}";
                }
                Log("AFTER", "Crossing-network prompt for Phase 3", "", "",
                    crossingNetworkName + "; pipes=" + networks[networkIndex].PipeCount);
            }

            System.Collections.Generic.Dictionary<ObjectId,
                System.Collections.Generic.List<KhAssignedPipe>> assignedPipesByView =
                new System.Collections.Generic.Dictionary<ObjectId,
                    System.Collections.Generic.List<KhAssignedPipe>>();

            System.Collections.Generic.List<KhProfileViewPlan> plans =
                new System.Collections.Generic.List<KhProfileViewPlan>();
            System.Collections.Generic.List<string> skipped =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.HashSet<string> usedNames =
                new System.Collections.Generic.HashSet<string>(
                    System.StringComparer.OrdinalIgnoreCase);

            // ======================= 3. VALIDATE EG PROFILES AND PLAN STATION RANGES =======================
            Log("BEFORE", "Validate EG profiles and plan station ranges", "", "");
            try
            {
                using (Transaction transaction = db.TransactionManager.StartTransaction())
                {
                    foreach ((string Name, ObjectId Id) item in allAlignments)
                    {
                        try
                        {
                            Alignment alignment =
                                (Alignment)transaction.GetObject(item.Id, OpenMode.ForRead);
                            foreach (ObjectId viewId in alignment.GetProfileViewIds())
                            {
                                ProfileView existing =
                                    transaction.GetObject(viewId, OpenMode.ForRead) as ProfileView;
                                if (existing != null)
                                    usedNames.Add(existing.Name);
                            }
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Inventory existing views", item.Name, "", exception));
                            skipped.Add(item.Name + ": existing views could not be checked; skipped.");
                        }
                    }

                    foreach ((string Name, ObjectId Id) item in selected)
                    {
                        if (skipped.Exists(text => text.StartsWith(
                            item.Name + ": existing views could not be checked",
                            System.StringComparison.OrdinalIgnoreCase)))
                            continue;

                        Log("BEFORE", "Validate alignment", item.Name, "");
                        try
                        {
                            Alignment alignment =
                                (Alignment)transaction.GetObject(item.Id, OpenMode.ForRead);
                            ObjectId egId = ObjectId.Null;

                            foreach (ObjectId profileId in alignment.GetProfileIds())
                            {
                                Profile profile =
                                    transaction.GetObject(profileId, OpenMode.ForRead) as Profile;
                                if (profile != null
                                    && string.Equals(profile.Name, item.Name + EgProfileSuffix,
                                        System.StringComparison.OrdinalIgnoreCase))
                                {
                                    egId = profileId;
                                    break;
                                }
                            }

                            if (egId.IsNull)
                            {
                                string warning = item.Name + ": missing " + item.Name
                                    + EgProfileSuffix + ". Run EGPROFILES first; alignment skipped.";
                                skipped.Add(warning);
                                Log("WARNING", "Validate alignment", item.Name, "", warning);
                                Log("AFTER", "Validate alignment", item.Name, "", "skipped");
                                continue;
                            }

                            double start = alignment.StartingStation;
                            double end = alignment.EndingStation;
                            double length = end - start;
                            if (!Finite(length) || length <= 0)
                            {
                                skipped.Add(item.Name + ": invalid station length; skipped.");
                                Log("AFTER", "Validate alignment", item.Name, "", "invalid length");
                                continue;
                            }

                            if (updateOnly)
                            {
                                System.Collections.Generic.List<KhProfileViewPlan> existingPlans =
                                    new System.Collections.Generic.List<KhProfileViewPlan>();
                                foreach (ObjectId viewId in alignment.GetProfileViewIds())
                                {
                                    ProfileView existing =
                                        transaction.GetObject(viewId, OpenMode.ForRead) as ProfileView;
                                    if (existing == null)
                                        continue;

                                    int profileNumber = nextNumber++;
                                    if (ViewNamePrefix.Length > 0 && existing.Name.StartsWith(ViewNamePrefix,
                                        System.StringComparison.OrdinalIgnoreCase))
                                    {
                                        string remainder = existing.Name.Substring(ViewNamePrefix.Length);
                                        int separator = remainder.IndexOf(" - ",
                                            System.StringComparison.Ordinal);
                                        int parsed;
                                        if (separator > 0
                                            && int.TryParse(remainder.Substring(0, separator),
                                                out parsed))
                                            profileNumber = parsed;
                                    }

                                    existingPlans.Add(new KhProfileViewPlan
                                    {
                                        AlignmentId = item.Id,
                                        EgProfileId = egId,
                                        ViewId = viewId,
                                        AlignmentName = item.Name,
                                        ViewName = existing.Name,
                                        Number = profileNumber,
                                        Start = existing.StationStart,
                                        End = existing.StationEnd,
                                        State = "Existing"
                                    });
                                }

                                existingPlans.Sort((left, right) =>
                                    left.Start.CompareTo(right.Start));
                                plans.AddRange(existingPlans);
                                Log("AFTER", "Validate alignment", item.Name, "",
                                    "existing views=" + existingPlans.Count);
                                continue;
                            }

                            System.Collections.Generic.List<double> breaks =
                                new System.Collections.Generic.List<double>();
                            breaks.Add(start);
                            int fullSegments = (int)System.Math.Floor(length / ViewLength);
                            for (int index = 1; index <= fullSegments; index++)
                            {
                                double station = start + index * ViewLength;
                                if (station < end)
                                    breaks.Add(station);
                            }
                            breaks.Add(end);

                            for (int index = 1; index < breaks.Count; index++)
                            {
                                double segmentStart = breaks[index - 1];
                                double segmentEnd = breaks[index];
                                bool alreadyExists = false;

                                foreach (ObjectId viewId in alignment.GetProfileViewIds())
                                {
                                    ProfileView existing =
                                        transaction.GetObject(viewId, OpenMode.ForRead) as ProfileView;
                                    if (existing != null
                                        && System.Math.Abs(existing.StationStart - segmentStart) < 0.01
                                        && System.Math.Abs(existing.StationEnd - segmentEnd) < 0.01)
                                    {
                                        alreadyExists = true;
                                        skipped.Add(item.Name + " " + F(segmentStart) + "–"
                                            + F(segmentEnd) + ": already has view "
                                            + existing.Name + "; skipped.");
                                        Log("SKIP", "Existing station range", item.Name, existing.Name);
                                        break;
                                    }
                                }

                                if (!alreadyExists)
                                {
                                    plans.Add(new KhProfileViewPlan
                                    {
                                        AlignmentId = item.Id,
                                        EgProfileId = egId,
                                        AlignmentName = item.Name,
                                        Start = segmentStart,
                                        End = segmentEnd
                                    });
                                }
                            }

                            Log("AFTER", "Validate alignment", item.Name, "",
                                "segments=" + (breaks.Count - 1));
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Validate alignment", item.Name, "", exception));
                            skipped.Add(item.Name + ": validation failed; skipped.");
                        }
                    }

                    transaction.Commit();
                }

                Log("AFTER", "Validate EG profiles and plan station ranges", "", "",
                    "planned=" + plans.Count);
            }
            catch (System.Exception exception)
            {
                string error = Failure("Validate EG profiles and plan station ranges",
                    "", "", exception);
                return $"Planning failed: {error}\nCrash log: {logPath}";
            }

            plans.Sort((left, right) =>
            {
                int nameOrder = CompareAlignmentNames(
                    left.AlignmentName, right.AlignmentName);
                return nameOrder != 0 ? nameOrder : left.Start.CompareTo(right.Start);
            });

            // ======================= 4. PHASE 1 - CREATE PROFILE VIEWS =======================
            if (!updateOnly)
            {
            Log("BEFORE", "Phase 1", "", "");
            try
            {
                foreach (KhProfileViewPlan plan in plans)
                {
                    string baseName = ViewNamePrefix + nextNumber + " - " + plan.AlignmentName;
                    string uniqueName = baseName;
                    for (int suffix = 2;
                        usedNames.Contains(uniqueName) && suffix <= usedNames.Count + plans.Count + 2;
                        suffix++)
                        uniqueName = baseName + " (" + suffix + ")";

                    plan.ViewName = uniqueName;
                    plan.Number = nextNumber;
                    Log("BEFORE", "Phase 1 view", plan.AlignmentName, plan.ViewName);

                    try
                    {
                        Point3d insertion = firstInsertion;

                        Log("BEFORE", "Create view", plan.AlignmentName, plan.ViewName);
                        using (Transaction transaction = db.TransactionManager.StartTransaction())
                        {
                            plan.ViewId = ProfileView.Create(
                                plan.AlignmentId, insertion, plan.ViewName, bandSetId, viewStyleId);
                            transaction.Commit();
                        }
                        Log("AFTER", "Create view", plan.AlignmentName, plan.ViewName);

                        Log("BEFORE", "Set station range", plan.AlignmentName, plan.ViewName);
                        using (Transaction transaction = db.TransactionManager.StartTransaction())
                        {
                            ProfileView view =
                                (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForWrite);
                            view.StationRangeMode = StationRangeType.UserSpecified;
                            view.StationStart = plan.Start;
                            view.StationEnd = plan.End;
                            transaction.Commit();
                        }
                        Log("AFTER", "Set station range", plan.AlignmentName, plan.ViewName);

                        plan.State = "Created";
                        usedNames.Add(plan.ViewName);
                        nextNumber++;
                        Log("AFTER", "Phase 1 view", plan.AlignmentName, plan.ViewName);
                    }
                    catch (System.Exception exception)
                    {
                        errors.Add(Failure("Phase 1 view",
                            plan.AlignmentName, plan.ViewName, exception));
                        plan.State = "Failed";
                        RemoveIncompleteView(plan.ViewId, plan.AlignmentName, plan.ViewName);
                        plan.ViewId = ObjectId.Null;
                    }
                }

                Log("AFTER", "Phase 1", "", "");
            }
            catch (System.Exception exception)
            {
                errors.Add(Failure("Phase 1", "", "", exception));
            }
            }

            // ======================= 5. READ VIEW RANGES AND COLLECT CROSSING PIPES =======================
            Log("BEFORE", "Read committed profile view ranges", "", "");
            foreach (KhProfileViewPlan plan in plans)
            {
                if (plan.ViewId.IsNull)
                    continue;

                Log("BEFORE", "Read committed view range",
                    plan.AlignmentName, plan.ViewName);
                try
                {
                    using (Transaction transaction = db.TransactionManager.StartTransaction())
                    {
                        ProfileView view =
                            (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForRead);
                        plan.Start = view.StationStart;
                        plan.End = view.StationEnd;
                        transaction.Commit();
                    }

                    if (!Finite(plan.Start) || !Finite(plan.End) || plan.End <= plan.Start)
                    {
                        plan.State = "Invalid committed station range";
                        errors.Add(plan.AlignmentName + " | " + plan.ViewName
                            + " | Invalid committed station range");
                        Log("WARNING", "Read committed view range",
                            plan.AlignmentName, plan.ViewName,
                            "Invalid station range; view excluded from pipe assignment.");
                        plan.ViewId = ObjectId.Null;
                        continue;
                    }


                    Log("AFTER", "Read committed view range",
                        plan.AlignmentName, plan.ViewName);
                }
                catch (System.Exception exception)
                {
                    errors.Add(Failure("Read committed view range",
                        plan.AlignmentName, plan.ViewName, exception));
                    plan.State = "Could not read committed station range";
                    plan.ViewId = ObjectId.Null;
                }
            }
            Log("AFTER", "Read committed profile view ranges", "", "");

            if ((setRanges || addCrossingPipes) && !crossingNetworkId.IsNull)
            {
                Log("BEFORE", "Collect crossing pipes by alignment", "", "");
                foreach ((string Name, ObjectId Id) selectedAlignment in selected)
                {
                    System.Collections.Generic.List<KhProfileViewPlan> alignmentPlans =
                        new System.Collections.Generic.List<KhProfileViewPlan>();
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (!plan.ViewId.IsNull && plan.AlignmentId == selectedAlignment.Id)
                            alignmentPlans.Add(plan);
                    }

                    if (alignmentPlans.Count == 0)
                        continue;

                    alignmentPlans.Sort((left, right) =>
                        left.Start.CompareTo(right.Start));
                    foreach (KhProfileViewPlan plan in alignmentPlans)
                        assignedPipesByView[plan.ViewId] =
                            new System.Collections.Generic.List<KhAssignedPipe>();

                    Log("BEFORE", "Collect alignment pipes", selectedAlignment.Name, "");
                    try
                    {
                        using (Transaction transaction =
                            db.TransactionManager.StartTransaction())
                        {
                            Alignment alignment = (Alignment)transaction.GetObject(
                                selectedAlignment.Id, OpenMode.ForRead);
                            CollectAssignedPipes(transaction, alignment,
                                selectedAlignment.Name, alignmentPlans, crossingNetworkId,
                                assignedPipesByView);
                            transaction.Commit();
                        }
                        Log("AFTER", "Collect alignment pipes",
                            selectedAlignment.Name, "");
                    }
                    catch (System.Exception exception)
                    {
                        errors.Add(Failure("Collect alignment pipes",
                            selectedAlignment.Name, "", exception));
                        foreach (KhProfileViewPlan plan in alignmentPlans)
                            assignedPipesByView[plan.ViewId].Clear();
                    }
                }
                Log("AFTER", "Collect crossing pipes by alignment", "", "");
            }

            System.Collections.Generic.Dictionary<ObjectId, KhAlignmentElevationRange>
                rangesByAlignment =
                new System.Collections.Generic.Dictionary<ObjectId, KhAlignmentElevationRange>();

            int totalPipesConsidered = 0;
            int totalGroundSamples = 0;
            KhAssignedPipe globalLowestPipe = null;
            string globalLowestPipeAlignment = "";
            double globalHighestGround = double.NegativeInfinity;
            double globalHighestGroundStation = double.NaN;
            string globalHighestGroundAlignment = "";
            double globalBottom = double.NaN;
            double globalTop = double.NaN;
            bool globalRangeValid = false;
            string globalRangeReason = "";

            // ======================= 6. PHASE 2 - ELEVATION RANGES =======================
            if (setRanges)
            {
                Log("BEFORE", "Compute all alignment elevation ranges", "", "");
                Log("BEFORE", "Global elevation range pass", "", "");
                foreach ((string Name, ObjectId Id) item in selected)
                {
                    System.Collections.Generic.List<KhProfileViewPlan> alignmentPlans =
                        new System.Collections.Generic.List<KhProfileViewPlan>();
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (!plan.ViewId.IsNull && plan.AlignmentId == item.Id)
                            alignmentPlans.Add(plan);
                    }

                    if (alignmentPlans.Count == 0)
                        continue;

                    KhAlignmentElevationRange range = new KhAlignmentElevationRange();
                    rangesByAlignment[item.Id] = range;
                    Log("BEFORE", "Compute alignment elevation range", item.Name, "");

                    foreach (KhProfileViewPlan plan in alignmentPlans)
                    {
                        System.Collections.Generic.List<KhAssignedPipe> assigned;
                        if (!assignedPipesByView.TryGetValue(plan.ViewId, out assigned))
                            continue;

                        foreach (KhAssignedPipe pipe in assigned)
                        {
                            totalPipesConsidered++;
                            if (range.LowestPipe == null
                                || pipe.BottomElevation < range.LowestPipe.BottomElevation)
                                range.LowestPipe = pipe;
                            if (globalLowestPipe == null
                                || pipe.BottomElevation < globalLowestPipe.BottomElevation)
                            {
                                globalLowestPipe = pipe;
                                globalLowestPipeAlignment = item.Name;
                            }
                        }
                    }

                    try
                    {
                        using (Transaction transaction =
                            db.TransactionManager.StartTransaction())
                        {
                            Alignment alignment = (Alignment)transaction.GetObject(
                                item.Id, OpenMode.ForRead);
                            Profile eg = (Profile)transaction.GetObject(
                                alignmentPlans[0].EgProfileId, OpenMode.ForRead);

                            double start = alignment.StartingStation;
                            double end = alignment.EndingStation;
                            double profileStart = eg.StartingStation;
                            double profileEnd = eg.EndingStation;

                            if (Finite(start) && Finite(end) && end >= start)
                            {
                                int steps = (int)System.Math.Floor((end - start) / GroundSampleInterval);
                                for (int sampleIndex = 0;
                                    sampleIndex <= steps + 1; sampleIndex++)
                                {
                                    double station = sampleIndex == steps + 1
                                        ? end : start + sampleIndex * GroundSampleInterval;
                                    if (!Finite(station) || station > end
                                        || (sampleIndex != steps + 1
                                            && sampleIndex > 0 && station == end)
                                        || station < profileStart || station > profileEnd)
                                        continue;

                                    try
                                    {
                                        double elevation = eg.ElevationAt(station);
                                        if (!Finite(elevation))
                                            continue;

                                        range.GroundSamples++;
                                        totalGroundSamples++;
                                        if (elevation > globalHighestGround)
                                        {
                                            globalHighestGround = elevation;
                                            globalHighestGroundStation = station;
                                            globalHighestGroundAlignment = item.Name;
                                        }
                                        if (elevation < range.LowestGround)
                                            range.LowestGround = elevation;
                                        if (elevation > range.HighestGround)
                                        {
                                            range.HighestGround = elevation;
                                            range.HighestGroundStation = station;
                                        }
                                    }
                                    catch (System.Exception exception)
                                    {
                                        Log("WARNING", "Sample alignment EG", item.Name, "",
                                            "station=" + F(station) + " | "
                                            + exception.GetType().Name + ": "
                                            + exception.Message);
                                    }
                                }
                            }
                            else
                            {
                                range.Reason = "NO GROUND DATA: invalid alignment stations.";
                            }

                            transaction.Commit();
                        }

                        if (range.GroundSamples == 0)
                            range.Reason = "NO GROUND DATA.";
                        else
                            range.Reason = "";

                        Log("AFTER", "Compute alignment elevation range", item.Name, "",
                            "ground samples=" + range.GroundSamples
                            + "; highest ground="
                            + (range.GroundSamples == 0
                                ? "N/A" : F(range.HighestGround))
                            + "; highest ground station="
                            + (range.GroundSamples == 0
                                ? "N/A" : F(range.HighestGroundStation))
                            + "; lowest pipe="
                            + (range.LowestPipe == null
                                ? "(none)" : range.LowestPipe.Name));
                    }
                    catch (System.Exception exception)
                    {
                        errors.Add(Failure("Compute alignment elevation range",
                            item.Name, "", exception));
                        range.Reason = "Alignment range calculation failed: "
                            + exception.GetType().Name + ": " + exception.Message;
                        Log("AFTER", "Compute alignment elevation range",
                            item.Name, "", range.Reason);
                    }
                }
                Log("AFTER", "Compute all alignment elevation ranges", "", "");
                Log("INFO", "Global elevation range pass", "", "",
                    "total pipes considered=" + totalPipesConsidered
                    + "; lowest invert="
                    + (globalLowestPipe == null
                        ? "N/A"
                        : F(globalLowestPipe.BottomElevation) + " | pipe="
                            + globalLowestPipe.Name + " | alignment="
                            + globalLowestPipeAlignment)
                    + "; total ground samples=" + totalGroundSamples
                    + "; highest ground="
                    + (totalGroundSamples == 0
                        ? "N/A"
                        : F(globalHighestGround) + " | alignment="
                            + globalHighestGroundAlignment + " | station="
                            + F(globalHighestGroundStation)));

                if (totalGroundSamples == 0)
                    globalRangeReason = "NO GROUND DATA.";
                else if (globalLowestPipe == null)
                    globalRangeReason = "NO ASSIGNED CROSSING PIPES.";
                else
                {
                    globalBottom = System.Math.Floor(
                        globalLowestPipe.BottomElevation - BottomClearance);
                    globalTop = System.Math.Ceiling(globalHighestGround + TopClearance);
                    globalRangeValid = Finite(globalBottom) && Finite(globalTop)
                        && globalBottom < globalTop;
                    if (!globalRangeValid)
                        globalRangeReason =
                            "Global bottom is not below global top, or a value is not finite.";
                }

                Log("INFO", "GLOBAL RANGE: bottom="
                    + (Finite(globalBottom) ? F(globalBottom) : "UNAVAILABLE")
                    + " top=" + (Finite(globalTop) ? F(globalTop) : "UNAVAILABLE"),
                    "", "",
                    "bottom pipe=" + (globalLowestPipe == null
                        ? "N/A" : globalLowestPipe.Name)
                    + "; top alignment="
                    + (totalGroundSamples == 0 ? "N/A" : globalHighestGroundAlignment)
                    + (globalRangeValid ? "" : "; " + globalRangeReason));
                Log("AFTER", "Global elevation range pass", "", "");

                Log("BEFORE", "Phase 2", "", "");
                try
                {
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (plan.ViewId.IsNull)
                            continue;

                        Log("BEFORE", "Phase 2 view", plan.AlignmentName, plan.ViewName);
                        try
                        {
                            KhAlignmentElevationRange range;
                            if (!rangesByAlignment.TryGetValue(
                                plan.AlignmentId, out range))
                                range = new KhAlignmentElevationRange();

                            double lowestGround = range.LowestGround;
                            double highestGround = range.HighestGround;
                            int groundSamples = range.GroundSamples;
                            string groundSource = "EG PROFILE";

                            System.Collections.Generic.List<KhAssignedPipe> assigned;
                            if (!assignedPipesByView.TryGetValue(plan.ViewId, out assigned))
                                assigned = new System.Collections.Generic.List<KhAssignedPipe>();

                            KhAssignedPipe lowestPipe = globalLowestPipe;
                            double bottom = globalBottom;
                            double top = globalTop;
                            bool applyRange = globalRangeValid;

                            if (applyRange)
                            {
                                Log("BEFORE", "Set elevation range",
                                    plan.AlignmentName, plan.ViewName,
                                    "top=" + F(top) + "; bottom=" + F(bottom));
                                using (Transaction transaction =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)transaction.GetObject(
                                        plan.ViewId, OpenMode.ForWrite);
                                    double currentMin = view.ElevationMin;
                                    double currentMax = view.ElevationMax;
                                    Log("INFO", "Current elevation range",
                                        plan.AlignmentName, plan.ViewName,
                                        "min=" + F(currentMin) + "; max=" + F(currentMax));
                                    view.ElevationRangeMode =
                                        ElevationRangeType.UserSpecified;
                                    if (bottom >= currentMax)
                                    {
                                        view.ElevationMax = top;
                                        view.ElevationMin = bottom;
                                    }
                                    else
                                    {
                                        view.ElevationMin = bottom;
                                        view.ElevationMax = top;
                                    }
                                    transaction.Commit();
                                }

                                plan.Bottom = bottom;
                                plan.Top = top;
                                plan.Rule = globalLowestPipe.Name + " on "
                                    + globalLowestPipeAlignment + " at station "
                                    + F(globalLowestPipe.Station);
                                plan.State = "Created; recommended range";
                                Log("AFTER", "Set elevation range",
                                    plan.AlignmentName, plan.ViewName);
                            }
                            else
                            {
                                Log("BEFORE", "Keep automatic elevation range",
                                    plan.AlignmentName, plan.ViewName, globalRangeReason);
                                using (Transaction transaction =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)transaction.GetObject(
                                        plan.ViewId, OpenMode.ForWrite);
                                    view.ElevationRangeMode = ElevationRangeType.Automatic;
                                    transaction.Commit();
                                }

                                plan.Bottom = null;
                                plan.Top = null;
                                plan.Rule = "automatic";
                                plan.State = "Created; automatic elevation range";
                                Log("AFTER", "Keep automatic elevation range",
                                    plan.AlignmentName, plan.ViewName);
                            }

                            double readBackBottom = double.NaN;
                            double readBackTop = double.NaN;
                            ElevationRangeType readBackMode = ElevationRangeType.Automatic;
                            bool readBackSucceeded = false;

                            Log("BEFORE", "Read back elevation range",
                                plan.AlignmentName, plan.ViewName);
                            try
                            {
                                using (Transaction transaction =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)transaction.GetObject(
                                        plan.ViewId, OpenMode.ForRead);
                                    readBackMode = view.ElevationRangeMode;
                                    readBackBottom = view.ElevationMin;
                                    readBackTop = view.ElevationMax;
                                    transaction.Commit();
                                }
                                readBackSucceeded = true;
                                Log("AFTER", "Read back elevation range",
                                    plan.AlignmentName, plan.ViewName,
                                    "mode=" + readBackMode
                                    + "; bottom=" + F(readBackBottom)
                                    + "; top=" + F(readBackTop));
                            }
                            catch (System.Exception exception)
                            {
                                errors.Add(Failure("Read back elevation range",
                                    plan.AlignmentName, plan.ViewName, exception));
                            }

                            bool rangeMatches = applyRange && readBackSucceeded
                                && readBackMode == ElevationRangeType.UserSpecified
                                && Finite(readBackBottom) && Finite(readBackTop)
                                && System.Math.Abs(readBackBottom - bottom) <= 0.01
                                && System.Math.Abs(readBackTop - top) <= 0.01;

                            if (applyRange && !rangeMatches)
                            {
                                Log("WARNING", "RANGE NOT APPLIED",
                                    plan.AlignmentName, plan.ViewName,
                                    "intended bottom/top=" + F(bottom) + "/" + F(top)
                                    + "; actual mode="
                                    + (readBackSucceeded ? readBackMode.ToString() : "UNREADABLE")
                                    + "; actual bottom/top="
                                    + (readBackSucceeded ? F(readBackBottom) : "UNREADABLE")
                                    + "/"
                                    + (readBackSucceeded ? F(readBackTop) : "UNREADABLE")
                                    + "; retrying once");

                                try
                                {
                                    Log("BEFORE", "Reset range to Automatic",
                                        plan.AlignmentName, plan.ViewName);
                                    using (Transaction transaction =
                                        db.TransactionManager.StartTransaction())
                                    {
                                        ProfileView view = (ProfileView)transaction.GetObject(
                                            plan.ViewId, OpenMode.ForWrite);
                                        view.ElevationRangeMode = ElevationRangeType.Automatic;
                                        transaction.Commit();
                                    }
                                    Log("AFTER", "Reset range to Automatic",
                                        plan.AlignmentName, plan.ViewName);

                                    Log("BEFORE", "Reapply global range",
                                        plan.AlignmentName, plan.ViewName,
                                        "bottom=" + F(bottom) + "; top=" + F(top));
                                    using (Transaction transaction =
                                        db.TransactionManager.StartTransaction())
                                    {
                                        ProfileView view = (ProfileView)transaction.GetObject(
                                            plan.ViewId, OpenMode.ForWrite);
                                        double currentMax = view.ElevationMax;
                                        view.ElevationRangeMode =
                                            ElevationRangeType.UserSpecified;
                                        if (bottom >= currentMax)
                                        {
                                            view.ElevationMax = top;
                                            view.ElevationMin = bottom;
                                        }
                                        else
                                        {
                                            view.ElevationMin = bottom;
                                            view.ElevationMax = top;
                                        }
                                        transaction.Commit();
                                    }
                                    Log("AFTER", "Reapply global range",
                                        plan.AlignmentName, plan.ViewName);
                                }
                                catch (System.Exception exception)
                                {
                                    errors.Add(Failure("Retry global elevation range",
                                        plan.AlignmentName, plan.ViewName, exception));
                                }

                                readBackSucceeded = false;
                                readBackBottom = double.NaN;
                                readBackTop = double.NaN;
                                Log("BEFORE", "Read back retried range",
                                    plan.AlignmentName, plan.ViewName);
                                try
                                {
                                    using (Transaction transaction =
                                        db.TransactionManager.StartTransaction())
                                    {
                                        ProfileView view = (ProfileView)transaction.GetObject(
                                            plan.ViewId, OpenMode.ForRead);
                                        readBackMode = view.ElevationRangeMode;
                                        readBackBottom = view.ElevationMin;
                                        readBackTop = view.ElevationMax;
                                        transaction.Commit();
                                    }
                                    readBackSucceeded = true;
                                    Log("AFTER", "Read back retried range",
                                        plan.AlignmentName, plan.ViewName,
                                        "mode=" + readBackMode
                                        + "; bottom=" + F(readBackBottom)
                                        + "; top=" + F(readBackTop));
                                }
                                catch (System.Exception exception)
                                {
                                    errors.Add(Failure("Read back retried range",
                                        plan.AlignmentName, plan.ViewName, exception));
                                }

                                rangeMatches = readBackSucceeded
                                    && readBackMode == ElevationRangeType.UserSpecified
                                    && Finite(readBackBottom) && Finite(readBackTop)
                                    && System.Math.Abs(readBackBottom - bottom) <= 0.01
                                    && System.Math.Abs(readBackTop - top) <= 0.01;

                                if (rangeMatches)
                                {
                                    plan.RangeConfirmation = "RANGE FORCED";
                                    Log("INFO", "RANGE FORCED",
                                        plan.AlignmentName, plan.ViewName,
                                        "bottom=" + F(readBackBottom)
                                        + "; top=" + F(readBackTop));
                                }
                                else
                                {
                                    plan.RangeConfirmation = "RANGE REJECTED";
                                    plan.State = "Created; RANGE REJECTED";
                                    plan.Bottom = readBackSucceeded && Finite(readBackBottom)
                                        ? (double?)readBackBottom : null;
                                    plan.Top = readBackSucceeded && Finite(readBackTop)
                                        ? (double?)readBackTop : null;
                                    Log("WARNING", "RANGE REJECTED",
                                        plan.AlignmentName, plan.ViewName,
                                        "intended bottom/top=" + F(bottom) + "/" + F(top)
                                        + "; actual mode="
                                        + (readBackSucceeded
                                            ? readBackMode.ToString() : "UNREADABLE")
                                        + "; actual bottom/top="
                                        + (readBackSucceeded
                                            ? F(readBackBottom) : "UNREADABLE")
                                        + "/"
                                        + (readBackSucceeded
                                            ? F(readBackTop) : "UNREADABLE"));
                                }
                            }
                            else
                            {
                                plan.RangeConfirmation = applyRange
                                    ? "confirmed"
                                    : readBackSucceeded
                                        && readBackMode == ElevationRangeType.Automatic
                                        ? "automatic confirmed"
                                        : "automatic not confirmed";
                            }

                            if (readBackSucceeded)
                            {
                                plan.ReadBackBottom = readBackBottom;
                                plan.ReadBackTop = readBackTop;
                            }

                            Log("INFO",
                                "VIEW " + plan.ViewName
                                + " | stations " + F(plan.Start) + "–" + F(plan.End)
                                + " | crossings found " + assigned.Count
                                + " | lowest pipe "
                                + (lowestPipe == null ? "(none)" : lowestPipe.Name)
                                + " at "
                                + (lowestPipe == null
                                    ? "N/A" : F(lowestPipe.BottomElevation))
                                + " | max ground "
                                + (groundSamples == 0 ? "N/A" : F(highestGround))
                                + " | applied bottom "
                                + (applyRange ? F(bottom) : "automatic")
                                + " | applied top "
                                + (applyRange ? F(top) : "automatic"),
                                plan.AlignmentName, plan.ViewName,
                                applyRange ? "" : globalRangeReason);

                            ed.WriteMessage(
                                "\n" + plan.ViewName
                                + " | ground samples " + groundSamples
                                + " (" + groundSource + ")"
                                + " | min/max ground "
                                + (groundSamples == 0 ? "N/A" : F(lowestGround))
                                + "/" + (groundSamples == 0 ? "N/A" : F(highestGround))
                                + " | crossings " + assigned.Count
                                + " | lowest pipe bottom "
                                + (lowestPipe == null
                                    ? "N/A" : F(lowestPipe.BottomElevation))
                                + " | set bottom/top "
                                + (applyRange ? F(bottom) + "/" + F(top) : "automatic")
                                + " | read back "
                                + (readBackSucceeded
                                    ? F(readBackBottom) + "/" + F(readBackTop)
                                    : "UNREADABLE/UNREADABLE"));

                            Log("AFTER", "Phase 2 view", plan.AlignmentName, plan.ViewName);
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Phase 2 view",
                                plan.AlignmentName, plan.ViewName, exception));
                            plan.State = "Created; elevation-range update failed";
                            Log("AFTER", "Phase 2 view", plan.AlignmentName,
                                plan.ViewName, "failed");
                        }
                    }

                    Log("AFTER", "Phase 2", "", "");
                }
                catch (System.Exception exception)
                {
                    errors.Add(Failure("Phase 2", "", "", exception));
                }
            }

            // ======================= 7. PHASE 3 - ADD CROSSING PIPES =======================
            if (addCrossingPipes)
            {
                Log("BEFORE", "Phase 3", "", "");
                try
                {
                    Log("PHASE 3 START", "Phase 3", "", "");
                    int totalAssigned = 0;
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (plan.ViewId.IsNull)
                            continue;

                        System.Collections.Generic.List<KhAssignedPipe> viewPipes;
                        int count = assignedPipesByView.TryGetValue(
                            plan.ViewId, out viewPipes) ? viewPipes.Count : 0;
                        totalAssigned += count;
                        Log("INFO", "Phase 3 assigned pipes",
                            plan.AlignmentName, plan.ViewName,
                            "assigned=" + count);
                    }

                    if (totalAssigned == 0)
                        Log("WARNING", "NO PIPES ASSIGNED - NOTHING TO ADD.", "", "");

                    int viewsAttempted = 0;
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (plan.ViewId.IsNull)
                            continue;
                        if (testMode && viewsAttempted >= 1)
                            break;
                        viewsAttempted++;

                        Log("BEFORE", "Phase 3 view",
                            plan.AlignmentName, plan.ViewName);
                        try
                        {
                            if (crossingNetworkId.IsNull)
                            {
                                plan.PipesSkipped.Add("No crossing pipe network");
                                Log("WARNING", "Phase 3 view",
                                    plan.AlignmentName, plan.ViewName,
                                    "No crossing pipe network; nothing added.");
                                Log("AFTER", "Phase 3 view",
                                    plan.AlignmentName, plan.ViewName);
                                continue;
                            }

                            System.Collections.Generic.List<KhAssignedPipe> assigned;
                            if (!assignedPipesByView.TryGetValue(
                                plan.ViewId, out assigned))
                                assigned = new System.Collections.Generic.List<KhAssignedPipe>();

                            System.Collections.Generic.List<KhAssignedPipe> fixedPipes =
                                new System.Collections.Generic.List<KhAssignedPipe>(assigned);
                            int testPipesAttempted = 0;
                            foreach (KhAssignedPipe crossing in fixedPipes)
                            {
                                if (testMode && testPipesAttempted >= 1)
                                    break;
                                testPipesAttempted++;

                                Log("BEFORE", "ADDING " + crossing.Name
                                    + " TO " + plan.ViewName,
                                    plan.AlignmentName, plan.ViewName);
                                try
                                {
                                    bool alreadyDrawn = false;
                                    try
                                    {
                                        using (Transaction transaction =
                                            db.TransactionManager.StartTransaction())
                                        {
                                            Pipe pipe = (Pipe)transaction.GetObject(
                                                crossing.Id, OpenMode.ForRead);
                                            foreach (ObjectId displayedViewId
                                                in pipe.GetProfileViewsDisplayingMe())
                                            {
                                                if (displayedViewId == plan.ViewId)
                                                {
                                                    alreadyDrawn = true;
                                                    break;
                                                }
                                            }
                                            transaction.Commit();
                                        }
                                    }
                                    catch (System.Exception exception)
                                    {
                                        Log("WARNING", "Check existing pipe display",
                                            plan.AlignmentName, plan.ViewName,
                                            crossing.Name + " | "
                                            + exception.GetType().Name + ": "
                                            + exception.Message);
                                    }

                                    if (alreadyDrawn)
                                    {
                                        plan.PipesSkipped.Add(
                                            crossing.Name + ": already drawn");
                                        Log("AFTER", "SKIPPED ALREADY DRAWN",
                                            plan.AlignmentName, plan.ViewName,
                                            crossing.Name);
                                        continue;
                                    }

                                    System.Exception attemptAError = null;
                                    try
                                    {
                                        using (Transaction transaction =
                                            db.TransactionManager.StartTransaction())
                                        {
                                            Pipe pipe = (Pipe)transaction.GetObject(
                                                crossing.Id, OpenMode.ForWrite);
                                            Log("BEFORE", "Attempt A AddToProfileView",
                                                plan.AlignmentName, plan.ViewName,
                                                "ADDING " + crossing.Name);
                                            pipe.AddToProfileView(plan.ViewId);
                                            transaction.Commit();
                                        }
                                        plan.PipesAdded.Add(crossing.Name);
                                        Log("AFTER", "ADDED",
                                            plan.AlignmentName, plan.ViewName,
                                            crossing.Name + " | attempt A (ForWrite)");
                                        continue;
                                    }
                                    catch (System.Exception exception)
                                    {
                                        attemptAError = exception;
                                        Log("WARNING", "Attempt A failed",
                                            plan.AlignmentName, plan.ViewName,
                                            crossing.Name + " | "
                                            + exception.GetType().Name + ": "
                                            + exception.Message);
                                    }

                                    try
                                    {
                                        using (Transaction transaction =
                                            db.TransactionManager.StartTransaction())
                                        {
                                            Pipe pipe = (Pipe)transaction.GetObject(
                                                crossing.Id, OpenMode.ForRead);
                                            Log("BEFORE", "Attempt B AddToProfileView",
                                                plan.AlignmentName, plan.ViewName,
                                                "ADDING " + crossing.Name);
                                            pipe.AddToProfileView(plan.ViewId);
                                            transaction.Commit();
                                        }
                                        plan.PipesAdded.Add(crossing.Name);
                                        Log("AFTER", "ADDED",
                                            plan.AlignmentName, plan.ViewName,
                                            crossing.Name + " | attempt B (ForRead)");
                                    }
                                    catch (System.Exception attemptBError)
                                    {
                                        string detail = crossing.Name
                                            + " | attempt A: "
                                            + attemptAError.GetType().Name + ": "
                                            + attemptAError.Message
                                            + " | attempt B: "
                                            + attemptBError.GetType().Name + ": "
                                            + attemptBError.Message;
                                        plan.PipesSkipped.Add(
                                            crossing.Name + ": DATA REF - ADD MANUALLY; "
                                            + detail);
                                        Log("AFTER", "DATA REF - ADD MANUALLY",
                                            plan.AlignmentName, plan.ViewName, detail);
                                    }
                                }
                                catch (System.Exception exception)
                                {
                                    string detail = exception.GetType().Name
                                        + ": " + exception.Message;
                                    plan.PipesSkipped.Add(
                                        crossing.Name + ": " + detail);
                                    errors.Add(Failure(
                                        "Add crossing pipe " + crossing.Name,
                                        plan.AlignmentName, plan.ViewName, exception));
                                    Log("AFTER", "SKIPPED",
                                        plan.AlignmentName, plan.ViewName,
                                        crossing.Name + " | " + detail);
                                }
                            }
                            if (testMode)
                                Log("AFTER", "TEST MODE - PHASE 3 STOPPED",
                                    plan.AlignmentName, plan.ViewName,
                                    "assigned pipes attempted=" + testPipesAttempted);

                            Log("AFTER", "Phase 3 view",
                                plan.AlignmentName, plan.ViewName,
                                "added=" + plan.PipesAdded.Count
                                + "; skipped=" + plan.PipesSkipped.Count);
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Phase 3 view",
                                plan.AlignmentName, plan.ViewName, exception));
                        }
                    }

                    Log("AFTER", "Phase 3", "", "");
                }
                catch (System.Exception exception)
                {
                    errors.Add(Failure("Phase 3", "", "", exception));
                }
            }

            // ======================= 8. LAYOUT, ZOOM AND HEIGHT CHECK =======================
            Log("BEFORE", "Final layout from committed extents", "", "");
            try
            {
                string layoutAlignment = "";
                double previousRowBottom = double.NaN;
                double rowTop = double.NaN;
                double rowBottom = double.NaN;
                double previousRight = double.NaN;
                double gapAbove = double.NaN;
                bool hasInsertionAnchor = !updateOnly;

                if (updateOnly)
                {
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (plan.ViewId.IsNull)
                            continue;

                        try
                        {
                            using (Transaction transaction =
                                db.TransactionManager.StartTransaction())
                            {
                                ProfileView view = (ProfileView)transaction.GetObject(
                                    plan.ViewId, OpenMode.ForRead);
                                Extents3d extents = view.GeometricExtents;
                                firstInsertion = new Point3d(
                                    extents.MinPoint.X, extents.MaxPoint.Y, firstInsertion.Z);
                                transaction.Commit();
                            }
                            hasInsertionAnchor = true;
                            break;
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Read update layout anchor",
                                plan.AlignmentName, plan.ViewName, exception));
                        }
                    }

                    if (!hasInsertionAnchor)
                        Log("WARNING", "Final layout from committed extents", "", "",
                            "No existing view extents available for the insertion anchor.");
                }

                foreach (KhProfileViewPlan plan in plans)
                {
                    if (!hasInsertionAnchor)
                        break;
                    if (plan.ViewId.IsNull)
                        continue;

                    if (!string.Equals(layoutAlignment, plan.AlignmentName,
                        System.StringComparison.OrdinalIgnoreCase))
                    {
                        if (layoutAlignment.Length != 0)
                            Log("INFO", "ROW " + layoutAlignment,
                                layoutAlignment, "",
                                "top Y " + F(rowTop)
                                + " | bottom Y "
                                + (Finite(rowBottom) ? F(rowBottom) : "N/A")
                                + " | gap above "
                                + (Finite(gapAbove) ? F(gapAbove) : "N/A"));

                        layoutAlignment = plan.AlignmentName;
                        rowTop = double.IsNaN(previousRowBottom)
                            ? firstInsertion.Y : previousRowBottom - RowGap;
                        gapAbove = double.IsNaN(previousRowBottom)
                            ? double.NaN : previousRowBottom - rowTop;
                        rowBottom = double.NaN;
                        previousRight = double.NaN;
                    }

                    Log("BEFORE", "Reposition after elevation range",
                        plan.AlignmentName, plan.ViewName);
                    try
                    {
                        using (Transaction transaction = db.TransactionManager.StartTransaction())
                        {
                            ProfileView view =
                                (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForWrite);
                            Extents3d extents = view.GeometricExtents;
                            double desiredLeft = double.IsNaN(previousRight)
                                ? firstInsertion.X : previousRight + ViewGap;
                            double dx = desiredLeft - extents.MinPoint.X;
                            double dy = rowTop - extents.MaxPoint.Y;

                            if (System.Math.Abs(dx) > 0.000001
                                || System.Math.Abs(dy) > 0.000001)
                                view.TransformBy(
                                    Matrix3d.Displacement(new Vector3d(dx, dy, 0)));

                            transaction.Commit();
                        }

                        using (Transaction transaction = db.TransactionManager.StartTransaction())
                        {
                            ProfileView view =
                                (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForRead);
                            Extents3d extents = view.GeometricExtents;
                            previousRight = extents.MaxPoint.X;
                            rowBottom = double.IsNaN(rowBottom)
                                ? extents.MinPoint.Y
                                : System.Math.Min(rowBottom, extents.MinPoint.Y);
                            previousRowBottom = rowBottom;
                            transaction.Commit();
                        }

                        Log("AFTER", "Reposition after elevation range",
                            plan.AlignmentName, plan.ViewName);
                    }
                    catch (System.Exception exception)
                    {
                        errors.Add(Failure("Reposition after elevation range",
                            plan.AlignmentName, plan.ViewName, exception));
                    }
                }

                if (layoutAlignment.Length != 0)
                    Log("INFO", "ROW " + layoutAlignment,
                        layoutAlignment, "",
                        "top Y " + F(rowTop)
                        + " | bottom Y "
                        + (Finite(rowBottom) ? F(rowBottom) : "N/A")
                        + " | gap above "
                        + (Finite(gapAbove) ? F(gapAbove) : "N/A"));

                Log("AFTER", "Final layout from committed extents", "", "");
            }
            catch (System.Exception exception)
            {
                errors.Add(Failure("Final layout from committed extents", "", "", exception));
            }

            if (!updateOnly)
            {
            Log("BEFORE", "Zoom to created views", "", "");
            try
            {
                double minimumX = double.PositiveInfinity;
                double minimumY = double.PositiveInfinity;
                double maximumX = double.NegativeInfinity;
                double maximumY = double.NegativeInfinity;

                using (Transaction transaction = db.TransactionManager.StartTransaction())
                {
                    foreach (KhProfileViewPlan plan in plans)
                    {
                        if (plan.ViewId.IsNull)
                            continue;

                        try
                        {
                            ProfileView view =
                                (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForRead);
                            Extents3d extents = view.GeometricExtents;
                            minimumX = System.Math.Min(minimumX, extents.MinPoint.X);
                            minimumY = System.Math.Min(minimumY, extents.MinPoint.Y);
                            maximumX = System.Math.Max(maximumX, extents.MaxPoint.X);
                            maximumY = System.Math.Max(maximumY, extents.MaxPoint.Y);
                        }
                        catch (System.Exception exception)
                        {
                            errors.Add(Failure("Read zoom extents",
                                plan.AlignmentName, plan.ViewName, exception));
                        }
                    }
                    transaction.Commit();
                }

                if (Finite(minimumX) && Finite(minimumY)
                    && Finite(maximumX) && Finite(maximumY))
                {
                    using (ViewTableRecord currentView = ed.GetCurrentView())
                    {
                        Matrix3d dcsToWcs =
                            Matrix3d.PlaneToWorld(currentView.ViewDirection);
                        dcsToWcs =
                            Matrix3d.Displacement(currentView.Target - Point3d.Origin)
                            * dcsToWcs;
                        dcsToWcs =
                            Matrix3d.Rotation(-currentView.ViewTwist,
                                currentView.ViewDirection, currentView.Target)
                            * dcsToWcs;

                        Extents3d displayExtents = new Extents3d(
                            new Point3d(minimumX, minimumY, 0),
                            new Point3d(maximumX, maximumY, 0));
                        displayExtents.TransformBy(dcsToWcs.Inverse());

                        double width = System.Math.Max(
                            1.0, displayExtents.MaxPoint.X - displayExtents.MinPoint.X) * 1.10;
                        double height = System.Math.Max(
                            1.0, displayExtents.MaxPoint.Y - displayExtents.MinPoint.Y) * 1.10;
                        double aspect = currentView.Width / currentView.Height;

                        if (Finite(aspect) && aspect > 0)
                        {
                            if (width / height < aspect)
                                width = height * aspect;
                            else
                                height = width / aspect;
                        }

                        currentView.CenterPoint = new Point2d(
                            (displayExtents.MinPoint.X + displayExtents.MaxPoint.X) / 2.0,
                            (displayExtents.MinPoint.Y + displayExtents.MaxPoint.Y) / 2.0);
                        currentView.Width = width;
                        currentView.Height = height;
                        ed.SetCurrentView(currentView);
                    }
                }

                Log("AFTER", "Zoom to created views", "", "");
            }
            catch (System.Exception exception)
            {
                errors.Add(Failure("Zoom to created views", "", "", exception));
            }
            }

            Log("BEFORE", "Final profile view height verification", "", "");
            System.Text.StringBuilder heightTable = new System.Text.StringBuilder();
            heightTable.AppendLine("View | ElevationMin | ElevationMax | Height");
            System.Collections.Generic.List<(string Name, double Height)> measuredHeights =
                new System.Collections.Generic.List<(string Name, double Height)>();

            foreach (KhProfileViewPlan plan in plans)
            {
                if (plan.ViewId.IsNull)
                    continue;

                try
                {
                    double minimum;
                    double maximum;
                    using (Transaction transaction =
                        db.TransactionManager.StartTransaction())
                    {
                        ProfileView view = (ProfileView)transaction.GetObject(
                            plan.ViewId, OpenMode.ForRead);
                        minimum = view.ElevationMin;
                        maximum = view.ElevationMax;
                        transaction.Commit();
                    }

                    double height = maximum - minimum;
                    heightTable.Append(plan.ViewName).Append(" | ")
                        .Append(F(minimum)).Append(" | ")
                        .Append(F(maximum)).Append(" | ")
                        .AppendLine(F(height));
                    measuredHeights.Add((plan.ViewName, height));
                }
                catch (System.Exception exception)
                {
                    errors.Add(Failure("Final profile view height verification",
                        plan.AlignmentName, plan.ViewName, exception));
                    heightTable.Append(plan.ViewName)
                        .AppendLine(" | UNREADABLE | UNREADABLE | UNREADABLE");
                }
            }

            Log("INFO", "Final profile view height table", "", "",
                heightTable.ToString().TrimEnd());

            if (measuredHeights.Count > 1)
            {
                double minimumHeight = double.PositiveInfinity;
                double maximumHeight = double.NegativeInfinity;
                foreach ((string Name, double Height) measurement in measuredHeights)
                {
                    if (Finite(measurement.Height))
                    {
                        minimumHeight = System.Math.Min(
                            minimumHeight, measurement.Height);
                        maximumHeight = System.Math.Max(
                            maximumHeight, measurement.Height);
                    }
                }

                if (Finite(minimumHeight) && Finite(maximumHeight)
                    && maximumHeight - minimumHeight > 0.01)
                {
                    System.Collections.Generic.List<string> offendingViews =
                        new System.Collections.Generic.List<string>();
                    foreach ((string Name, double Height) measurement in measuredHeights)
                    {
                        if (!Finite(measurement.Height)
                            || measurement.Height - minimumHeight > 0.01)
                            offendingViews.Add(measurement.Name
                                + " (" + F(measurement.Height) + " ft)");
                    }
                    Log("WARNING", "HEIGHTS NOT UNIFORM", "", "",
                        string.Join(", ", offendingViews));
                }
            }
            Log("AFTER", "Final profile view height verification", "", "");

            System.Collections.Generic.Dictionary<ObjectId, (double Top, double Bottom)> rowExtents =
                new System.Collections.Generic.Dictionary<ObjectId, (double Top, double Bottom)>();
            using (Transaction transaction = db.TransactionManager.StartTransaction())
            {
                foreach (KhProfileViewPlan plan in plans)
                {
                    if (plan.ViewId.IsNull)
                        continue;

                    try
                    {
                        ProfileView view =
                            (ProfileView)transaction.GetObject(plan.ViewId, OpenMode.ForRead);
                        Extents3d extents = view.GeometricExtents;
                        (double Top, double Bottom) row;
                        if (rowExtents.TryGetValue(plan.AlignmentId, out row))
                        {
                            rowExtents[plan.AlignmentId] = (
                                System.Math.Max(row.Top, extents.MaxPoint.Y),
                                System.Math.Min(row.Bottom, extents.MinPoint.Y));
                        }
                        else
                        {
                            rowExtents[plan.AlignmentId] = (
                                extents.MaxPoint.Y, extents.MinPoint.Y);
                        }
                    }
                    catch (System.Exception exception)
                    {
                        errors.Add(Failure("Read row extents for report",
                            plan.AlignmentName, plan.ViewName, exception));
                    }
                }
                transaction.Commit();
            }

            // ======================= 9. REPORT =======================
            System.Text.StringBuilder report = new System.Text.StringBuilder();
            report.AppendLine(
                "COMPLIANCE NOTES: This runs as the registered EGPROFILEVIEWS command (the document is locked "
                + "while a modal command runs). EG elevations are sampled every " + GroundSampleInterval + " feet; "
                + "crossing pipes are matched by alignment name and located by midpoint.");
            report.AppendLine(
                "Profile number | Alignment | Start station | End station | Length (ft) "
                + "| Bottom elevation | Top elevation | Bottom rule | View | Status");

            string reportedAlignment = "";
            double? previousReportedRowBottom = null;
            foreach (KhProfileViewPlan plan in plans)
            {
                if (plan.ViewId.IsNull)
                    continue;

                if (!string.Equals(reportedAlignment, plan.AlignmentName,
                    System.StringComparison.OrdinalIgnoreCase))
                {
                    (double Top, double Bottom) row;
                    bool hasRow = rowExtents.TryGetValue(plan.AlignmentId, out row);
                    KhAlignmentElevationRange alignmentRange;
                    bool hasRange = rangesByAlignment.TryGetValue(
                        plan.AlignmentId, out alignmentRange);
                    report.Append("Alignment: ").Append(plan.AlignmentName)
                        .Append(" | highest ground: ")
                        .Append(hasRange && alignmentRange.GroundSamples > 0
                            ? F(alignmentRange.HighestGround) : "N/A")
                        .Append(" at station ")
                        .Append(hasRange && alignmentRange.GroundSamples > 0
                            ? F(alignmentRange.HighestGroundStation) : "N/A")
                        .Append(" | lowest pipe invert: ")
                        .Append(hasRange && alignmentRange.LowestPipe != null
                            ? F(alignmentRange.LowestPipe.BottomElevation)
                            + " (" + alignmentRange.LowestPipe.Name
                            + " at station " + F(alignmentRange.LowestPipe.Station) + ")"
                            : "N/A (no assigned crossing pipes)")
                        .Append(" | applied top/bottom: ")
                        .Append(!setRanges ? "not requested"
                            : globalRangeValid
                                ? F(globalTop) + "/" + F(globalBottom)
                                : "automatic (" + globalRangeReason + ")")
                        .Append(" | row top Y: ")
                        .Append(hasRow ? F(row.Top) : "unavailable")
                        .Append(" | row bottom Y: ")
                        .Append(hasRow ? F(row.Bottom) : "unavailable")
                        .Append(" | gap below previous row (ft): ")
                        .AppendLine(hasRow && previousReportedRowBottom.HasValue
                            ? F(previousReportedRowBottom.Value - row.Top) : "N/A");
                    reportedAlignment = plan.AlignmentName;
                    previousReportedRowBottom = hasRow ? (double?)row.Bottom : null;
                }

                report.Append(plan.Number).Append(" | ")
                    .Append(plan.AlignmentName).Append(" | ")
                    .Append(F(plan.Start)).Append(" | ")
                    .Append(F(plan.End)).Append(" | ")
                    .Append(F(plan.End - plan.Start)).Append(" | ")
                    .Append(plan.Bottom.HasValue
                        ? F(plan.Bottom.Value) : "automatic").Append(" | ")
                    .Append(plan.Top.HasValue
                        ? F(plan.Top.Value) : "automatic").Append(" | ")
                    .Append(plan.Rule).Append(" | ")
                    .Append(plan.ViewName).Append(" | ")
                    .Append(plan.State)
                    .Append(" | range confirmation: ")
                    .Append(plan.RangeConfirmation)
                    .Append(" | read-back bottom/top: ")
                    .Append(plan.ReadBackBottom.HasValue
                        ? F(plan.ReadBackBottom.Value) : "N/A")
                    .Append("/")
                    .AppendLine(plan.ReadBackTop.HasValue
                        ? F(plan.ReadBackTop.Value) : "N/A");

                if (addCrossingPipes)
                {
                    report.Append("  Pipes added: ")
                        .AppendLine(plan.PipesAdded.Count == 0
                            ? "(none)" : string.Join(", ", plan.PipesAdded));
                    report.Append("  Pipes skipped: ")
                        .AppendLine(plan.PipesSkipped.Count == 0
                            ? "(none)" : string.Join(", ", plan.PipesSkipped));
                }
            }

            foreach (string item in skipped)
                report.AppendLine("Skipped: " + item);

            foreach (KhProfileViewPlan plan in plans)
            {
                if (plan.ViewId.IsNull && plan.State == "Failed")
                    report.AppendLine("Failed: " + plan.AlignmentName
                        + " | " + plan.ViewName + " (see crash log)");
            }

            foreach (string error in errors)
                report.AppendLine("Error: " + error);

            report.AppendLine("Crash log: " + logPath);
            Log("AFTER", "Final report", "", "", "entries=" + plans.Count);
            return $"{report.ToString()}";
        }
    }

    // ======================= HELPER CLASSES (from the script) =======================
    internal sealed class KhProfileViewPlan
    {
        public ObjectId AlignmentId;
        public ObjectId EgProfileId;
        public ObjectId ViewId;
        public string AlignmentName = "";
        public string ViewName = "";
        public string Rule = "automatic";
        public string State = "Pending";
        public int Number;
        public double Start;
        public double End;
        public double? Bottom;
        public double? Top;
        public double? ReadBackBottom;
        public double? ReadBackTop;
        public string RangeConfirmation = "not checked";
        public System.Collections.Generic.List<string> PipesAdded =
            new System.Collections.Generic.List<string>();
        public System.Collections.Generic.List<string> PipesSkipped =
            new System.Collections.Generic.List<string>();
    }

    internal sealed class KhAssignedPipe
    {
        public ObjectId Id;
        public string Name = "";
        public double Station;
        public double Offset;
        public double BottomElevation;
    }

    internal sealed class KhAlignmentElevationRange
    {
        public int GroundSamples;
        public double LowestGround = double.PositiveInfinity;
        public double HighestGround = double.NegativeInfinity;
        public double HighestGroundStation = double.NaN;
        public KhAssignedPipe LowestPipe;
        public string Reason = "NO GROUND DATA.";
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO EGPROFILEVIEWS  (shown in the EGPROFILEVIEWSSETTINGS window)
    // =====================================================================
    public class EgProfileViewsSettings : KhaSettingsBase<EgProfileViewsSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "EGPROFILEVIEWS";
        [JsonIgnore] public override string FileKey => "EgProfileViews";
        [JsonIgnore] public override string WindowTitle => "EG Profile Views Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 720;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "1. Styles and Names", "6. Source Drawing and Log" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = Test mode, Set ranges, Add pipes, the crossing network and the first profile number use the defaults in this window without asking (Build/Update, the source-drawing check, the alignment picks and the insertion point are always asked)."
                : null;

        // ---------- Styles and names ----------
        [Category("1. Styles and Names"), DisplayName("View Style"), Description("Profile view style. Must exist in the drawing, or the command stops and lists the available styles.")]
        public string ViewStyleName { get; set; } = "_C-NoSplit-kha";

        [Category("1. Styles and Names"), DisplayName("Band Set"), Description("Profile view band set. Must exist in the drawing, or the command stops and lists the available band sets.")]
        public string BandSetName { get; set; } = "_G-StationElev-kha";

        [Category("1. Styles and Names"), DisplayName("EG Profile Suffix"), Description("EG profile name = alignment name + this (made by EGPROFILES). Alignments without it are skipped.")]
        public string EgProfileSuffix { get; set; } = "-EG";

        [Category("1. Styles and Names"), DisplayName("View Name Prefix"), Description("View name = prefix + number + \" - \" + alignment name, e.g. PROFILE 3 - ALIGNMENT 1.")]
        public string ViewNamePrefix { get; set; } = "PROFILE ";

        // ---------- Crossing pipes ----------
        [Category("2. Crossing Pipes"), DisplayName("Crossing Pipe Prefix"), Description("Crossing pipes are named this + alignment name + \"-...\", e.g. XING-ALIGNMENT 1-3.")]
        public string CrossingPipePrefix { get; set; } = "XING-";

        [Category("2. Crossing Pipes"), DisplayName("Crossing Network Keyword"), Description("The pipe network whose name contains this is the default at the network prompt.")]
        public string CrossingNetworkKeyword { get; set; } = "CROSSINGS";

        // ---------- Elevation range ----------
        double _groundSampleInterval = 5.0;
        [Category("3. Elevation Range"), DisplayName("Ground Sample Interval"), Description("EG sampling interval for the highest ground (ft). Minimum 0.1.")]
        public double GroundSampleInterval { get => _groundSampleInterval; set => _groundSampleInterval = Math.Max(0.1, value); }

        [Category("3. Elevation Range"), DisplayName("Bottom Clearance"), Description("Range bottom = lowest crossing pipe bottom - this (then rounded down).")]
        public double BottomClearance { get; set; } = 4.0;

        [Category("3. Elevation Range"), DisplayName("Top Clearance"), Description("Range top = highest ground + this (then rounded up).")]
        public double TopClearance { get; set; } = 2.0;

        // ---------- Layout ----------
        double _viewLength = 750.0;
        [Category("4. Layout"), DisplayName("View Length"), Description("Station length of each profile view (ft). Minimum 1.")]
        public double ViewLength { get => _viewLength; set => _viewLength = Math.Max(1.0, value); }

        [Category("4. Layout"), DisplayName("View Gap"), Description("Horizontal gap between views in a row (drawing units).")]
        public double ViewGap { get; set; } = 50.0;

        [Category("4. Layout"), DisplayName("Row Gap"), Description("Vertical gap between alignment rows (drawing units).")]
        public double RowGap { get; set; } = 400.0;

        // ---------- Default answers ----------
        [Category("5. Default Answers"), DisplayName("Test Mode"), Description("Default answer to \"Test mode\". Checked = Yes: build only the first selected alignment and add only one pipe.")]
        public bool DefaultTestMode { get; set; } = true;

        [Category("5. Default Answers"), DisplayName("Set Elevation Ranges"), Description("Default answer to \"Set recommended elevation ranges\". Checked = Yes.")]
        public bool DefaultSetRanges { get; set; } = true;

        [Category("5. Default Answers"), DisplayName("Add Crossing Pipes"), Description("Default answer to \"Add crossing pipes to profile views\". Checked = Yes.")]
        public bool DefaultAddPipes { get; set; } = true;

        int _firstProfileNumber = 1;
        [Category("5. Default Answers"), DisplayName("First Profile Number"), Description("Default answer to \"First profile number\" (Build only). 1 or more.")]
        public int FirstProfileNumber { get => _firstProfileNumber; set => _firstProfileNumber = Math.Max(1, value); }

        // ---------- Source drawing and log ----------
        [Category("6. Source Drawing and Log"), DisplayName("Source Prefixes"), ListSetting(ItemName = "Prefix"), Description("Drawing-name prefixes treated as source drawings, comma separated. A drawing with a native pipe network also counts.")]
        public string SourcePrefixes { get; set; } = "oPipe,oSurface,oAlignment";

        [Category("6. Source Drawing and Log"), DisplayName("Log File Name"), Description("Crash log name, saved in the drawing's folder and overwritten each run.")]
        public string LogFileName { get; set; } = "ProfileViews_log.txt";

        int _reportDecimals = 2;
        [Category("6. Source Drawing and Log"), DisplayName("Report Decimals"), Description("Decimal places in the log and report. 0 to 8.")]
        public int ReportDecimals { get => _reportDecimals; set => _reportDecimals = Math.Clamp(value, 0, 8); }

        // ---------- Help (EGPROFILEVIEWS part - preset/export help is added by the menu) ----------
        const string Help =
            "EGPROFILEVIEWS - Gas main profile views with crossing pipes\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   EGPROFILEVIEWS           - Run the command\r\n" +
            "   EGPROFILEVIEWSSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   For each gas main alignment, builds a row of profile views (View Length\r\n" +
            "   of station each) from its <alignment>-EG profile, sets one elevation\r\n" +
            "   range for every view so their heights match, adds the crossing pipes and\r\n" +
            "   lines the views up in rows.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Run EGPROFILES first so each alignment has its -EG profile.\r\n" +
            "   2. Type EGPROFILEVIEWS. Build = new views; Update = re-set ranges and add\r\n" +
            "      pipes to the existing views.\r\n" +
            "   3. In a source drawing, answer Yes to continue (default No).\r\n" +
            "   4. Test mode (default Yes) builds only the first alignment and adds only\r\n" +
            "      one pipe. Answer No for a full run.\r\n" +
            "   5. Pick the alignments one at a time, Enter to finish (Enter at the first\r\n" +
            "      pick = all).\r\n" +
            "   6. Set elevation ranges: pick the crossing pipe network and the first\r\n" +
            "      profile number.\r\n" +
            "   7. Build only: pick the insertion point for the first view.\r\n" +
            "   8. Add crossing pipes. Esc at any prompt cancels without changes.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Crossing pipes must be named XING-<alignment name>-... .\r\n" +
            "   - Views that already cover the same stations are skipped.\r\n" +
            "   - Data-referenced pipes that can't be added are listed as\r\n" +
            "     DATA REF - ADD MANUALLY in the report.\r\n" +
            "   - The crash log (Log File Name) is in the drawing's folder - send it\r\n" +
            "     along if the command fails.\r\n";
    }
}
