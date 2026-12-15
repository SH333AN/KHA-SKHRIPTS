// EGXINGLABELS - Label crossing pipes in profile views
// C# (AutoCAD / Civil 3D .NET) conversion of the "Label Crossing Pipes in Profile Views" KHA script
// (KH_XINGLABELS, Label Crossing Pipes in Profile Views_v2).
// Adds crossing pipe profile labels (Label Style Name, "Standard" by default) with leaders to every crossing pipe
// (name starting with Crossing Pipe Prefix, "XING-") drawn in the selected profile views. Each label's text is placed
// a set distance ahead in station and above the existing ground profile, and is staggered upward when crossings are
// close together. Pipes that already have a crossing label are skipped, regular pipe profile labels on the crossing
// pipes can be deleted, and every step is written to a log file next to the drawing.
//
// COMMANDS:
//   EGXINGLABELS          - run the command
//   EGXINGLABELSSETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = no questions: Test mode = Test Mode setting, all profile views, the default horizontal and
//   vertical offsets, and Delete regular labels = Delete Regular Labels setting.
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the EGXINGLABELS command, the EGXINGLABELSSETTINGS command and the options unique
// to EGXINGLABELS (EgXingLabelsSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\EgXingLabelsSettings.json
//
// HOW TO USE:
//   1. Save the drawing (the log is written in the drawing's folder). The drawing must not be read-only.
//   2. Test mode (default Yes) labels only the first profile view - answer No for a full run.
//   3. Select the profile views, or press Enter for all profile views. Views are processed in order of the
//      number at the end of their alignment's name.
//   4. Horizontal leader offset (Enter = 10): how far ahead in station the label text sits.
//   5. Vertical text position (Enter = 2): how far above the existing ground the label text sits (true elevation).
//   6. Delete regular pipe profile labels on the crossing pipes? (default Yes)
//   7. Read the report: labels created, pipes skipped (ALREADY LABELED / OUTSIDE VIEW / error) and regular labels
//      deleted, per view and in total. Esc at any prompt cancels.
//
// NOTES:
//   - The crossing pipe profile label style Label Style Name must exist, or the command stops and lists the available ones.
//   - Each alignment needs an existing-ground (EG type) profile; the first EG profile found is used.
//   - Crossings closer than Stagger Distance in station are stacked Stagger Step higher each.
//   - The log file (Log File Name) is overwritten on each run.
//   - Needs Civil 3D: the project must reference AeccDbMgd.dll and AecBaseMgd.dll.
//
// The code inside Execute() is carried over from the script almost line for line (same steps, prompts,
// checks and report).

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
using Pipe = Autodesk.Civil.DatabaseServices.Pipe;
using Profile = Autodesk.Civil.DatabaseServices.Profile;
using ProfileView = Autodesk.Civil.DatabaseServices.ProfileView;

[assembly: CommandClass(typeof(KHARibbon.EgXingLabelsCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (EGXINGLABELS)
    // =====================================================================
    public class EgXingLabelsCommand
    {
        // Opens the universal settings window with the EGXINGLABELS options
        [CommandMethod("EGXINGLABELSSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<EgXingLabelsSettings>();

        [CommandMethod("EGXINGLABELS", CommandFlags.Modal)]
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
                result = "EGXINGLABELS error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with EGXINGLABELSSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            EgXingLabelsSettings S = EgXingLabelsSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "EGXINGLABELS cancelled.";
            string LabelStyleName          = S.LabelStyleName ?? "";         // crossing pipe profile label style to use (must exist)
            string CrossingPipePrefix      = S.CrossingPipePrefix ?? "";     // only pipes whose name starts with this are labeled
            double DefaultHorizontalOffset = S.DefaultHorizontalOffset;      // default horizontal leader offset (station, drawing units)
            double DefaultVerticalOffset   = S.DefaultVerticalOffset;        // default text height above existing ground (true elevation)
            double StaggerDistance         = S.StaggerDistance;              // crossings closer than this in station get staggered
            double StaggerStep             = S.StaggerStep;                  // extra elevation added per stagger level
            bool   DefaultTestMode         = S.DefaultTestMode;              // default answer to "Test mode" (true = Yes)
            bool   DefaultDeleteRegular    = S.DefaultDeleteRegular;         // default answer to "Delete regular pipe profile labels" (true = Yes)
            string LogFileName             = S.LogFileName ?? "";            // log file name, saved in the drawing's folder
            bool   PromptForAnswers        = S.PromptUser;                   // false = every prompt takes its default answer
            // ---------------------------------------------------------------------------

            Editor ed = doc.Editor;
            Database db = doc.Database;
            CivilDocument civilDoc = CivilApplication.ActiveDocument;
            if (civilDoc == null) return "EGXINGLABELS: This command needs Civil 3D.";
            if (string.IsNullOrWhiteSpace(LogFileName)) LogFileName = "XingLabels_log.txt";
            if (presetUsed.Length > 0) ed.WriteMessage("\nEGXINGLABELS: preset \"" + presetUsed + "\".");
            if (!PromptForAnswers) ed.WriteMessage("\nEGXINGLABELS: Prompt User is off - every question takes its default answer.");

            // Prompt User off: a prompt is not shown; None = use the default answer
            (PromptStatus Status, string StringResult) AskKeywords(PromptKeywordOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.None, "");
                PromptResult result = ed.GetKeywords(options);
                return (result.Status, result.StringResult);
            }

            (PromptStatus Status, double Value) AskDouble(PromptDoubleOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.None, 0.0);
                PromptDoubleResult result = ed.GetDouble(options);
                return (result.Status, result.Value);
            }

            // ======================= 1. CHECKS, LOG AND LABEL STYLE =======================
            System.Text.StringBuilder report = new System.Text.StringBuilder();
            report.AppendLine("EGXINGLABELS");

            if (doc.IsReadOnly)
            {
                ed.WriteMessage("\nDRAWING IS READ-ONLY");
                return "DRAWING IS READ-ONLY";
            }

            string drawingFolder = System.IO.Path.GetDirectoryName(db.Filename);
            if (string.IsNullOrEmpty(drawingFolder))
                return "EGXINGLABELS: Save the drawing before running the command.";

            string logPath = System.IO.Path.Combine(drawingFolder, LogFileName);

            using (System.IO.StreamWriter log = new System.IO.StreamWriter(logPath, false))
            {
                log.AutoFlush = true;
                log.WriteLine("EGXINGLABELS " + System.DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                ObjectId standardStyleId = ObjectId.Null;
                System.Collections.Generic.List<string> availableStyles = new System.Collections.Generic.List<string>();

                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    foreach (ObjectId styleId in civilDoc.Styles.LabelStyles.PipeLabelStyles.CrossProfileLabelStyles)
                    {
                        Autodesk.Civil.DatabaseServices.Styles.LabelStyle style =
                            (Autodesk.Civil.DatabaseServices.Styles.LabelStyle)tr.GetObject(styleId, OpenMode.ForRead);
                        availableStyles.Add(style.Name);

                        if (string.Equals(style.Name, LabelStyleName, System.StringComparison.OrdinalIgnoreCase))
                            standardStyleId = styleId;
                    }

                    tr.Commit();
                }

                if (standardStyleId == ObjectId.Null)
                {
                    report.AppendLine("Crossing pipe profile label style " + LabelStyleName + " is missing.");
                    report.AppendLine("Available crossing label styles: " +
                        (availableStyles.Count == 0 ? "(none)" : string.Join(", ", availableStyles)));
                    log.WriteLine(report.ToString().TrimEnd());
                    return report.ToString().TrimEnd();
                }

                ObjectId selectedStyleId = standardStyleId;
                log.WriteLine("Crossing pipe profile label style: " + LabelStyleName);

                // ======================= 2. PROMPTS =======================
                PromptKeywordOptions testOptions =
                    new PromptKeywordOptions("\nTest mode: label only the first profile view?");
                testOptions.Keywords.Add("Yes");
                testOptions.Keywords.Add("No");
                testOptions.Keywords.Default = DefaultTestMode ? "Yes" : "No";
                testOptions.AllowNone = true;

                var testResult = AskKeywords(testOptions);
                if (testResult.Status == PromptStatus.Cancel) return "";

                bool testMode = testResult.Status == PromptStatus.OK
                    ? !string.Equals(testResult.StringResult, "No", System.StringComparison.OrdinalIgnoreCase)
                    : DefaultTestMode;

                System.Collections.Generic.List<ObjectId> allViewIds = new System.Collections.Generic.List<ObjectId>();

                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    foreach (ObjectId alignmentId in civilDoc.GetAlignmentIds())
                    {
                        Alignment alignment = (Alignment)tr.GetObject(alignmentId, OpenMode.ForRead);

                        foreach (ObjectId viewId in alignment.GetProfileViewIds())
                            allViewIds.Add(viewId);
                    }

                    tr.Commit();
                }

                // Prompt User off: no selection - all profile views
                PromptStatus selectionStatus = PromptStatus.None;
                SelectionSet selectionSet = null;
                if (PromptForAnswers)
                {
                    ed.WriteMessage("\nSelect profile views, or press Enter for all profile views.");
                    PromptSelectionResult selection = ed.GetSelection();
                    if (selection.Status == PromptStatus.Cancel) return "";
                    selectionStatus = selection.Status;
                    selectionSet = selection.Value;
                }

                System.Collections.Generic.HashSet<ObjectId> selectedIds =
                    new System.Collections.Generic.HashSet<ObjectId>();

                if (selectionStatus == PromptStatus.OK && selectionSet != null)
                {
                    foreach (SelectedObject item in selectionSet)
                    {
                        if (item != null)
                            selectedIds.Add(item.ObjectId);
                    }
                }

                System.Collections.Generic.List<(ObjectId Id, string Name, long Number, int Order)> views =
                    new System.Collections.Generic.List<(ObjectId Id, string Name, long Number, int Order)>();

                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    for (int i = 0; i < allViewIds.Count; i++)
                    {
                        ObjectId viewId = allViewIds[i];

                        if (selectionStatus == PromptStatus.OK && !selectedIds.Contains(viewId))
                            continue;

                        ProfileView view = tr.GetObject(viewId, OpenMode.ForRead) as ProfileView;
                        if (view == null) continue;

                        Alignment alignment =
                            (Alignment)tr.GetObject(view.AlignmentId, OpenMode.ForRead);

                        System.Text.RegularExpressions.Match suffix =
                            System.Text.RegularExpressions.Regex.Match(alignment.Name, @"(\d+)$");

                        long number = long.MaxValue;
                        if (suffix.Success)
                            long.TryParse(suffix.Groups[1].Value, out number);

                        views.Add((viewId, view.Name, number, i));
                    }

                    tr.Commit();
                }

                views.Sort((a, b) =>
                {
                    int comparison = a.Number.CompareTo(b.Number);
                    return comparison != 0 ? comparison : a.Order.CompareTo(b.Order);
                });

                if (testMode && views.Count > 1)
                    views.RemoveRange(1, views.Count - 1);

                PromptDoubleOptions horizontalOptions =
                    new PromptDoubleOptions("\nHorizontal leader offset in drawing units <" + DefaultHorizontalOffset + ">: ");
                horizontalOptions.AllowNone = true;

                var horizontalResult = AskDouble(horizontalOptions);
                if (horizontalResult.Status == PromptStatus.Cancel) return "";

                double horizontalOffset = horizontalResult.Status == PromptStatus.OK
                    ? horizontalResult.Value : DefaultHorizontalOffset;

                PromptDoubleOptions verticalOptions =
                    new PromptDoubleOptions("\nVertical text position above existing ground in true elevation <" + DefaultVerticalOffset + ">: ");
                verticalOptions.AllowNone = true;

                var verticalResult = AskDouble(verticalOptions);
                if (verticalResult.Status == PromptStatus.Cancel) return "";

                double verticalOffset = verticalResult.Status == PromptStatus.OK
                    ? verticalResult.Value : DefaultVerticalOffset;

                PromptKeywordOptions deleteOptions =
                    new PromptKeywordOptions("\nDelete regular pipe profile labels on crossing pipes?");
                deleteOptions.Keywords.Add("Yes");
                deleteOptions.Keywords.Add("No");
                deleteOptions.Keywords.Default = DefaultDeleteRegular ? "Yes" : "No";
                deleteOptions.AllowNone = true;

                var deleteResult = AskKeywords(deleteOptions);
                if (deleteResult.Status == PromptStatus.Cancel) return "";

                bool deleteRegular = deleteResult.Status == PromptStatus.OK
                    ? !string.Equals(deleteResult.StringResult, "No", System.StringComparison.OrdinalIgnoreCase)
                    : DefaultDeleteRegular;

                log.WriteLine("Views: " + views.Count +
                    "; test mode: " + testMode +
                    "; horizontal offset: " + horizontalOffset +
                    "; vertical offset: " + verticalOffset +
                    "; delete regular labels: " + deleteRegular);

                // ======================= 3. LABEL THE CROSSING PIPES IN EACH VIEW =======================
                int totalCreated = 0;
                int totalSkipped = 0;
                int totalDeleted = 0;

                foreach ((ObjectId Id, string Name, long Number, int Order) entry in views)
                {
                    System.Collections.Generic.List<string> created = new System.Collections.Generic.List<string>();
                    System.Collections.Generic.List<string> skipped = new System.Collections.Generic.List<string>();
                    System.Collections.Generic.List<string> deleted = new System.Collections.Generic.List<string>();

                    Extents3d viewBounds = default(Extents3d);
                    ObjectId existingGroundId = ObjectId.Null;
                    System.Collections.Generic.List<(ObjectId PipeId, ObjectId PartId, string PipeName, double Station)> candidates =
                        new System.Collections.Generic.List<(ObjectId PipeId, ObjectId PartId, string PipeName, double Station)>();

                    using (Transaction tr = db.TransactionManager.StartTransaction())
                    {
                        ProfileView view = (ProfileView)tr.GetObject(entry.Id, OpenMode.ForRead);
                        Alignment alignment =
                            (Alignment)tr.GetObject(view.AlignmentId, OpenMode.ForRead);
                        viewBounds = view.GeometricExtents;

                        foreach (ObjectId profileId in alignment.GetProfileIds())
                        {
                            Profile profile = tr.GetObject(profileId, OpenMode.ForRead) as Profile;

                            if (profile != null && profile.ProfileType == ProfileType.EG)
                            {
                                existingGroundId = profileId;
                                break;
                            }
                        }

                        BlockTable blockTable =
                            (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                        BlockTableRecord modelSpace =
                            (BlockTableRecord)tr.GetObject(
                                blockTable[BlockTableRecord.ModelSpace], OpenMode.ForRead);

                        foreach (ObjectId entityId in modelSpace)
                        {
                            Pipe pipe = tr.GetObject(entityId, OpenMode.ForRead) as Pipe;
                            if (pipe == null ||
                                !pipe.Name.StartsWith(CrossingPipePrefix, System.StringComparison.OrdinalIgnoreCase))
                                continue;

                            string pipeName = pipe.Name;

                            try
                            {
                                bool displayedHere = false;
                                foreach (ObjectId displayingViewId in pipe.GetProfileViewsDisplayingMe())
                                {
                                    if (displayingViewId == entry.Id)
                                    {
                                        displayedHere = true;
                                        break;
                                    }
                                }

                                if (!displayedHere) continue;

                                ObjectId partId = ObjectId.Null;
                                double station = double.NaN;

                                foreach (ObjectId possiblePartId in modelSpace)
                                {
                                    ProfileViewPart part =
                                        tr.GetObject(possiblePartId, OpenMode.ForRead) as ProfileViewPart;
                                    if (part == null || part.ModelPartId != entityId) continue;

                                    Extents3d partBounds = part.GeometricExtents;
                                    if (partBounds.MaxPoint.X < viewBounds.MinPoint.X ||
                                        partBounds.MinPoint.X > viewBounds.MaxPoint.X ||
                                        partBounds.MaxPoint.Y < viewBounds.MinPoint.Y ||
                                        partBounds.MinPoint.Y > viewBounds.MaxPoint.Y)
                                        continue;

                                    double centerX = (partBounds.MinPoint.X + partBounds.MaxPoint.X) / 2.0;
                                    double centerY = (partBounds.MinPoint.Y + partBounds.MaxPoint.Y) / 2.0;
                                    double candidateStation = 0.0;
                                    double displayedElevation = 0.0;

                                    if (!view.FindStationAndElevationAtXY(
                                        centerX, centerY, ref candidateStation, ref displayedElevation))
                                        continue;

                                    partId = possiblePartId;
                                    station = candidateStation;
                                    break;
                                }

                                candidates.Add((entityId, partId, pipeName, station));
                            }
                            catch (System.Exception ex)
                            {
                                skipped.Add(pipeName + " (error)");
                                log.WriteLine(view.Name + " | " + pipeName + " | ERROR " +
                                    ex.GetType().Name + ": " + ex.Message);
                            }
                        }

                        log.WriteLine("VIEW " + view.Name + " | XING pipes found " +
                            candidates.Count + " | " +
                            string.Join(", ", candidates.ConvertAll(candidate => candidate.PipeName)));

                        candidates.Sort((a, b) => a.Station.CompareTo(b.Station));
                        tr.Commit();
                    }

                    System.Collections.Generic.HashSet<ObjectId> createdThisRun =
                        new System.Collections.Generic.HashSet<ObjectId>();
                    double previousStation = double.NaN;
                    int staggerLevel = 0;

                    foreach ((ObjectId PipeId, ObjectId PartId, string PipeName, double Station) candidate in candidates)
                    {
                        string pipeName = candidate.PipeName;
                        System.Collections.Generic.List<ObjectId> newLabelIds =
                            new System.Collections.Generic.List<ObjectId>();
                        System.Collections.Generic.List<string> pipeDeleted =
                            new System.Collections.Generic.List<string>();

                        try
                        {
                            using (Transaction tr = db.TransactionManager.StartTransaction())
                            {
                                ProfileView view = (ProfileView)tr.GetObject(entry.Id, OpenMode.ForRead);
                                Alignment alignment =
                                    (Alignment)tr.GetObject(view.AlignmentId, OpenMode.ForRead);
                                Profile existingGround = existingGroundId == ObjectId.Null
                                    ? null
                                    : (Profile)tr.GetObject(existingGroundId, OpenMode.ForRead);

                                if (candidate.PartId == ObjectId.Null)
                                    throw new System.InvalidOperationException(
                                        "No profile-view part was found for this pipe in this view.");

                                ProfileViewPart part =
                                    (ProfileViewPart)tr.GetObject(candidate.PartId, OpenMode.ForRead);
                                if (part.ModelPartId != candidate.PipeId)
                                    throw new System.InvalidOperationException(
                                        "The profile-view part belongs to a different pipe.");

                                Pipe pipe =
                                    (Pipe)tr.GetObject(candidate.PipeId, OpenMode.ForRead);
                                pipeName = pipe.Name;

                                Extents3d partBounds = part.GeometricExtents;
                                if (partBounds.MaxPoint.X < viewBounds.MinPoint.X ||
                                    partBounds.MinPoint.X > viewBounds.MaxPoint.X ||
                                    partBounds.MaxPoint.Y < viewBounds.MinPoint.Y ||
                                    partBounds.MinPoint.Y > viewBounds.MaxPoint.Y)
                                {
                                    skipped.Add(pipeName + " (OUTSIDE VIEW)");
                                    log.WriteLine(view.Name + " | " + pipeName + " | OUTSIDE VIEW");
                                    continue;
                                }

                                if (!double.IsNaN(previousStation) &&
                                    candidate.Station - previousStation < StaggerDistance)
                                    staggerLevel++;
                                else
                                    staggerLevel = 0;

                                previousStation = candidate.Station;

                                ObjectId existingLabelId = ObjectId.Null;
                                foreach (ObjectId labelId in
                                    CrossingPipeProfileLabel.GetAvailableLabelIds(candidate.PartId, entry.Id))
                                {
                                    if (createdThisRun.Contains(labelId))
                                        continue;

                                    CrossingPipeProfileLabel crossingLabel =
                                        tr.GetObject(labelId, OpenMode.ForRead) as CrossingPipeProfileLabel;
                                    if (crossingLabel != null && !crossingLabel.IsErased &&
                                        crossingLabel.ViewId == entry.Id &&
                                        (crossingLabel.FeatureId == candidate.PartId ||
                                         crossingLabel.FeatureId == candidate.PipeId))
                                    {
                                        existingLabelId = labelId;
                                        break;
                                    }
                                }

                                System.Collections.Generic.List<ObjectId> regularLabelIds =
                                    new System.Collections.Generic.List<ObjectId>();

                                foreach (ObjectId labelId in part.GetPartProfileLabelIds())
                                {
                                    PipeProfileLabel regularLabel =
                                        tr.GetObject(labelId, OpenMode.ForRead) as PipeProfileLabel;
                                    if (regularLabel != null && regularLabel.ViewId == entry.Id)
                                        regularLabelIds.Add(labelId);
                                }

                                if (deleteRegular)
                                {
                                    foreach (ObjectId labelId in regularLabelIds)
                                    {
                                        PipeProfileLabel regularLabel =
                                            (PipeProfileLabel)tr.GetObject(labelId, OpenMode.ForWrite);

                                        if (regularLabel.IsErased) continue;

                                        regularLabel.Erase();
                                        pipeDeleted.Add(pipeName);
                                    }
                                }

                                if (existingLabelId != ObjectId.Null)
                                {
                                    tr.Commit();
                                    deleted.AddRange(pipeDeleted);
                                    foreach (string deletedPipeName in pipeDeleted)
                                        log.WriteLine(view.Name + " | " + deletedPipeName +
                                            " | deleted regular PipeProfileLabel");

                                    skipped.Add(pipeName + " (ALREADY LABELED)");
                                    log.WriteLine(view.Name + " | " + pipeName +
                                        " | ALREADY LABELED " + existingLabelId);
                                    continue;
                                }

                                if (existingGround == null)
                                    throw new System.InvalidOperationException("No existing-ground profile.");

                                double easting = 0.0;
                                double northing = 0.0;
                                alignment.PointLocation(
                                    candidate.Station, 0.0, ref easting, ref northing);

                                Point3d centerlinePoint = Point3d.Origin;
                                if (!pipe.GetProject2dPointVertically(
                                    new Point2d(easting, northing), ref centerlinePoint))
                                    throw new System.InvalidOperationException("Pipe crossing projection failed.");

                                double topOfPipe = centerlinePoint.Z + pipe.OuterHeight / 2.0;
                                double anchorX = 0.0;
                                double anchorY = 0.0;

                                if (!view.FindXYAtStationAndElevation(
                                    candidate.Station, topOfPipe, ref anchorX, ref anchorY))
                                    throw new System.InvalidOperationException(
                                        "Top-of-pipe location is outside the view.");

                                double groundElevation = existingGround.ElevationAt(candidate.Station);
                                double textElevation =
                                    groundElevation + verticalOffset + staggerLevel * StaggerStep;
                                double textStation = candidate.Station + horizontalOffset;
                                double textX = 0.0;
                                double textY = 0.0;

                                if (!view.FindXYAtStationAndElevation(
                                    textStation, textElevation, ref textX, ref textY))
                                    throw new System.InvalidOperationException(
                                        "Text location is outside the view.");

                                ObjectIdCollection labelIds =
                                    CrossingPipeProfileLabel.Create(
                                        candidate.PartId, entry.Id, selectedStyleId);

                                foreach (ObjectId labelId in labelIds)
                                    newLabelIds.Add(labelId);

                                foreach (ObjectId labelId in newLabelIds)
                                {
                                    CrossingPipeProfileLabel label =
                                        (CrossingPipeProfileLabel)tr.GetObject(
                                            labelId, OpenMode.ForWrite);
                                    label.LabelLocation = new Point3d(textX, textY, 0.0);
                                }

                                if (newLabelIds.Count == 0)
                                    throw new System.InvalidOperationException(
                                        "No crossing label was created.");

                                tr.Commit();
                                deleted.AddRange(pipeDeleted);
                                foreach (string deletedPipeName in pipeDeleted)
                                    log.WriteLine(view.Name + " | " + deletedPipeName +
                                        " | deleted regular PipeProfileLabel");
                                foreach (ObjectId labelId in newLabelIds)
                                    createdThisRun.Add(labelId);

                                created.Add(pipeName + " (" + newLabelIds.Count + ")");
                                totalCreated += newLabelIds.Count;

                                log.WriteLine(view.Name + " | " + pipeName +
                                    " | CREATED " + newLabelIds.Count +
                                    " | crossing station " + candidate.Station +
                                    " | top of pipe " + topOfPipe +
                                    " | existing ground " + groundElevation +
                                    " | text station " + textStation +
                                    " | text elevation " + textElevation +
                                    " | stagger level " + staggerLevel);
                            }
                        }
                        catch (System.Exception ex)
                        {
                            skipped.Add(pipeName + " (error)");
                            log.WriteLine(entry.Name + " | " + pipeName + " | ERROR " +
                                ex.GetType().Name + ": " + ex.Message);
                        }
                    }

                    totalSkipped += skipped.Count;
                    totalDeleted += deleted.Count;

                    report.AppendLine(entry.Name);
                    report.AppendLine("  Created: " +
                        (created.Count == 0 ? "(none)" : string.Join(", ", created)));
                    report.AppendLine("  Skipped: " +
                        (skipped.Count == 0 ? "(none)" : string.Join(", ", skipped)));
                    report.AppendLine("  Regular labels deleted (" + deleted.Count + "): " +
                        (deleted.Count == 0 ? "(none)" : string.Join(", ", deleted)));

                    log.WriteLine(entry.Name +
                        " | created pipes " + created.Count +
                        " | skipped pipes " + skipped.Count +
                        " | regular labels deleted " + deleted.Count);
                }

                // ======================= 4. REPORT =======================
                report.AppendLine("Totals: crossing labels created " + totalCreated +
                    "; pipes skipped " + totalSkipped +
                    "; regular labels deleted " + totalDeleted + ".");
                report.AppendLine("Log: " + logPath);

                log.WriteLine("Totals | crossing labels created " + totalCreated +
                    " | pipes skipped " + totalSkipped +
                    " | regular labels deleted " + totalDeleted);
            }

            // (Run prints the returned report on the command line)
            return report.ToString().TrimEnd();
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO EGXINGLABELS  (shown in the EGXINGLABELSSETTINGS window)
    // =====================================================================
    public class EgXingLabelsSettings : KhaSettingsBase<EgXingLabelsSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "EGXINGLABELS";
        [JsonIgnore] public override string FileKey => "EgXingLabels";
        [JsonIgnore] public override string WindowTitle => "EG Crossing Labels Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 600;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "4. Log" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = no questions: Test Mode, all profile views, the default offsets and Delete Regular Labels all take their defaults."
                : null;

        // ---------- Labels ----------
        [Category("1. Labels"), DisplayName("Label Style Name"), Description("Crossing pipe profile label style to use. It must exist in the drawing.")]
        public string LabelStyleName { get; set; } = "Standard";

        [Category("1. Labels"), DisplayName("Crossing Pipe Prefix"), Description("Only pipes whose name starts with this are labeled.")]
        public string CrossingPipePrefix { get; set; } = "XING-";

        // ---------- Placement ----------
        [Category("2. Placement"), DisplayName("Horizontal Offset"), Description("Default horizontal leader offset: how far ahead in station the label text sits (drawing units).")]
        public double DefaultHorizontalOffset { get; set; } = 10.0;

        [Category("2. Placement"), DisplayName("Vertical Offset"), Description("Default text height above the existing ground (true elevation).")]
        public double DefaultVerticalOffset { get; set; } = 2.0;

        [Category("2. Placement"), DisplayName("Stagger Distance"), Description("Crossings closer than this in station get staggered upward.")]
        public double StaggerDistance { get; set; } = 15.0;

        [Category("2. Placement"), DisplayName("Stagger Step"), Description("Extra elevation added per stagger level.")]
        public double StaggerStep { get; set; } = 3.0;

        // ---------- Default answers ----------
        [Category("3. Default Answers"), DisplayName("Test Mode"), Description("Default answer to \"Test mode: label only the first profile view\". Checked = Yes.")]
        public bool DefaultTestMode { get; set; } = true;

        [Category("3. Default Answers"), DisplayName("Delete Regular Labels"), Description("Default answer to \"Delete regular pipe profile labels on crossing pipes\". Checked = Yes.")]
        public bool DefaultDeleteRegular { get; set; } = true;

        // ---------- Log ----------
        [Category("4. Log"), DisplayName("Log File Name"), Description("Log file name, saved in the drawing's folder and overwritten each run.")]
        public string LogFileName { get; set; } = "XingLabels_log.txt";

        // ---------- Help (EGXINGLABELS part - preset/export help is added by the menu) ----------
        const string Help =
            "EGXINGLABELS - Label crossing pipes in profile views\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   EGXINGLABELS           - Run the command\r\n" +
            "   EGXINGLABELSSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Adds crossing pipe profile labels with leaders to every XING- pipe\r\n" +
            "   in the selected profile views. The text sits Horizontal Offset ahead\r\n" +
            "   in station and Vertical Offset above the existing ground, stacked\r\n" +
            "   higher when crossings are close together.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Save the drawing (the log goes in its folder).\r\n" +
            "   2. Test mode? (default Yes = first profile view only).\r\n" +
            "   3. Select profile views (Enter = all).\r\n" +
            "   4. Horizontal leader offset (Enter = 10).\r\n" +
            "   5. Vertical text position above ground (Enter = 2).\r\n" +
            "   6. Delete regular pipe profile labels? (default Yes)\r\n" +
            "   7. Read the report on the command line. Esc cancels.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - The label style must exist, or the command lists the ones that do.\r\n" +
            "   - Pipes that already have a crossing label are skipped.\r\n" +
            "   - Each alignment needs an EG profile.\r\n";
    }
}
