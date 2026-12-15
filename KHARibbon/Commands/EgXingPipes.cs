// EGXINGPIPES - Generate existing utility crossing pipes
// C# (AutoCAD / Civil 3D .NET) conversion of the "Generate Existing Utility Crossing Pipes" KHA script
// (KH_XINGPIPES, Generate Existing Utility Crossing Pipes_v2).
// Creates short pipes in a crossings pipe network wherever the selected proposed gas alignments cross existing
// utilities drawn in the selected xrefs (storm, sewer, water, force main, FPU gas, fiber, AT&T, COMM, FPL power,
// underground electric, unknown utility). Each pipe is named <prefix><alignment>-<xref path>-<source handle>-<station>,
// gets an "EXIST. ..." description from its layer, is sized from the layer (e.g. 8IN) and set with its top
// Cover To Top ft below the surface. Crossings already made from the same source object are skipped, and
// crossings that repeat a priority-xref utility at the same station are flagged as POSSIBLE DUPLICATE.
//
// COMMANDS:
//   EGXINGPIPES          - run the command
//   EGXINGPIPESSETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = no questions: every prompt takes its default answer - Resize existing = Resize Existing
//   setting, COMM description = COMM Description setting, network = the existing EX CROSSINGS network
//   (or create it), xrefs = the default xrefs, priority = the default priority xref, alignments = ALL,
//   surface = the default (named EG or containing EXIST).
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the EGXINGPIPES command, the EGXINGPIPESSETTINGS command and the options unique
// to EGXINGPIPES (EgXingPipesSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\EgXingPipesSettings.json
//
// HOW TO USE:
//   1. Open the drawing with the gas alignments, the existing-ground surface and the utility xrefs loaded.
//   2. Resize existing crossings on small-line layers? (default No) - Yes also resizes crossings already in
//      the network that came from COMM / electric / fiber / AT&T / power layers.
//   3. Type the V-COMM description (Enter = COMMUNICATION LINE).
//   4. Pick the pipe network by number, or 0 (default) to create the EX CROSSINGS network.
//   5. Pick the xrefs to scan by number, ALL, or Enter for the defaults (xSurvey* and xExisting*).
//   6. Pick the priority xref (default = the first xSurvey* xref selected).
//   7. Pick the alignments by number, or Enter / ALL for all.
//   8. Pick the existing-ground surface (default = a surface named EG or containing EXIST).
//   9. Read the report: one line per crossing (NEW / SKIPPED / POSSIBLE DUPLICATE / NEAR MISS), totals per
//      alignment, the resize log and per-layer counts. Esc at any prompt cancels without changes.
//
// COMPLIANCE NOTES:
//   - InnerDiameterOrWidth is read-only in the 2026 API. This uses PartData, the documented exact-size resize
//     method when needed, and diameter read-back verification.
//   - Failed resize attempts are rolled back: new crossings retain their original 4-inch part, and existing
//     crossings remain unchanged.
//   - COMM DESCRIPTION is prompted, with COMMUNICATION LINE as the default.
//
// NOTES:
//   - The network must use the parts list in Parts List Names; parts are chosen from its PVC and RCP pipe sizes
//     (PVC preferred). Sizes at or below Default Pipe Size use the Default Pipe Size PVC pipe.
//   - Layers without a size, and gas layers without a material, are flagged VERIFY in the report.
//   - Small-line layers (Small-Line Layers) start as Default Pipe Size pipes and are resized to Small-Line Size;
//     if the resize fails the original part is kept and the reason is logged.
//   - Utility objects within Near Miss Distance of an alignment without crossing it are reported as NEAR MISS.
//   - Only lines, arcs, polylines and splines are processed; other objects on target layers are listed as not processed.
//   - The layer-to-description table is in DescribeUtility below.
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
using Network = Autodesk.Civil.DatabaseServices.Network;
using Pipe = Autodesk.Civil.DatabaseServices.Pipe;
using Polyline = Autodesk.AutoCAD.DatabaseServices.Polyline;
using Polyline2d = Autodesk.AutoCAD.DatabaseServices.Polyline2d;
using Polyline3d = Autodesk.AutoCAD.DatabaseServices.Polyline3d;
using Line = Autodesk.AutoCAD.DatabaseServices.Line;
using Arc = Autodesk.AutoCAD.DatabaseServices.Arc;
using Spline = Autodesk.AutoCAD.DatabaseServices.Spline;
using Curve = Autodesk.AutoCAD.DatabaseServices.Curve;

[assembly: CommandClass(typeof(KHARibbon.EgXingPipesCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (EGXINGPIPES)
    // =====================================================================
    public class EgXingPipesCommand
    {
        // Opens the universal settings window with the EGXINGPIPES options
        [CommandMethod("EGXINGPIPESSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<EgXingPipesSettings>();

        [CommandMethod("EGXINGPIPES", CommandFlags.Modal)]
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
                result = "EGXINGPIPES error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with EGXINGPIPESSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            EgXingPipesSettings S = EgXingPipesSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "EGXINGPIPES cancelled.";
            string CrossingPipePrefix     = S.CrossingPipePrefix ?? "";      // start of every crossing pipe name
            string NewNetworkName         = S.NewNetworkName ?? "";          // network created when you pick 0 at the network prompt
            string PartsListNames         = S.PartsListNames ?? "";          // accepted parts list name(s), comma separated
            double CoverToTop             = S.CoverToTop;                    // top of pipe is this far below the surface (ft)
            double CrossingPipeLength     = S.CrossingPipeLength;            // length of each crossing pipe, centered on the crossing (ft)
            double DefaultPipeInches      = S.DefaultPipeInches;             // size for layers with no size, and the smallest pipe used (in)
            double SmallLineInches        = S.SmallLineInches;               // size the small-line layers are resized to (in)
            string TwoInchLayerPrefixes   = S.TwoInchLayerPrefixes ?? "";    // small-line layer name starts
            string TwoInchLayerExclusions = S.TwoInchLayerExclusions ?? "";  // layer name starts that are never small-line layers
            double DuplicateStationTolerance = S.DuplicateStationTolerance;  // stations within this distance count as the same crossing (ft)
            double NearMissDistance       = S.NearMissDistance;              // report utilities this close to an alignment that do not cross it (ft)
            string DefaultXrefPrefixes    = S.DefaultXrefPrefixes ?? "";     // xrefs selected by default (name starts), comma separated
            string PriorityXrefPrefix     = S.PriorityXrefPrefix ?? "";      // default priority xref (name start)
            string DefaultCommDescription = S.DefaultCommDescription ?? "";  // default V-COMM description (after "EXIST. ")
            bool   DefaultResizeExisting  = S.DefaultResizeExisting;         // default answer to "Resize existing crossings" (false = No)
            bool   PromptForAnswers       = S.PromptUser;                    // false = every prompt takes its default answer
            // ---------------------------------------------------------------------------

            Editor ed = doc.Editor;
            Database db = doc.Database;
            CivilDocument civilDoc = CivilApplication.ActiveDocument;
            if (civilDoc == null) return "EGXINGPIPES: This command needs Civil 3D.";
            if (presetUsed.Length > 0) ed.WriteMessage("\nEGXINGPIPES: preset \"" + presetUsed + "\".");
            if (!PromptForAnswers) ed.WriteMessage("\nEGXINGPIPES: Prompt User is off - every question takes its default answer.");

            // Prompt User off: a prompt is not shown; it returns its default answer
            (PromptStatus Status, string StringResult) AskString(PromptStringOptions options)
            {
                if (!PromptForAnswers)
                    return (PromptStatus.OK, options.UseDefaultValue ? options.DefaultValue : "");
                PromptResult result = ed.GetString(options);
                return (result.Status, result.StringResult);
            }

            (PromptStatus Status, string StringResult) AskKeywords(PromptKeywordOptions options)
            {
                if (!PromptForAnswers)
                    return (PromptStatus.None, "");      // None = use the default answer
                PromptResult result = ed.GetKeywords(options);
                return (result.Status, result.StringResult);
            }

            System.Globalization.CultureInfo SettingsCulture = System.Globalization.CultureInfo.InvariantCulture;
            string SmallTxt   = SmallLineInches.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
            string DefaultTxt = DefaultPipeInches.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
            string SmallPartReason = "size at or below " + DefaultPipeInches.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + "\"";

            bool StartsWithAny(string text, string list)
            {
                foreach (string item in (list ?? "").Split(new[] { ',' }))
                    if (item.Trim().Length > 0 &&
                        text.StartsWith(item.Trim(), System.StringComparison.OrdinalIgnoreCase)) return true;
                return false;
            }

            bool IsCrossingPartsList(string name)
            {
                foreach (string item in (PartsListNames ?? "").Split(new[] { ',' }))
                    if (item.Trim().Length > 0 &&
                        name.Equals(item.Trim(), System.StringComparison.OrdinalIgnoreCase)) return true;
                return false;
            }

            string FirstPartsListName()
            {
                foreach (string item in (PartsListNames ?? "").Split(new[] { ',' }))
                    if (item.Trim().Length > 0) return item.Trim();
                return "";
            }

            // ======================= HELPER FUNCTIONS AND CLASSES =======================
            string SourceLayerName(string layer)
            {
                if (string.IsNullOrEmpty(layer)) return "";
                return layer.Substring(layer.LastIndexOf('|') + 1);
            }

            bool IsTwoInchLayer(string layer)
            {
                string name = SourceLayerName(layer).ToUpperInvariant();
                if (StartsWithAny(name, TwoInchLayerExclusions)) return false;
                return StartsWithAny(name, TwoInchLayerPrefixes);
            }

            void IndexCrossingSourceLayers(
                Transaction tr, ObjectId definitionId, string xrefPath,
                string inheritedLayer,
                System.Collections.Generic.Dictionary<string, string> sourceLayers,
                System.Collections.Generic.HashSet<ObjectId> ancestors)
            {
                if (!ancestors.Add(definitionId)) return;
                try
                {
                    BlockTableRecord definition =
                        (BlockTableRecord)tr.GetObject(definitionId, OpenMode.ForRead);
                    foreach (ObjectId sourceId in definition)
                    {
                        Autodesk.AutoCAD.DatabaseServices.Entity source =
                            tr.GetObject(sourceId, OpenMode.ForRead) as Autodesk.AutoCAD.DatabaseServices.Entity;
                        if (source == null) continue;

                        string effectiveLayer = source.Layer;
                        if (SourceLayerName(effectiveLayer).Equals(
                                "0", System.StringComparison.OrdinalIgnoreCase) &&
                            !string.IsNullOrEmpty(inheritedLayer))
                            effectiveLayer = inheritedLayer;

                        BlockReference nested = source as BlockReference;
                        if (nested != null)
                        {
                            BlockTableRecord nestedDefinition =
                                (BlockTableRecord)tr.GetObject(nested.BlockTableRecord, OpenMode.ForRead);
                            if (nestedDefinition.IsUnloaded) continue;
                            string nestedPath = nestedDefinition.IsFromExternalReference
                                ? xrefPath + "|" + nestedDefinition.Name
                                : xrefPath;
                            IndexCrossingSourceLayers(
                                tr, nested.BlockTableRecord, nestedPath, effectiveLayer,
                                sourceLayers, ancestors);
                            continue;
                        }

                        string key = xrefPath + "\u001f" + source.Handle.ToString();
                        sourceLayers[key] = SourceLayerName(effectiveLayer);
                    }
                }
                finally
                {
                    ancestors.Remove(definitionId);
                }
            }

            string ResolveCrossingSourceLayer(
                string pipeName, Transaction tr,
                System.Collections.Generic.List<ObjectId> alignmentIds,
                System.Collections.Generic.Dictionary<string, string> sourceLayers)
            {
                System.Text.RegularExpressions.Match suffix =
                    System.Text.RegularExpressions.Regex.Match(
                        pipeName,
                        @"-(?<handle>[0-9A-F]+)-(?<station>-?\d+(?:\.\d+)?)$",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                if (!suffix.Success) return "";

                string nameBeforeSuffix = pipeName.Substring(0, suffix.Index);
                string handle = suffix.Groups["handle"].Value;
                foreach (ObjectId alignmentId in alignmentIds)
                {
                    Alignment alignment =
                        (Alignment)tr.GetObject(alignmentId, OpenMode.ForRead);
                    string prefix = CrossingPipePrefix + alignment.Name + "-";
                    if (!nameBeforeSuffix.StartsWith(
                            prefix, System.StringComparison.OrdinalIgnoreCase))
                        continue;

                    string xrefPath = nameBeforeSuffix.Substring(prefix.Length);
                    string layer;
                    if (sourceLayers.TryGetValue(xrefPath + "\u001f" + handle, out layer))
                        return layer;
                }
                return "";
            }

            (bool Success, double ActualInches, string Reason) TryResizeCrossingToTwoInches(
                ObjectId pipeId, double groundElevation)
            {
                double actualInches = double.NaN;
                using (Transaction resizeTransaction = db.TransactionManager.StartTransaction())
                {
                    try
                    {
                        Pipe pipe = (Pipe)resizeTransaction.GetObject(pipeId, OpenMode.ForWrite);
                        actualInches = pipe.InnerDiameterOrWidth * 12.0;

                        using (PartDataRecord data = pipe.PartData)
                        {
                            PartDataField diameterField =
                                data.GetDataFieldBy(PartContextType.PipeInnerDiameter);
                            if (diameterField == null)
                                return (false, actualInches, "inner-diameter PartData field unavailable");

                            diameterField.Value = SmallLineInches / 12.0;
                            pipe.PartData = data;
                        }

                        actualInches = pipe.InnerDiameterOrWidth * 12.0;
                        if (double.IsNaN(actualInches) ||
                            System.Math.Abs(actualInches - SmallLineInches) > 0.001)
                        {
                            pipe.ResizeByInnerDiameterOrWidth(SmallLineInches / 12.0, false);
                            actualInches = pipe.InnerDiameterOrWidth * 12.0;
                        }

                        if (double.IsNaN(actualInches) ||
                            System.Math.Abs(actualInches - SmallLineInches) > 0.001)
                            return (false, actualInches, "diameter read-back outside 0.001-inch tolerance");

                        double outerHeight = pipe.OuterHeight;
                        if (double.IsNaN(outerHeight) || outerHeight <= 0)
                            return (false, actualInches, "resized outer diameter is invalid");

                        Point3d oldStart = pipe.StartPoint;
                        Point3d oldEnd = pipe.EndPoint;
                        double centerElevation = groundElevation - CoverToTop - outerHeight / 2.0;
                        pipe.StartPoint = new Point3d(oldStart.X, oldStart.Y, centerElevation);
                        pipe.EndPoint = new Point3d(oldEnd.X, oldEnd.Y, centerElevation);

                        actualInches = pipe.InnerDiameterOrWidth * 12.0;
                        if (double.IsNaN(actualInches) ||
                            System.Math.Abs(actualInches - SmallLineInches) > 0.001)
                            return (false, actualInches, "diameter changed during elevation reset");

                        double actualTop =
                            (pipe.StartPoint.Z + pipe.EndPoint.Z) / 2.0 +
                            pipe.OuterHeight / 2.0;
                        if (System.Math.Abs(actualTop - (groundElevation - CoverToTop)) > 0.0001)
                            return (false, actualInches, "top-of-pipe elevation read-back failed");

                        resizeTransaction.Commit();
                        return (true, actualInches, "");
                    }
                    catch (System.Exception exception)
                    {
                        return (false, actualInches,
                            exception.Message.Replace("\r", " ").Replace("\n", " "));
                    }
                }
            }

            (string Description, string Category, double Diameter, bool Verify) DescribeUtility(
                string layer, string communicationDescription)
            {
                string name = layer.Substring(layer.LastIndexOf('|') + 1).ToUpperInvariant();
                string category;
                string description;
                bool main = true;
                bool gas = false;

                if (name.StartsWith("V-UNDRGND ELECTRIC-STRC"))
                    return ("EXIST. UNDERGROUND ELECTRIC LINE", "STRUCTURE-SKIP", DefaultPipeInches / 12.0, false);

                if (name.StartsWith("V-STRM-PIPE")) { category = "STORM"; description = "STORM MAIN"; }
                else if (name.StartsWith("V-SSWR-PIPE")) { category = "SEWER"; description = "SEWER MAIN"; }
                else if (name.StartsWith("V-WATR-PIPE")) { category = "WATER"; description = "WATER MAIN"; }
                else if (name.StartsWith("V-FM")) { category = "FORCE"; description = "FORCE MAIN"; }
                else if (name.StartsWith("V-GAS-ABANDON-FPU")) { category = "GAS-FPU-ABANDON"; description = "FPU NATURAL GAS MAIN TO BE PLACED OUT OF SERVICE"; gas = true; }
                else if (name.StartsWith("V-GAS-REMAIN-FPU")) { category = "GAS-FPU-REMAIN"; description = "FPU NATURAL GAS MAIN TO REMAIN"; gas = true; }
                else if (name.StartsWith("V-FIBER-OPTIC") || name.StartsWith("V-FIBER OPTIC")) { category = "FIBER"; description = "FIBER OPTIC LINE"; main = false; }
                else if (name.StartsWith("V-AT&T")) { category = "ATT"; description = "AT&T LINE"; main = false; }
                else if (name.StartsWith("V-COMM")) { category = "COMM"; description = communicationDescription; main = false; }
                else if (name.StartsWith("V-POWR")) { category = "POWER"; description = "FPL LINE"; main = false; }
                else if (name.StartsWith("V-UNDRGND ELECTRIC") || name.StartsWith("V-UNDRGND ELECT")) { category = "UNDERGROUND-ELECTRIC"; description = "UNDERGROUND ELECTRIC LINE"; main = false; }
                else if (name.StartsWith("V-UNK UTILITY-01") || name.StartsWith("V-UNK UTILITY")) { category = "UNKNOWN-UTILITY"; description = "UNKNOWN UTILITY"; main = false; }
                else return ("", "", 0, false);

                System.Text.RegularExpressions.Match sizeMatch =
                    System.Text.RegularExpressions.Regex.Match(name, @"(?:^|-)(\d+(?:\.\d+)?)IN(?:-|$)");
                bool hasSize = sizeMatch.Success;
                double inches = IsTwoInchLayer(name)
                    ? DefaultPipeInches
                    : hasSize
                        ? double.Parse(sizeMatch.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)
                        : DefaultPipeInches;
                if (inches <= 0) return ("", "", 0, false);

                string material = "";
                if (gas && hasSize)
                {
                    System.Text.RegularExpressions.Match materialMatch =
                        System.Text.RegularExpressions.Regex.Match(name, @"\d+(?:\.\d+)?IN-(STEEL|PE)(?:-|$)");
                    if (materialMatch.Success)
                        material = materialMatch.Groups[1].Value == "STEEL" ? "COATED STEEL" : "PE";
                }

                string detail = hasSize
                    ? inches.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + "\" "
                    : "";
                if (material.Length > 0) detail += material + " ";

                if (category == "GAS-FPU-ABANDON")
                    description = "FPU " + detail + "NATURAL GAS MAIN TO BE PLACED OUT OF SERVICE";
                else if (category == "GAS-FPU-REMAIN")
                    description = "FPU " + detail + "NATURAL GAS MAIN TO REMAIN";
                else if (category == "GAS-ABANDONED")
                    description = "ABANDONED " + detail + "NATURAL GAS MAIN";
                else if (main)
                    description = detail + description;

                return ("EXIST. " + description, category, inches / 12.0,
                    main && (!hasSize || (gas && material.Length == 0)));
            }

            string ExistingCategory(string description)
            {
                string text = description.ToUpperInvariant();
                if (text.Contains("STORM MAIN")) return "STORM";
                if (text.Contains("SEWER MAIN")) return "SEWER";
                if (text.Contains("WATER MAIN")) return "WATER";
                if (text.Contains("FORCE MAIN")) return "FORCE";
                if (text.Contains("TO BE PLACED OUT OF SERVICE")) return "GAS-FPU-ABANDON";
                if (text.Contains("NATURAL GAS MAIN TO REMAIN")) return "GAS-FPU-REMAIN";
                if (text.Contains("ABANDONED") && text.Contains("NATURAL GAS MAIN")) return "GAS-ABANDONED";
                if (text.Contains("FIBER OPTIC LINE")) return "FIBER";
                if (text.Contains("AT&T LINE")) return "ATT";
                if (text.Contains("FPL LINE")) return "POWER";
                if (text.Contains("UNDERGROUND ELECTRIC LINE")) return "UNDERGROUND-ELECTRIC";
                if (text.Contains("UNKNOWN UTILITY")) return "UNKNOWN-UTILITY";
                return "";
            }

            void AppendPlanSegment(
                Curve curve, Matrix3d transform, double startParameter, double endParameter,
                Point3d start, Point3d end, int depth, System.Collections.Generic.List<Point2d> vertices)
            {
                double middleParameter = (startParameter + endParameter) / 2.0;
                Point3d middle = curve.GetPointAtParameter(middleParameter).TransformBy(transform);
                Point2d a = new Point2d(start.X, start.Y);
                Point2d b = new Point2d(end.X, end.Y);
                Point2d m = new Point2d(middle.X, middle.Y);

                double dx = b.X - a.X;
                double dy = b.Y - a.Y;
                double lengthSquared = dx * dx + dy * dy;
                double fraction = lengthSquared > 0
                    ? System.Math.Max(0, System.Math.Min(1,
                        ((m.X - a.X) * dx + (m.Y - a.Y) * dy) / lengthSquared))
                    : 0;
                double errorX = m.X - a.X - fraction * dx;
                double errorY = m.Y - a.Y - fraction * dy;

                if (depth < 16 &&
                    (depth < 2 || errorX * errorX + errorY * errorY > 0.000025))
                {
                    AppendPlanSegment(curve, transform, startParameter, middleParameter,
                        start, middle, depth + 1, vertices);
                    AppendPlanSegment(curve, transform, middleParameter, endParameter,
                        middle, end, depth + 1, vertices);
                }
                else if (vertices.Count == 0 || vertices[vertices.Count - 1].GetDistanceTo(b) > 0.000001)
                {
                    vertices.Add(b);
                }
            }

            Polyline PlanCurve(Autodesk.AutoCAD.DatabaseServices.Entity source, Matrix3d transform)
            {
                Curve curve = source as Curve;
                if (curve == null ||
                    (!(source is Line) && !(source is Arc) && !(source is Polyline) &&
                     !(source is Polyline2d) && !(source is Polyline3d) && !(source is Spline)))
                    return null;

                double firstParameter = curve.StartParam;
                double lastParameter = curve.EndParam;
                if (lastParameter <= firstParameter) return null;

                System.Collections.Generic.List<Point2d> vertices = new System.Collections.Generic.List<Point2d>();
                Point3d first = curve.GetPointAtParameter(firstParameter).TransformBy(transform);
                vertices.Add(new Point2d(first.X, first.Y));

                int divisions = source is Spline ? 32 : 0;
                double parameter = firstParameter;
                while (parameter < lastParameter - 0.000000001)
                {
                    double next = divisions > 0
                        ? System.Math.Min(lastParameter, parameter + (lastParameter - firstParameter) / divisions)
                        : System.Math.Min(lastParameter, System.Math.Floor(parameter + 0.000000001) + 1.0);
                    if (next <= parameter) next = lastParameter;

                    Point3d start = curve.GetPointAtParameter(parameter).TransformBy(transform);
                    Point3d end = curve.GetPointAtParameter(next).TransformBy(transform);
                    if (source is Line)
                    {
                        Point2d end2d = new Point2d(end.X, end.Y);
                        if (vertices[vertices.Count - 1].GetDistanceTo(end2d) > 0.000001)
                            vertices.Add(end2d);
                    }
                    else
                    {
                        AppendPlanSegment(curve, transform, parameter, next, start, end, 0, vertices);
                    }
                    parameter = next;
                }

                bool closed = false;
                if (source is Polyline lightweight) closed = lightweight.Closed;
                else if (source is Polyline2d old2d) closed = old2d.Closed;
                else if (source is Polyline3d old3d) closed = old3d.Closed;
                else if (source is Spline spline) closed = spline.Closed;

                if (closed && vertices.Count > 2 &&
                    vertices[0].GetDistanceTo(vertices[vertices.Count - 1]) < 0.000001)
                    vertices.RemoveAt(vertices.Count - 1);
                if (vertices.Count < 2) return null;

                Polyline plan = new Polyline();
                for (int i = 0; i < vertices.Count; i++)
                    plan.AddVertexAt(i, vertices[i], 0, 0, 0);
                plan.Closed = closed;
                return plan;
            }

            Point2d ClosestOnSegment(Point2d point, Point2d a, Point2d b)
            {
                double dx = b.X - a.X;
                double dy = b.Y - a.Y;
                double lengthSquared = dx * dx + dy * dy;
                double fraction = lengthSquared > 0
                    ? System.Math.Max(0, System.Math.Min(1,
                        ((point.X - a.X) * dx + (point.Y - a.Y) * dy) / lengthSquared))
                    : 0;
                return new Point2d(a.X + fraction * dx, a.Y + fraction * dy);
            }

            bool[] PickNumbers(string input, int count, bool[] defaults)
            {
                if (string.IsNullOrWhiteSpace(input)) return defaults;
                bool[] picked = new bool[count];
                if (input.Trim().Equals("ALL", System.StringComparison.OrdinalIgnoreCase))
                {
                    for (int i = 0; i < count; i++) picked[i] = true;
                    return picked;
                }
                foreach (string token in input.Split(new[] { ',' }))
                {
                    int number;
                    if (!int.TryParse(token.Trim(), out number) || number < 1 || number > count)
                        return null;
                    picked[number - 1] = true;
                }
                return picked;
            }

            void ScanDefinition(
                Transaction tr, ObjectId definitionId, Matrix3d transform,
                string xrefPath, string rootXref, string inheritedLayer,
                string communicationDescription,
                System.Collections.Generic.Dictionary<int, Polyline> alignmentPlans,
                System.Collections.Generic.List<ObjectId> alignmentIds,
                System.Collections.Generic.List<CrossingItem> candidates,
                System.Collections.Generic.SortedDictionary<string, int> layerCounts,
                System.Collections.Generic.List<string> unsupported,
                System.Collections.Generic.HashSet<ObjectId> ancestors)
            {
                if (!ancestors.Add(definitionId)) return;
                try
                {
                    BlockTableRecord definition =
                        (BlockTableRecord)tr.GetObject(definitionId, OpenMode.ForRead);

                    foreach (ObjectId sourceId in definition)
                    {
                        Autodesk.AutoCAD.DatabaseServices.Entity source =
                            tr.GetObject(sourceId, OpenMode.ForRead) as Autodesk.AutoCAD.DatabaseServices.Entity;
                        if (source == null) continue;

                        BlockReference nested = source as BlockReference;
                        if (nested != null)
                        {
                            BlockTableRecord nestedDefinition =
                                (BlockTableRecord)tr.GetObject(nested.BlockTableRecord, OpenMode.ForRead);
                            if (nestedDefinition.IsUnloaded) continue;
                            string nestedPath = nestedDefinition.IsFromExternalReference
                                ? xrefPath + "|" + nestedDefinition.Name
                                : xrefPath;
                            string blockLayer = nested.Layer;
                            if (blockLayer.Equals("0", System.StringComparison.OrdinalIgnoreCase) &&
                                !string.IsNullOrEmpty(inheritedLayer))
                                blockLayer = inheritedLayer;
                            ScanDefinition(tr, nested.BlockTableRecord,
                                transform * nested.BlockTransform, nestedPath, rootXref, blockLayer,
                                communicationDescription,
                                alignmentPlans, alignmentIds, candidates, layerCounts, unsupported, ancestors);
                            continue;
                        }

                        string effectiveLayer = source.Layer;
                        if (effectiveLayer.Equals("0", System.StringComparison.OrdinalIgnoreCase) &&
                            !string.IsNullOrEmpty(inheritedLayer))
                            effectiveLayer = inheritedLayer;
                        string layer = effectiveLayer.Substring(effectiveLayer.LastIndexOf('|') + 1);
                        (string Description, string Category, double Diameter, bool Verify) utility =
                            DescribeUtility(layer, communicationDescription);
                        if (utility.Description.Length == 0) continue;

                        if (!layerCounts.ContainsKey(layer)) layerCounts[layer] = 0;
                        layerCounts[layer]++;

                        string identity = xrefPath + " | " + source.Handle.ToString() + " | " + layer;
                        string objectType = source.GetType().Name;
                        string issue = "";
                        Polyline utilityPlan = null;

                        if (utility.Category == "STRUCTURE-SKIP")
                        {
                            issue = "STRUCTURE LAYER SKIPPED";
                        }
                        else if (!(source is Line) && !(source is Arc) && !(source is Polyline) &&
                            !(source is Polyline2d) && !(source is Polyline3d) && !(source is Spline))
                        {
                            issue = "unsupported object type";
                        }
                        else
                        {
                            try { utilityPlan = PlanCurve(source, transform); }
                            catch (Autodesk.AutoCAD.Runtime.Exception)
                            {
                                issue = "plan geometry could not be sampled";
                            }
                            if (utilityPlan == null && issue.Length == 0)
                                issue = "no usable plan geometry";
                        }

                        if (issue.Length > 0)
                        {
                            unsupported.Add(identity + " | " + objectType + " | " + issue);
                            foreach (System.Collections.Generic.KeyValuePair<int, Polyline> entry in alignmentPlans)
                            {
                                Alignment affectedAlignment =
                                    (Alignment)tr.GetObject(alignmentIds[entry.Key], OpenMode.ForRead);
                                candidates.Add(new CrossingItem {
                                    AlignmentName = affectedAlignment.Name,
                                    XrefName = xrefPath,
                                    RootXrefName = rootXref,
                                    Handle = source.Handle.ToString(),
                                    Layer = layer,
                                    ObjectType = objectType,
                                    Description = utility.Description,
                                    Category = utility.Category,
                                    Unprocessable = true,
                                    DiagnosticReason = issue
                                });
                            }
                            continue;
                        }

                        using (utilityPlan)
                        {
                            foreach (System.Collections.Generic.KeyValuePair<int, Polyline> entry in alignmentPlans)
                            {
                                Alignment alignment =
                                    (Alignment)tr.GetObject(alignmentIds[entry.Key], OpenMode.ForRead);
                                Polyline alignmentPlan = entry.Value;
                                int recordsBefore = candidates.Count;
                                bool crossed = false;
                                double nearestDistance = double.MaxValue;
                                Point2d nearestAlignmentPoint = new Point2d();

                                int utilitySegments = utilityPlan.Closed
                                    ? utilityPlan.NumberOfVertices
                                    : utilityPlan.NumberOfVertices - 1;
                                int alignmentSegments = alignmentPlan.Closed
                                    ? alignmentPlan.NumberOfVertices
                                    : alignmentPlan.NumberOfVertices - 1;

                                for (int u = 0; u < utilitySegments; u++)
                                {
                                    Point2d p = utilityPlan.GetPoint2dAt(u);
                                    Point2d q = utilityPlan.GetPoint2dAt(
                                        (u + 1) % utilityPlan.NumberOfVertices);
                                    double ux = q.X - p.X;
                                    double uy = q.Y - p.Y;
                                    if (ux * ux + uy * uy < 0.000000000001) continue;

                                    for (int a = 0; a < alignmentSegments; a++)
                                    {
                                        Point2d r = alignmentPlan.GetPoint2dAt(a);
                                        Point2d s = alignmentPlan.GetPoint2dAt(
                                            (a + 1) % alignmentPlan.NumberOfVertices);
                                        double ax = s.X - r.X;
                                        double ay = s.Y - r.Y;
                                        if (ax * ax + ay * ay < 0.000000000001) continue;

                                        double denominator = ux * ay - uy * ax;
                                        if (System.Math.Abs(denominator) > 0.0000000001)
                                        {
                                            double rx = r.X - p.X;
                                            double ry = r.Y - p.Y;
                                            double t = (rx * ay - ry * ax) / denominator;
                                            double v = (rx * uy - ry * ux) / denominator;

                                            if (t >= -0.00000001 && t <= 1.00000001 &&
                                                v >= -0.00000001 && v <= 1.00000001)
                                            {
                                                Point2d intersection =
                                                    new Point2d(p.X + t * ux, p.Y + t * uy);
                                                double station = 0;
                                                double offset = 0;
                                                try
                                                {
                                                    alignment.StationOffset(
                                                        intersection.X, intersection.Y,
                                                        ref station, ref offset);
                                                }
                                                catch (Autodesk.AutoCAD.Runtime.Exception) { continue; }
                                                if (System.Math.Abs(offset) > 0.03) continue;

                                                bool repeated = false;
                                                foreach (CrossingItem previous in candidates)
                                                {
                                                    if (previous.Intersected && previous.HasStation &&
                                                        !previous.NearMiss &&
                                                        previous.AlignmentName.Equals(
                                                            alignment.Name, System.StringComparison.OrdinalIgnoreCase) &&
                                                        previous.XrefName.Equals(
                                                            xrefPath, System.StringComparison.OrdinalIgnoreCase) &&
                                                        previous.Handle.Equals(
                                                            source.Handle.ToString(), System.StringComparison.OrdinalIgnoreCase) &&
                                                        System.Math.Abs(previous.Station - station) < 0.01)
                                                    {
                                                        repeated = true;
                                                        break;
                                                    }
                                                }
                                                crossed = true;
                                                if (repeated) continue;

                                                Vector3d direction =
                                                    new Vector3d(ux, uy, 0).GetNormal();
                                                candidates.Add(new CrossingItem {
                                                    AlignmentName = alignment.Name,
                                                    XrefName = xrefPath,
                                                    RootXrefName = rootXref,
                                                    Handle = source.Handle.ToString(),
                                                    Layer = layer,
                                                    Description = utility.Description,
                                                    Category = utility.Category,
                                                    Diameter = utility.Diameter,
                                                    Station = station,
                                                    Center = new Point3d(intersection.X, intersection.Y, 0),
                                                    Direction = direction,
                                                    Verify = utility.Verify,
                                                    ObjectType = objectType,
                                                    Intersected = true,
                                                    HasStation = true
                                                });
                                                continue;
                                            }
                                        }

                                        Point2d onAlignment = ClosestOnSegment(p, r, s);
                                        double distance = p.GetDistanceTo(onAlignment);
                                        if (distance < nearestDistance)
                                        {
                                            nearestDistance = distance;
                                            nearestAlignmentPoint = onAlignment;
                                        }

                                        onAlignment = ClosestOnSegment(q, r, s);
                                        distance = q.GetDistanceTo(onAlignment);
                                        if (distance < nearestDistance)
                                        {
                                            nearestDistance = distance;
                                            nearestAlignmentPoint = onAlignment;
                                        }

                                        Point2d onUtility = ClosestOnSegment(r, p, q);
                                        distance = r.GetDistanceTo(onUtility);
                                        if (distance < nearestDistance)
                                        {
                                            nearestDistance = distance;
                                            nearestAlignmentPoint = r;
                                        }

                                        onUtility = ClosestOnSegment(s, p, q);
                                        distance = s.GetDistanceTo(onUtility);
                                        if (distance < nearestDistance)
                                        {
                                            nearestDistance = distance;
                                            nearestAlignmentPoint = s;
                                        }
                                    }
                                }

                                if (!crossed && nearestDistance <= NearMissDistance &&
                                    nearestDistance > 0.000001)
                                {
                                    double station = 0;
                                    double offset = 0;
                                    try
                                    {
                                        alignment.StationOffset(
                                            nearestAlignmentPoint.X, nearestAlignmentPoint.Y,
                                            ref station, ref offset);
                                        candidates.Add(new CrossingItem {
                                            AlignmentName = alignment.Name,
                                            XrefName = xrefPath,
                                            RootXrefName = rootXref,
                                            Handle = source.Handle.ToString(),
                                            Layer = layer,
                                            Description = utility.Description,
                                            Category = utility.Category,
                                            Station = station,
                                            NearMiss = true,
                                            Verify = utility.Verify,
                                            ObjectType = objectType,
                                            HasStation = true,
                                            DiagnosticReason = "within " + NearMissDistance.ToString("0.###", SettingsCulture) + " ft of alignment; no plan intersection"
                                        });
                                    }
                                    catch (Autodesk.AutoCAD.Runtime.Exception) { }
                                }

                                if (!crossed && candidates.Count == recordsBefore)
                                {
                                    candidates.Add(new CrossingItem {
                                        AlignmentName = alignment.Name,
                                        XrefName = xrefPath,
                                        RootXrefName = rootXref,
                                        Handle = source.Handle.ToString(),
                                        Layer = layer,
                                        ObjectType = objectType,
                                        Description = utility.Description,
                                        Category = utility.Category,
                                        NoIntersection = true,
                                        DiagnosticReason = "no qualifying plan intersection or near miss"
                                    });
                                }
                            }
                        }
                    }
                }
                finally
                {
                    ancestors.Remove(definitionId);
                }
            }

            // ======================= 1. PROMPTS: RESIZE AND COMM DESCRIPTION =======================
            PromptKeywordOptions resizeExistingPrompt = new PromptKeywordOptions(
                "\nResize existing crossings on " + SmallTxt + "-inch layers? [Yes/No] <" + (DefaultResizeExisting ? "Yes" : "No") + ">: ");
            resizeExistingPrompt.Keywords.Add("Yes");
            resizeExistingPrompt.Keywords.Add("No");
            resizeExistingPrompt.Keywords.Default = DefaultResizeExisting ? "Yes" : "No";
            resizeExistingPrompt.AllowNone = true;
            var resizeExistingAnswer = AskKeywords(resizeExistingPrompt);
            if (resizeExistingAnswer.Status == PromptStatus.Cancel) return "";
            bool resizeExistingCrossings =
                resizeExistingAnswer.Status == PromptStatus.None
                    ? DefaultResizeExisting
                    : resizeExistingAnswer.Status == PromptStatus.OK &&
                      resizeExistingAnswer.StringResult.Equals(
                          "Yes", System.StringComparison.OrdinalIgnoreCase);

            PromptStringOptions communicationPrompt = new PromptStringOptions(
                "\nV-COMM description after EXIST. <" + DefaultCommDescription + ">: ");
            communicationPrompt.AllowSpaces = true;
            communicationPrompt.DefaultValue = DefaultCommDescription;
            communicationPrompt.UseDefaultValue = true;
            var communicationAnswer = AskString(communicationPrompt);
            if (communicationAnswer.Status == PromptStatus.Cancel) return "";
            string communicationDescription = string.IsNullOrWhiteSpace(communicationAnswer.StringResult)
                ? DefaultCommDescription
                : communicationAnswer.StringResult.Trim();
            if (communicationDescription.StartsWith(
                    "EXIST.", System.StringComparison.OrdinalIgnoreCase))
                communicationDescription = communicationDescription.Substring(6).Trim();
            if (communicationDescription.Length == 0)
                communicationDescription = DefaultCommDescription;

            int twoInchCreated = 0;
            int existingResized = 0;
            int resizeFailures = 0;
            System.Collections.Generic.List<string> twoInchResizeLog =
                new System.Collections.Generic.List<string>();

            System.Text.StringBuilder report = new System.Text.StringBuilder();
            System.Globalization.CultureInfo culture = System.Globalization.CultureInfo.InvariantCulture;
            System.Collections.Generic.List<CrossingItem> candidates =
                new System.Collections.Generic.List<CrossingItem>();
            System.Collections.Generic.SortedDictionary<string, int> layerCounts =
                new System.Collections.Generic.SortedDictionary<string, int>(
                    System.StringComparer.OrdinalIgnoreCase);
            System.Collections.Generic.SortedDictionary<string, int> layerCreated =
                new System.Collections.Generic.SortedDictionary<string, int>(
                    System.StringComparer.OrdinalIgnoreCase);
            System.Collections.Generic.List<string> unsupported =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.List<string> smallPartDifferences =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.List<string> inexactPartDifferences =
                new System.Collections.Generic.List<string>();
            System.Collections.Generic.List<string> noCatalogPartDifferences =
                new System.Collections.Generic.List<string>();

            // ======================= 2. PICK NETWORK, XREFS, ALIGNMENTS AND SURFACE =======================
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                System.Collections.Generic.List<ObjectId> networkIds =
                    new System.Collections.Generic.List<ObjectId>();
                foreach (ObjectId id in civilDoc.GetPipeNetworkIds()) networkIds.Add(id);

                ed.WriteMessage("\nPipe networks:");
                for (int i = 0; i < networkIds.Count; i++)
                {
                    Network network = (Network)tr.GetObject(networkIds[i], OpenMode.ForRead);
                    ed.WriteMessage("\n  {0}: {1}", i + 1, network.Name);
                }
                ed.WriteMessage("\n  0: Create " + NewNetworkName);

                PromptStringOptions networkPrompt =
                    new PromptStringOptions("\nNetwork number [default 0]: ");
                networkPrompt.DefaultValue = "0";
                networkPrompt.UseDefaultValue = true;
                if (!PromptForAnswers)
                {
                    // Prompt User off: use the existing NewNetworkName network if there is one, otherwise create it (0)
                    for (int i = 0; i < networkIds.Count; i++)
                        if (((Network)tr.GetObject(networkIds[i], OpenMode.ForRead)).Name.Equals(
                                NewNetworkName, System.StringComparison.OrdinalIgnoreCase))
                            networkPrompt.DefaultValue = (i + 1).ToString(culture);
                }
                var networkAnswer = AskString(networkPrompt);
                if (networkAnswer.Status == PromptStatus.Cancel) return "";
                int networkNumber = 0;
                if (!string.IsNullOrWhiteSpace(networkAnswer.StringResult) &&
                    (!int.TryParse(networkAnswer.StringResult.Trim(), out networkNumber) ||
                     networkNumber < 0 || networkNumber > networkIds.Count))
                    return "Invalid network number.";

                BlockTable blockTable =
                    (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                BlockTableRecord modelSpace =
                    (BlockTableRecord)tr.GetObject(blockTable[BlockTableRecord.ModelSpace],
                        OpenMode.ForRead);
                System.Collections.Generic.List<ObjectId> xrefReferences =
                    new System.Collections.Generic.List<ObjectId>();
                System.Collections.Generic.List<string> xrefNames =
                    new System.Collections.Generic.List<string>();

                foreach (ObjectId id in modelSpace)
                {
                    BlockReference reference =
                        tr.GetObject(id, OpenMode.ForRead) as BlockReference;
                    if (reference == null) continue;
                    BlockTableRecord definition =
                        (BlockTableRecord)tr.GetObject(reference.BlockTableRecord, OpenMode.ForRead);
                    if (!definition.IsFromExternalReference || definition.IsUnloaded) continue;
                    xrefReferences.Add(id);
                    xrefNames.Add(definition.Name);
                }

                if (xrefReferences.Count == 0) return "No loaded xref attachments were found.";

                bool[] defaultXrefs = new bool[xrefReferences.Count];
                ed.WriteMessage("\nLoaded xref attachments (nested contents are scanned recursively):");
                string defaultXrefNumbers = "";
                for (int i = 0; i < xrefReferences.Count; i++)
                {
                    defaultXrefs[i] = StartsWithAny(xrefNames[i], DefaultXrefPrefixes);
                    if (defaultXrefs[i])
                        defaultXrefNumbers +=
                            (defaultXrefNumbers.Length > 0 ? "," : "") + (i + 1).ToString(culture);
                    ed.WriteMessage("\n  {0}: {1}{2}",
                        i + 1, xrefNames[i], defaultXrefs[i] ? " [default]" : "");
                }

                PromptStringOptions xrefPrompt = new PromptStringOptions(
                    "\nXrefs to scan (numbers separated by commas, or ALL; Enter = defaults): ");
                if (defaultXrefNumbers.Length > 0)
                {
                    xrefPrompt.DefaultValue = defaultXrefNumbers;
                    xrefPrompt.UseDefaultValue = true;
                }
                var xrefAnswer = AskString(xrefPrompt);
                if (xrefAnswer.Status == PromptStatus.Cancel) return "";
                bool[] selectedXrefs =
                    PickNumbers(xrefAnswer.StringResult, xrefReferences.Count, defaultXrefs);
                if (selectedXrefs == null) return "Invalid xref selection.";

                System.Collections.Generic.List<int> selectedIndices =
                    new System.Collections.Generic.List<int>();
                for (int i = 0; i < selectedXrefs.Length; i++)
                    if (selectedXrefs[i]) selectedIndices.Add(i);
                if (selectedIndices.Count == 0) return "No xrefs selected.";

                int defaultPriority = selectedIndices[0];
                foreach (int index in selectedIndices)
                {
                    if (PriorityXrefPrefix.Length > 0 && xrefNames[index].StartsWith(
                        PriorityXrefPrefix, System.StringComparison.OrdinalIgnoreCase))
                    {
                        defaultPriority = index;
                        break;
                    }
                }

                PromptStringOptions priorityPrompt = new PromptStringOptions(
                    "\nPriority xref number [default " +
                    (defaultPriority + 1).ToString(culture) + ", " +
                    xrefNames[defaultPriority] + "]: ");
                priorityPrompt.DefaultValue = (defaultPriority + 1).ToString(culture);
                priorityPrompt.UseDefaultValue = true;
                var priorityAnswer = AskString(priorityPrompt);
                if (priorityAnswer.Status == PromptStatus.Cancel) return "";

                int priorityIndex = defaultPriority;
                if (!string.IsNullOrWhiteSpace(priorityAnswer.StringResult))
                {
                    int entered;
                    if (!int.TryParse(priorityAnswer.StringResult.Trim(), out entered) ||
                        entered < 1 || entered > selectedXrefs.Length ||
                        !selectedXrefs[entered - 1])
                        return "Priority must be a selected xref.";
                    priorityIndex = entered - 1;
                }

                System.Collections.Generic.List<ObjectId> alignmentIds =
                    new System.Collections.Generic.List<ObjectId>();
                foreach (ObjectId id in civilDoc.GetAlignmentIds()) alignmentIds.Add(id);
                if (alignmentIds.Count == 0) return "No alignments were found.";

                ed.WriteMessage("\nAlignments:");
                bool[] allAlignments = new bool[alignmentIds.Count];
                for (int i = 0; i < alignmentIds.Count; i++)
                {
                    allAlignments[i] = true;
                    Alignment alignment =
                        (Alignment)tr.GetObject(alignmentIds[i], OpenMode.ForRead);
                    ed.WriteMessage("\n  {0}: {1}", i + 1, alignment.Name);
                }

                PromptStringOptions alignmentPrompt = new PromptStringOptions(
                    "\nAlignments (numbers separated by commas, or ALL; Enter = all): ");
                alignmentPrompt.DefaultValue = "ALL";
                alignmentPrompt.UseDefaultValue = true;
                var alignmentAnswer = AskString(alignmentPrompt);
                if (alignmentAnswer.Status == PromptStatus.Cancel) return "";
                bool[] selectedAlignments =
                    PickNumbers(alignmentAnswer.StringResult, alignmentIds.Count, allAlignments);
                if (selectedAlignments == null) return "Invalid alignment selection.";

                bool hasAlignment = false;
                foreach (bool selected in selectedAlignments) hasAlignment |= selected;
                if (!hasAlignment) return "No alignments selected.";

                System.Collections.Generic.List<ObjectId> surfaceIds =
                    new System.Collections.Generic.List<ObjectId>();
                foreach (ObjectId id in civilDoc.GetSurfaceIds()) surfaceIds.Add(id);
                if (surfaceIds.Count == 0) return "No existing-ground surface was found.";

                int defaultSurface = 0;
                ed.WriteMessage("\nSurfaces:");
                for (int i = 0; i < surfaceIds.Count; i++)
                {
                    Autodesk.Civil.DatabaseServices.Surface surface =
                        (Autodesk.Civil.DatabaseServices.Surface)tr.GetObject(
                            surfaceIds[i], OpenMode.ForRead);
                    string upperName = surface.Name.ToUpperInvariant();
                    if (upperName.Contains("EXIST") || upperName == "EG") defaultSurface = i;
                    ed.WriteMessage("\n  {0}: {1}", i + 1, surface.Name);
                }

                PromptStringOptions surfacePrompt = new PromptStringOptions(
                    "\nExisting-ground surface number [default " +
                    (defaultSurface + 1).ToString(culture) + "]: ");
                surfacePrompt.DefaultValue = (defaultSurface + 1).ToString(culture);
                surfacePrompt.UseDefaultValue = true;
                var surfaceAnswer = AskString(surfacePrompt);
                if (surfaceAnswer.Status == PromptStatus.Cancel) return "";

                int surfaceNumber = defaultSurface;
                if (!string.IsNullOrWhiteSpace(surfaceAnswer.StringResult))
                {
                    int entered;
                    if (!int.TryParse(surfaceAnswer.StringResult.Trim(), out entered) ||
                        entered < 1 || entered > surfaceIds.Count)
                        return "Invalid surface number.";
                    surfaceNumber = entered - 1;
                }
                Autodesk.Civil.DatabaseServices.Surface ground =
                    (Autodesk.Civil.DatabaseServices.Surface)tr.GetObject(
                        surfaceIds[surfaceNumber], OpenMode.ForRead);

                // ======================= 3. SCAN XREFS FOR CROSSINGS =======================
                System.Collections.Generic.Dictionary<int, Polyline> alignmentPlans =
                    new System.Collections.Generic.Dictionary<int, Polyline>();
                for (int a = 0; a < alignmentIds.Count; a++)
                {
                    if (!selectedAlignments[a]) continue;
                    Alignment alignment =
                        (Alignment)tr.GetObject(alignmentIds[a], OpenMode.ForRead);
                    ObjectId polylineId = alignment.GetPolyline();
                    if (polylineId.IsNull) continue;
                    Polyline source =
                        (Polyline)tr.GetObject(polylineId, OpenMode.ForRead);
                    Polyline plan = PlanCurve(source, Matrix3d.Identity);
                    if (plan != null) alignmentPlans.Add(a, plan);
                }
                if (alignmentPlans.Count == 0) return "No selected alignment has usable plan geometry.";

                foreach (int index in selectedIndices)
                {
                    BlockReference reference =
                        (BlockReference)tr.GetObject(xrefReferences[index], OpenMode.ForRead);
                    ScanDefinition(
                        tr, reference.BlockTableRecord, reference.BlockTransform,
                        xrefNames[index], xrefNames[index], reference.Layer,
                        communicationDescription,
                        alignmentPlans, alignmentIds, candidates, layerCounts, unsupported,
                        new System.Collections.Generic.HashSet<ObjectId>());
                }
                foreach (Polyline plan in alignmentPlans.Values) plan.Dispose();

                candidates.Sort((left, right) => {
                    int comparison = string.Compare(
                        left.AlignmentName, right.AlignmentName,
                        System.StringComparison.OrdinalIgnoreCase);
                    if (comparison != 0) return comparison;
                    comparison = left.Station.CompareTo(right.Station);
                    if (comparison != 0) return comparison;
                    return string.Compare(
                        left.XrefName, right.XrefName,
                        System.StringComparison.OrdinalIgnoreCase);
                });

                // ======================= 4. READ EXISTING CROSSING PIPES =======================
                System.Collections.Generic.List<ExistingCrossing> existingPipes =
                    new System.Collections.Generic.List<ExistingCrossing>();
                if (networkNumber != 0)
                {
                    Network selectedNetwork =
                        (Network)tr.GetObject(networkIds[networkNumber - 1], OpenMode.ForRead);
                    foreach (ObjectId pipeId in selectedNetwork.GetPipeIds())
                    {
                        Pipe pipe = tr.GetObject(pipeId, OpenMode.ForRead) as Pipe;
                        if (pipe == null ||
                            !pipe.Name.StartsWith(CrossingPipePrefix, System.StringComparison.OrdinalIgnoreCase))
                            continue;

                        string existingCategory = ExistingCategory(pipe.Description);
                        if (pipe.Description.Equals(
                                "EXIST. " + communicationDescription,
                                System.StringComparison.OrdinalIgnoreCase) &&
                            existingCategory.Length == 0)
                            existingCategory = "COMM";

                        existingPipes.Add(new ExistingCrossing {
                            PipeId = pipeId,
                            Name = pipe.Name,
                            Category = existingCategory,
                            Midpoint = new Point3d(
                                (pipe.StartPoint.X + pipe.EndPoint.X) / 2.0,
                                (pipe.StartPoint.Y + pipe.EndPoint.Y) / 2.0, 0),
                            PartInnerInches = pipe.InnerDiameterOrWidth * 12.0
                        });
                    }
                }

                if (resizeExistingCrossings && existingPipes.Count > 0)
                {
                    System.Collections.Generic.Dictionary<string, string> sourceLayers =
                        new System.Collections.Generic.Dictionary<string, string>(
                            System.StringComparer.OrdinalIgnoreCase);

                    for (int index = 0; index < xrefReferences.Count; index++)
                    {
                        BlockReference reference =
                            (BlockReference)tr.GetObject(xrefReferences[index], OpenMode.ForRead);
                        IndexCrossingSourceLayers(
                            tr, reference.BlockTableRecord, xrefNames[index], reference.Layer,
                            sourceLayers, new System.Collections.Generic.HashSet<ObjectId>());
                    }

                    foreach (ExistingCrossing existing in existingPipes)
                    {
                        existing.SourceLayer = ResolveCrossingSourceLayer(
                            existing.Name, tr, alignmentIds, sourceLayers);

                        if (existing.SourceLayer.Length == 0)
                        {
                            twoInchResizeLog.Add(
                                "EXISTING RESIZE NOT CHECKED | " + existing.Name +
                                " | source layer could not be resolved from loaded xrefs");
                        }
                    }
                }

                // ======================= 5. TARGET NETWORK AND PARTS CATALOG =======================
                ObjectId partsListId = ObjectId.Null;
                Network target;
                if (networkNumber == 0)
                {
                    Autodesk.Civil.DatabaseServices.Styles.PartsListCollection lists =
                        civilDoc.Styles.PartsListSet;
                    foreach (ObjectId id in lists)
                    {
                        Autodesk.Civil.DatabaseServices.Styles.PartsList list =
                            (Autodesk.Civil.DatabaseServices.Styles.PartsList)tr.GetObject(
                                id, OpenMode.ForRead);
                        if (IsCrossingPartsList(list.Name))
                        {
                            partsListId = id;
                            break;
                        }
                    }
                    if (partsListId.IsNull)
                        return "Cannot create " + NewNetworkName + ": parts list " + FirstPartsListName() + " was not found.";

                    foreach (ObjectId id in networkIds)
                    {
                        Network existing =
                            (Network)tr.GetObject(id, OpenMode.ForRead);
                        if (existing.Name.Equals(
                            NewNetworkName, System.StringComparison.OrdinalIgnoreCase))
                            return NewNetworkName + " already exists. Select that network instead.";
                    }

                    string newName = NewNetworkName;
                    ObjectId createdNetworkId = Network.Create(civilDoc, ref newName);
                    target =
                        (Network)tr.GetObject(createdNetworkId, OpenMode.ForWrite);
                    target.PartsListId = partsListId;
                }
                else
                {
                    target =
                        (Network)tr.GetObject(networkIds[networkNumber - 1], OpenMode.ForWrite);
                    partsListId = target.PartsListId;
                    Autodesk.Civil.DatabaseServices.Styles.PartsList selectedList =
                        (Autodesk.Civil.DatabaseServices.Styles.PartsList)tr.GetObject(
                            partsListId, OpenMode.ForRead);
                    if (!IsCrossingPartsList(selectedList.Name))
                        return "The selected network must use the " + FirstPartsListName() + " parts list.";
                }

                Autodesk.Civil.DatabaseServices.Styles.PartsList parts =
                    (Autodesk.Civil.DatabaseServices.Styles.PartsList)tr.GetObject(
                        partsListId, OpenMode.ForRead);
                ObjectIdCollection families =
                    parts.GetPartFamilyIdsByDomain(DomainType.Pipe);

                System.Collections.Generic.List<CatalogPipeChoice> catalog =
                    new System.Collections.Generic.List<CatalogPipeChoice>();
                foreach (ObjectId familyId in families)
                {
                    Autodesk.Civil.DatabaseServices.Styles.PartFamily family =
                        (Autodesk.Civil.DatabaseServices.Styles.PartFamily)
                        tr.GetObject(familyId, OpenMode.ForRead);

                    for (int sizeIndex = 0; sizeIndex < family.PartSizeCount; sizeIndex++)
                    {
                        ObjectId sizeId = family[sizeIndex];
                        Autodesk.Civil.DatabaseServices.Styles.PartSize partSize =
                            (Autodesk.Civil.DatabaseServices.Styles.PartSize)
                            tr.GetObject(sizeId, OpenMode.ForRead);
                        string catalogName =
                            (family.Name + " " + family.Description + " " +
                             partSize.Name + " " + partSize.Description).ToUpperInvariant();
                        string material =
                            catalogName.Contains("PVC") || catalogName.Contains("POLYVINYL")
                                ? "PVC"
                                : catalogName.Contains("RCP") ||
                                  catalogName.Contains("CONCRETE")
                                    ? "RCP"
                                    : "";
                        if (material.Length == 0) continue;

                        ObjectId trialId = ObjectId.Null;
                        target.AddLinePipe(
                            familyId, sizeId,
                            new LineSegment3d(
                                new Point3d(0, 0, 0), new Point3d(10, 0, 0)),
                            ref trialId, false);
                        Pipe trial = (Pipe)tr.GetObject(trialId, OpenMode.ForWrite);
                        double innerHeight = trial.InnerHeight;
                        double outerHeight = trial.OuterHeight;
                        trial.Erase();

                        if (innerHeight <= 0 || outerHeight <= 0) continue;
                        catalog.Add(new CatalogPipeChoice {
                            FamilyId = familyId,
                            SizeId = sizeId,
                            Inches = innerHeight * 12.0,
                            OuterHeight = outerHeight,
                            Material = material
                        });
                    }
                }

                // ======================= 6. RESIZE EXISTING SMALL-LINE CROSSINGS (optional) =======================
                if (resizeExistingCrossings)
                {
                    foreach (ExistingCrossing existing in existingPipes)
                    {
                        if (!IsTwoInchLayer(existing.SourceLayer)) continue;

                        double groundElevation;
                        try
                        {
                            groundElevation = ground.FindElevationAtXY(
                                existing.Midpoint.X, existing.Midpoint.Y);
                        }
                        catch (Autodesk.AutoCAD.Runtime.Exception)
                        {
                            resizeFailures++;
                            twoInchResizeLog.Add(
                                "EXISTING RESIZE SKIPPED | " + existing.Name +
                                " | " + existing.SourceLayer +
                                " | PART INNER DIAMETER " +
                                existing.PartInnerInches.ToString("0.000", culture) +
                                "\" | intersection is outside the selected surface");
                            continue;
                        }

                        double originalInches = existing.PartInnerInches;
                        (bool Success, double ActualInches, string Reason) resizeResult =
                            TryResizeCrossingToTwoInches(existing.PipeId, groundElevation);
                        Pipe existingPipe =
                            (Pipe)tr.GetObject(existing.PipeId, OpenMode.ForRead);
                        existing.PartInnerInches = existingPipe.InnerDiameterOrWidth * 12.0;

                        if (resizeResult.Success)
                        {
                            existingResized++;
                            twoInchResizeLog.Add(
                                "EXISTING RESIZED | " + existing.Name +
                                " | " + existing.SourceLayer +
                                " | " + originalInches.ToString("0.000", culture) +
                                "\" -> " + existing.PartInnerInches.ToString("0.000", culture) +
                                "\" | PART INNER DIAMETER " +
                                existing.PartInnerInches.ToString("0.000", culture) +
                                "\" | top of pipe reset to " + CoverToTop.ToString("0.0", culture) + " ft below surface");
                        }
                        else
                        {
                            resizeFailures++;
                            System.Text.RegularExpressions.Match sourceHandle =
                                System.Text.RegularExpressions.Regex.Match(
                                    existing.Name,
                                    @"-(?<handle>[0-9A-F]+)-(?<station>-?\d+(?:\.\d+)?)$",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            string actualText = double.IsNaN(resizeResult.ActualInches)
                                ? "UNAVAILABLE"
                                : resizeResult.ActualInches.ToString("0.000", culture) + "\"";
                            twoInchResizeLog.Add(
                                "DIAMETER NOT SET " +
                                (sourceHandle.Success
                                    ? sourceHandle.Groups["handle"].Value
                                    : existing.Name) +
                                " " + actualText +
                                " | " + existing.Name +
                                " | " + existing.SourceLayer +
                                " | PART INNER DIAMETER " +
                                existing.PartInnerInches.ToString("0.000", culture) +
                                "\" | existing pipe unchanged | " + resizeResult.Reason);
                        }
                    }
                }

                // ======================= 7. CREATE NEW CROSSING PIPES =======================
                System.Collections.Generic.Dictionary<string, int[]> totals =
                    new System.Collections.Generic.Dictionary<string, int[]>(
                        System.StringComparer.OrdinalIgnoreCase);
                for (int a = 0; a < alignmentIds.Count; a++)
                {
                    if (!selectedAlignments[a]) continue;
                    Alignment alignment =
                        (Alignment)tr.GetObject(alignmentIds[a], OpenMode.ForRead);
                    totals[alignment.Name] = new int[4];
                }

                foreach (CrossingItem item in candidates)
                {
                    int[] counts = totals[item.AlignmentName];
                    string status = "";
                    string reason = item.DiagnosticReason ?? "";
                    string exactPrefix = CrossingPipePrefix + item.AlignmentName + "-" +
                                         item.XrefName + "-" + item.Handle + "-";

                    if (item.Unprocessable)
                    {
                        status = item.Category == "STRUCTURE-SKIP"
                            ? "STRUCTURE LAYER SKIPPED"
                            : "UNSUPPORTED TYPE";
                    }
                    else if (item.NoIntersection)
                    {
                        status = "SKIPPED";
                    }
                    else if (item.NearMiss)
                    {
                        status = "NEAR MISS";
                        counts[3]++;
                    }
                    else
                    {
                        Alignment alignment = null;
                        foreach (ObjectId alignmentId in alignmentIds)
                        {
                            Alignment candidateAlignment =
                                (Alignment)tr.GetObject(alignmentId, OpenMode.ForRead);
                            if (candidateAlignment.Name.Equals(
                                item.AlignmentName, System.StringComparison.OrdinalIgnoreCase))
                            {
                                alignment = candidateAlignment;
                                break;
                            }
                        }

                        foreach (ExistingCrossing prior in existingPipes)
                        {
                            if (!prior.Name.StartsWith(
                                exactPrefix, System.StringComparison.OrdinalIgnoreCase))
                                continue;

                            double priorStation;
                            bool haveStation = double.TryParse(
                                prior.Name.Substring(exactPrefix.Length),
                                System.Globalization.NumberStyles.Float,
                                culture, out priorStation);

                            if (haveStation &&
                                System.Math.Abs(priorStation - item.Station) <= DuplicateStationTolerance)
                            {
                                status = "SKIPPED";
                                item.PartInnerInches = prior.PartInnerInches;
                                reason = "existing pipe has the same alignment, xref path and source handle within " +
                                    DuplicateStationTolerance.ToString("0.###", culture) + " ft of station";
                                break;
                            }
                        }

                        if (status.Length == 0 &&
                            !item.RootXrefName.Equals(
                                xrefNames[priorityIndex],
                                System.StringComparison.OrdinalIgnoreCase))
                        {
                            foreach (CrossingItem priority in candidates)
                            {
                                if (priority.Intersected && priority.HasStation &&
                                    !priority.NearMiss &&
                                    priority.RootXrefName.Equals(
                                        xrefNames[priorityIndex],
                                        System.StringComparison.OrdinalIgnoreCase) &&
                                    priority.AlignmentName == item.AlignmentName &&
                                    priority.Category == item.Category &&
                                    System.Math.Abs(priority.Station - item.Station) <= DuplicateStationTolerance)
                                {
                                    status = "POSSIBLE DUPLICATE";
                                    reason = "same mapped target layer as priority xref " +
                                        priority.XrefName + " at station " +
                                        priority.Station.ToString("0.00", culture);
                                    break;
                                }
                            }

                            if (status.Length == 0)
                            {
                                string priorityPrefix =
                                    CrossingPipePrefix + item.AlignmentName + "-" +
                                    xrefNames[priorityIndex];
                                foreach (ExistingCrossing prior in existingPipes)
                                {
                                    if (!(prior.Name.StartsWith(
                                              priorityPrefix + "-",
                                              System.StringComparison.OrdinalIgnoreCase) ||
                                          prior.Name.StartsWith(
                                              priorityPrefix + "|",
                                              System.StringComparison.OrdinalIgnoreCase)) ||
                                        prior.Category != item.Category ||
                                        alignment == null)
                                        continue;

                                    double priorStation = 0;
                                    double priorOffset = 0;
                                    try
                                    {
                                        alignment.StationOffset(
                                            prior.Midpoint.X, prior.Midpoint.Y,
                                            ref priorStation, ref priorOffset);
                                        if (System.Math.Abs(priorStation - item.Station) <= DuplicateStationTolerance)
                                        {
                                            status = "POSSIBLE DUPLICATE";
                                            reason = "same mapped target layer as existing priority-xref pipe " +
                                                prior.Name + " at station " +
                                                priorStation.ToString("0.00", culture);
                                            break;
                                        }
                                    }
                                    catch (Autodesk.AutoCAD.Runtime.Exception) { }
                                }
                            }
                        }

                        if (status.Length == 0)
                        {
                            double groundElevation = 0;
                            try
                            {
                                groundElevation =
                                    ground.FindElevationAtXY(item.Center.X, item.Center.Y);
                            }
                            catch (Autodesk.AutoCAD.Runtime.Exception)
                            {
                                status = "SKIPPED";
                                reason = "intersection is outside the selected surface";
                            }

                            if (status.Length == 0)
                            {
                                CatalogPipeChoice chosen = null;
                                string partReason = "";
                                double requestedInches = item.Diameter * 12.0;

                                if (requestedInches <= DefaultPipeInches + 0.0001)
                                {
                                    foreach (CatalogPipeChoice choice in catalog)
                                    {
                                        if (choice.Material == "PVC" &&
                                            System.Math.Abs(choice.Inches - DefaultPipeInches) <= 0.02)
                                        {
                                            chosen = choice;
                                            break;
                                        }
                                    }
                                    if (chosen != null &&
                                        System.Math.Abs(requestedInches - chosen.Inches) > 0.02)
                                        partReason = SmallPartReason;
                                }
                                else
                                {
                                    foreach (CatalogPipeChoice choice in catalog)
                                    {
                                        if (System.Math.Abs(choice.Inches - requestedInches) > 0.02)
                                            continue;
                                        if (chosen == null ||
                                            (chosen.Material != "PVC" && choice.Material == "PVC"))
                                            chosen = choice;
                                    }

                                    if (chosen == null)
                                    {
                                        CatalogPipeChoice larger = null;
                                        CatalogPipeChoice smaller = null;
                                        foreach (CatalogPipeChoice choice in catalog)
                                        {
                                            if (choice.Inches > requestedInches)
                                            {
                                                if (larger == null ||
                                                    choice.Inches < larger.Inches - 0.0001 ||
                                                    (System.Math.Abs(choice.Inches - larger.Inches) < 0.0001 &&
                                                     choice.Material == "PVC"))
                                                    larger = choice;
                                            }
                                            else if (smaller == null ||
                                                     choice.Inches > smaller.Inches + 0.0001 ||
                                                     (System.Math.Abs(choice.Inches - smaller.Inches) < 0.0001 &&
                                                      choice.Material == "PVC"))
                                            {
                                                smaller = choice;
                                            }
                                        }

                                        if (larger == null)
                                        {
                                            chosen = smaller;
                                            partReason = "NO CATALOG MATCH";
                                        }
                                        else
                                        {
                                            chosen = smaller != null &&
                                                     requestedInches - smaller.Inches <
                                                     larger.Inches - requestedInches - 0.0001
                                                ? smaller : larger;
                                            partReason = "NO EXACT MATCH";
                                        }
                                    }
                                }

                                if (chosen == null)
                                {
                                    status = "SKIPPED";
                                    reason = requestedInches <= DefaultPipeInches + 0.0001
                                        ? DefaultTxt + "-inch PVC part unavailable in the network parts list"
                                        : "no PVC or RCP pipe sizes available in the network parts list";
                                }
                                else
                                {
                                    double centerZ =
                                        groundElevation - CoverToTop - chosen.OuterHeight / 2.0;
                                    Point3d start = new Point3d(
                                        item.Center.X - CrossingPipeLength / 2.0 * item.Direction.X,
                                        item.Center.Y - CrossingPipeLength / 2.0 * item.Direction.Y, centerZ);
                                    Point3d end = new Point3d(
                                        item.Center.X + CrossingPipeLength / 2.0 * item.Direction.X,
                                        item.Center.Y + CrossingPipeLength / 2.0 * item.Direction.Y, centerZ);
                                    ObjectId createdId = ObjectId.Null;
                                    target.AddLinePipe(
                                        chosen.FamilyId, chosen.SizeId,
                                        new LineSegment3d(start, end), ref createdId, false);
                                    Pipe crossing =
                                        (Pipe)tr.GetObject(createdId, OpenMode.ForWrite);
                                    string stationName =
                                        System.Math.Round(
                                            item.Station, 0,
                                            System.MidpointRounding.AwayFromZero)
                                        .ToString("0", culture);
                                    crossing.Name = exactPrefix + stationName;
                                    crossing.Description = item.Description;

                                    if (IsTwoInchLayer(item.Layer))
                                    {
                                        (bool Success, double ActualInches, string Reason) resizeResult =
                                            TryResizeCrossingToTwoInches(createdId, groundElevation);
                                        crossing = (Pipe)tr.GetObject(createdId, OpenMode.ForWrite);

                                        if (resizeResult.Success)
                                        {
                                            twoInchCreated++;
                                        }
                                        else
                                        {
                                            resizeFailures++;
                                            string actualText = double.IsNaN(resizeResult.ActualInches)
                                                ? "UNAVAILABLE"
                                                : resizeResult.ActualInches.ToString("0.000", culture) + "\"";
                                            reason = "DIAMETER NOT SET " + item.Handle + " " +
                                                actualText + "; original " + DefaultTxt + "-inch part retained; " +
                                                resizeResult.Reason;
                                            twoInchResizeLog.Add(
                                                "DIAMETER NOT SET " + item.Handle + " " + actualText +
                                                " | " + item.XrefName +
                                                " | " + item.Layer +
                                                " | " + item.AlignmentName +
                                                " | STATION " + item.Station.ToString("0.00", culture) +
                                                " | PART INNER DIAMETER " +
                                                (crossing.InnerDiameterOrWidth * 12.0).ToString("0.000", culture) +
                                                "\" | original " + DefaultTxt + "-inch part retained | " +
                                                resizeResult.Reason);
                                        }
                                    }

                                    item.PartInches = chosen.Inches;
                                    item.PartInnerInches = crossing.InnerDiameterOrWidth * 12.0;
                                    item.PartMaterial = chosen.Material;
                                    item.PartReason = partReason;

                                    if (partReason.Length > 0)
                                    {
                                        string difference =
                                            item.Handle + " | " + item.XrefName + " | " +
                                            item.Layer + " | " + item.AlignmentName + " | " +
                                            item.Station.ToString("0.00", culture) + " | " +
                                            requestedInches.ToString("0.###", culture) + "\" -> " +
                                            chosen.Inches.ToString("0.###", culture) + "\" " +
                                            chosen.Material;
                                        if (partReason == SmallPartReason)
                                            smallPartDifferences.Add(difference);
                                        else if (partReason == "NO EXACT MATCH")
                                            inexactPartDifferences.Add(difference);
                                        else
                                            noCatalogPartDifferences.Add(difference);
                                    }

                                    existingPipes.Add(new ExistingCrossing {
                                        PipeId = createdId,
                                        Name = crossing.Name,
                                        Category = item.Category,
                                        Midpoint = item.Center,
                                        SourceLayer = item.Layer,
                                        PartInnerInches = item.PartInnerInches
                                    });
                                    status = "NEW";
                                    if (!layerCreated.ContainsKey(item.Layer))
                                        layerCreated[item.Layer] = 0;
                                    layerCreated[item.Layer]++;
                                }
                            }
                        }

                        if (status == "NEW") counts[0]++;
                        else if (status == "POSSIBLE DUPLICATE") counts[2]++;
                        else counts[1]++;
                    }

                    System.Text.RegularExpressions.Match reportedSize =
                        System.Text.RegularExpressions.Regex.Match(
                            item.Layer ?? "",
                            @"(?:^|-)(\d+(?:\.\d+)?)IN(?:-|$)",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                    report.Append(item.Handle).Append(" | ")
                          .Append(item.XrefName).Append(" | ")
                          .Append(item.Layer).Append(" | ")
                          .Append(item.ObjectType).Append(" | ")
                          .Append(item.AlignmentName)
                          .Append(" | LAYER SIZE ")
                          .Append(reportedSize.Success
                              ? reportedSize.Groups[1].Value + "\""
                              : "-")
                          .Append(" | PART SIZE ")
                          .Append(status == "NEW"
                              ? item.PartInches.ToString("0.###", culture) + "\""
                              : "-")
                          .Append(" | PART MATERIAL ")
                          .Append(status == "NEW" ? item.PartMaterial : "-")
                          .Append(" | PART INNER DIAMETER ")
                          .Append(double.IsNaN(item.PartInnerInches)
                              ? "-"
                              : item.PartInnerInches.ToString("0.000", culture) + "\"")
                          .Append(" | INTERSECTED ")
                          .Append(item.Intersected ? "YES" : "NO")
                          .Append(" | STATION ")
                          .Append(item.HasStation
                              ? item.Station.ToString("0.00", culture)
                              : "-")
                          .Append(" | ").Append(status);

                    if (reason.Length > 0)
                        report.Append(" | ").Append(reason);
                    if (!string.IsNullOrEmpty(item.PartReason))
                        report.Append(" | ").Append(item.PartReason);
                    if (item.Intersected && item.Verify)
                        report.Append(" | VERIFY");
                    report.Append(" | ").Append(item.Description).AppendLine();
                }

                // ======================= 8. REPORT =======================
                if (candidates.Count == 0)
                    report.AppendLine("No crossings or near misses were found.");

                report.AppendLine("SUMMARY BY ALIGNMENT (NEW | SKIPPED | POSSIBLE DUPLICATE | NEAR MISS):");
                int[] grandTotal = new int[4];
                for (int a = 0; a < alignmentIds.Count; a++)
                {
                    if (!selectedAlignments[a]) continue;
                    Alignment alignment =
                        (Alignment)tr.GetObject(alignmentIds[a], OpenMode.ForRead);
                    int[] counts = totals[alignment.Name];
                    report.Append(alignment.Name);
                    for (int i = 0; i < 4; i++)
                    {
                        grandTotal[i] += counts[i];
                        report.Append(" | ").Append(counts[i].ToString(culture));
                    }
                    report.AppendLine();
                }
                report.Append("TOTAL");
                for (int i = 0; i < 4; i++)
                    report.Append(" | ").Append(grandTotal[i].ToString(culture));
                report.AppendLine();

                report.Append(SmallTxt + "\" crossings created ")
                      .Append(twoInchCreated.ToString(culture))
                      .Append(" | existing resized ")
                      .Append(existingResized.ToString(culture))
                      .Append(" | resize failures ")
                      .Append(resizeFailures.ToString(culture)).AppendLine();

                report.AppendLine(SmallTxt + "-INCH RESIZE LOG:");
                if (twoInchResizeLog.Count == 0)
                    report.AppendLine("(none)");
                foreach (string entry in twoInchResizeLog)
                    report.AppendLine(entry);

                report.AppendLine("ADDED TARGET-LAYER PATTERN COUNTS (FOUND | CREATED):");
                string[] addedLayerPrefixes = new string[] {
                    "V-COMM",
                    "V-UNDRGND ELECTRIC",
                    "V-FIBER OPTIC",
                    "V-UNK UTILITY-01"
                };
                foreach (string prefix in addedLayerPrefixes)
                {
                    int found = 0;
                    int created = 0;
                    foreach (System.Collections.Generic.KeyValuePair<string, int> layer in layerCounts)
                    {
                        if (layer.Key.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase))
                            found += layer.Value;
                    }
                    foreach (System.Collections.Generic.KeyValuePair<string, int> layer in layerCreated)
                    {
                        if (layer.Key.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase))
                            created += layer.Value;
                    }
                    report.Append(prefix).Append("* | FOUND ")
                          .Append(found.ToString(culture))
                          .Append(" | CREATED ")
                          .Append(created.ToString(culture)).AppendLine();
                }

                report.AppendLine("TARGET-LAYER OBJECT COUNTS:");
                if (layerCounts.Count == 0)
                    report.AppendLine("(none)");
                foreach (System.Collections.Generic.KeyValuePair<string, int> layer in layerCounts)
                {
                    int created = layerCreated.ContainsKey(layer.Key) ? layerCreated[layer.Key] : 0;
                    report.Append(layer.Key).Append(" | FOUND ")
                          .Append(layer.Value.ToString(culture))
                          .Append(" | CREATED ")
                          .Append(created.ToString(culture)).AppendLine();
                }

                report.AppendLine("CROSSINGS CREATED PER TARGET LAYER:");
                if (layerCounts.Count == 0)
                    report.AppendLine("(none)");
                foreach (System.Collections.Generic.KeyValuePair<string, int> layer in layerCounts)
                {
                    int created = layerCreated.ContainsKey(layer.Key) ? layerCreated[layer.Key] : 0;
                    report.Append(layer.Key).Append(" | ")
                          .Append(created.ToString(culture)).AppendLine();
                }

                report.AppendLine("CROSSINGS WITH PART SIZE DIFFERENT FROM LAYER SIZE:");
                report.AppendLine(SmallPartReason + ":");
                if (smallPartDifferences.Count == 0) report.AppendLine("(none)");
                foreach (string entry in smallPartDifferences) report.AppendLine(entry);
                report.AppendLine("NO EXACT MATCH:");
                if (inexactPartDifferences.Count == 0) report.AppendLine("(none)");
                foreach (string entry in inexactPartDifferences) report.AppendLine(entry);
                report.AppendLine("NO CATALOG MATCH:");
                if (noCatalogPartDifferences.Count == 0) report.AppendLine("(none)");
                foreach (string entry in noCatalogPartDifferences) report.AppendLine(entry);

                report.AppendLine("TARGET-LAYER OBJECTS NOT PROCESSED:");
                if (unsupported.Count == 0)
                    report.AppendLine("(none)");
                else
                    foreach (string entry in unsupported)
                        report.AppendLine(entry);

                report.AppendLine(
                    "Nested xrefs are scanned under their selected parent attachment; " +
                    "xref paths in pipe names distinguish nested sources. Curves are sampled " +
                    "in plan to approximately 0.005 drawing units.");

                tr.Commit();
            }

            // (Run prints the returned report on the command line)
            return report.ToString();
        }
    }

    // ======================= HELPER CLASSES (from the script) =======================
    internal sealed class CrossingItem
    {
        public string AlignmentName;
        public string XrefName;
        public string RootXrefName;
        public string Handle;
        public string Layer;
        public string Description;
        public string Category;
        public double Station;
        public double Diameter;
        public Point3d Center;
        public Vector3d Direction;
        public bool Verify;
        public bool NearMiss;
        public bool NoIntersection;
        public bool Unprocessable;
        public bool Intersected;
        public bool HasStation;
        public string ObjectType;
        public string DiagnosticReason;
        public double PartInches;
        public double PartInnerInches = double.NaN;
        public string PartMaterial;
        public string PartReason;
    }

    internal sealed class ExistingCrossing
    {
        public ObjectId PipeId;
        public string Name;
        public string Category;
        public Point3d Midpoint;
        public string SourceLayer;
        public double PartInnerInches;
    }

    internal sealed class CatalogPipeChoice
    {
        public ObjectId FamilyId;
        public ObjectId SizeId;
        public double Inches;
        public double OuterHeight;
        public string Material;
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO EGXINGPIPES  (shown in the EGXINGPIPESSETTINGS window)
    // =====================================================================
    public class EgXingPipesSettings : KhaSettingsBase<EgXingPipesSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "EGXINGPIPES";
        [JsonIgnore] public override string FileKey => "EgXingPipes";
        [JsonIgnore] public override string WindowTitle => "EG Crossing Pipes Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 700;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "1. Network and Names", "4. Small-Line Layers" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = no questions: Resize existing, the COMM description, the network (existing EX CROSSINGS, or create it), the xrefs, the priority xref, ALL alignments and the surface all take their defaults."
                : null;

        // ---------- Network and names ----------
        [Category("1. Network and Names"), DisplayName("Crossing Pipe Prefix"), Description("Start of every crossing pipe name: prefix + alignment + xref path + source handle + station.")]
        public string CrossingPipePrefix { get; set; } = "XING-";

        [Category("1. Network and Names"), DisplayName("New Network Name"), Description("Network created when you pick 0 at the network prompt.")]
        public string NewNetworkName { get; set; } = "EX CROSSINGS";

        [Category("1. Network and Names"), DisplayName("Parts List Names"), ListSetting(ItemName = "Parts List"), Description("Accepted parts list name(s), comma separated. The network must use one of them.")]
        public string PartsListNames { get; set; } = "_C-ST-usr,C-ST-USR";

        // ---------- Pipe size and placement ----------
        [Category("2. Pipe Size and Placement"), DisplayName("Cover To Top"), Description("Top of pipe is this far below the surface (ft).")]
        public double CoverToTop { get; set; } = 3.0;

        double _crossingPipeLength = 10.0;
        [Category("2. Pipe Size and Placement"), DisplayName("Crossing Pipe Length"), Description("Length of each crossing pipe, centered on the crossing (ft). More than 0.")]
        public double CrossingPipeLength { get => _crossingPipeLength; set => _crossingPipeLength = Math.Max(0.1, value); }

        double _defaultPipeInches = 4.0;
        [Category("2. Pipe Size and Placement"), DisplayName("Default Pipe Size"), Description("Size for layers with no size, and the smallest pipe used (inches).")]
        public double DefaultPipeInches { get => _defaultPipeInches; set => _defaultPipeInches = Math.Max(0.1, value); }

        // ---------- Matching ----------
        [Category("3. Matching"), DisplayName("Duplicate Station Tolerance"), Description("Stations within this distance count as the same crossing (ft).")]
        public double DuplicateStationTolerance { get; set; } = 2.0;

        [Category("3. Matching"), DisplayName("Near Miss Distance"), Description("Report utilities this close to an alignment that do not cross it as NEAR MISS (ft).")]
        public double NearMissDistance { get; set; } = 1.0;

        [Category("3. Matching"), DisplayName("Default Xref Prefixes"), ListSetting(ItemName = "Xref Prefix"), Description("Xrefs selected by default at the xref prompt (name starts), comma separated.")]
        public string DefaultXrefPrefixes { get; set; } = "xSurvey,xExisting";

        [Category("3. Matching"), DisplayName("Priority Xref Prefix"), Description("Default priority xref (name start). Crossings that repeat a priority-xref utility at the same station are flagged POSSIBLE DUPLICATE.")]
        public string PriorityXrefPrefix { get; set; } = "xSurvey";

        // ---------- Small-line layers ----------
        double _smallLineInches = 2.0;
        [Category("4. Small-Line Layers"), DisplayName("Small-Line Size"), Description("Size the small-line layers are resized to (inches).")]
        public double SmallLineInches { get => _smallLineInches; set => _smallLineInches = Math.Max(0.1, value); }

        [Category("4. Small-Line Layers"), DisplayName("Small-Line Layers"), ListSetting(ItemName = "Layer Prefix"), Description("Layer name starts treated as small lines (COMM, electric, fiber, AT&T, power...), comma separated.")]
        public string TwoInchLayerPrefixes { get; set; } = "V-AT&T,V-COMM,V-POWR,V-UNDRGND ELECTRIC,V-UNDRGND ELECT,V-FIBER OPTIC,V-FIBER-OPTIC,V-UNK UTILITY-01";

        [Category("4. Small-Line Layers"), DisplayName("Small-Line Exclusions"), ListSetting(ItemName = "Layer Prefix"), Description("Layer name starts that are never small-line layers, comma separated.")]
        public string TwoInchLayerExclusions { get; set; } = "V-UNDRGND ELECTRIC-STRC";

        // ---------- Default answers ----------
        [Category("5. Default Answers"), DisplayName("COMM Description"), Description("Default V-COMM description (after \"EXIST. \").")]
        public string DefaultCommDescription { get; set; } = "COMMUNICATION LINE";

        [Category("5. Default Answers"), DisplayName("Resize Existing"), Description("Default answer to \"Resize existing crossings on small-line layers\". Checked = Yes.")]
        public bool DefaultResizeExisting { get; set; } = false;

        // ---------- Help (EGXINGPIPES part - preset/export help is added by the menu) ----------
        const string Help =
            "EGXINGPIPES - Generate existing utility crossing pipes\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   EGXINGPIPES           - Run the command\r\n" +
            "   EGXINGPIPESSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Creates short pipes in a crossings pipe network wherever the gas\r\n" +
            "   alignments cross existing utilities in the selected xrefs, named\r\n" +
            "   XING-<alignment>-<xref>-<handle>-<station>, described from the layer,\r\n" +
            "   sized from the layer and set Cover To Top ft below the surface.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Load the gas alignments, the EG surface and the utility xrefs.\r\n" +
            "   2. Resize existing small-line crossings? (default No)\r\n" +
            "   3. Type the V-COMM description (Enter = COMMUNICATION LINE).\r\n" +
            "   4. Pick the pipe network, or 0 to create EX CROSSINGS.\r\n" +
            "   5. Pick the xrefs (Enter = xSurvey* and xExisting*).\r\n" +
            "   6. Pick the priority xref.\r\n" +
            "   7. Pick the alignments (Enter = all).\r\n" +
            "   8. Pick the existing-ground surface.\r\n" +
            "   9. Read the report on the command line. Esc cancels without changes.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - The network must use a parts list in Parts List Names.\r\n" +
            "   - Crossings already made from the same object are skipped.\r\n" +
            "   - VERIFY in the report = the layer has no size (or a gas layer has\r\n" +
            "     no material) - check the pipe size by hand.\r\n";
    }
}
