// EGSURFTRACE - Trace existing ground under pavement and sidewalk
// C# (AutoCAD / Civil 3D .NET) conversion of the "Trace Existing Ground Under Pavement and Sidewalk" KHA script
// (KH_SURFTRACE, Trace Existing Ground Under Pavement and Sidewalk_v2).
// Classifies the proposed gas route as under pavement, under sidewalk (driveways included) or under grass by
// crossing it with the EOP linework (Pavement Source Prefix, V-EOP*) and the sidewalk linework and hatches
// (Sidewalk Source Prefix, V-SDWLK*) in the selected xrefs, then works in one of three modes:
//   Trace - for each alignment, draws 1-foot-wide (Trace Width) existing-ground traces in its profile views on
//           Pavement Trace Layer / Sidewalk Trace Layer, brings them to the front and exports quantity CSVs.
//   Read  - measures the traces already drawn in the profile views you select and exports quantity CSVs.
//   Plan  - for projects without profile views: classifies the proposed pipe in plan (Proposed Gas Layer Prefix,
//           C-NGAS-PROP-FPU*) and exports a project install-quantities CSV. No drawing objects are changed.
// CSVs are saved in <References>\Quantities, found by searching up from the drawing's folder (or picked).
//
// COMMANDS:
//   EGSURFTRACE          - run the command
//   EGSURFTRACESETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = no questions: the mode is the Mode setting, Test mode = Test Mode setting, all alignments,
//   the default xrefs and priority xref, and in Plan mode all pipe on the proposed gas layers. Read mode still
//   asks you to select the profile views, and the References folder is still picked if it can't be found.
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the EGSURFTRACE command, the EGSURFTRACESETTINGS command and the options unique
// to EGSURFTRACE (EgSurfTraceSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\EgSurfTraceSettings.json
//
// HOW TO USE:
//   1. Save the drawing (it must not be read-only) and load the survey / existing xrefs.
//   2. Choose mode [Trace/Read/Plan] (Enter = the Mode setting, Trace by default).
//   Trace:
//   3. Test mode (default Yes) processes only the first alignment - answer No for a full run.
//   4. Select alignments, or Enter for all (processed in order of the number at the end of their names).
//   5. Pick the xrefs to read (numbers, ranges like 2-4, A for all, or Enter for the xSurvey*/xExisting* defaults),
//      then the priority xref where files overlap (default = first xSurvey* xref).
//   6. If no References folder is found above the drawing, pick it. Traces are drawn and CSVs written.
//   Read:
//   3. Select the profile views to include, then the References folder if asked.
//   Plan:
//   3. Pick proposed pipe in plan one piece at a time, or Enter for all pipe on C-NGAS-PROP-FPU*.
//   4. Pick the xrefs and priority xref as in Trace, then the References folder if asked.
//   Esc at any prompt cancels.
//
// NOTES:
//   - Lengths assume drawing units are feet. Hatch bulges and curve edges are sampled, so stations are approximate.
//   - Trace mode requires Pavement Trace Layer and Sidewalk Trace Layer to exist in the drawing; it stops and names
//     the missing layer otherwise. Read mode also reads the "<layer>-MANUAL" layers (Manual Layer Suffix).
//   - Traces are tagged with XData app "KH_SURFTRACE" so Read mode can find them; that name is fixed on purpose
//     (kept the same as the script, so traces drawn by the script are still read by EGSURFTRACE).
//   - Logs (Log File Name for Trace/Plan, Read Log File Name for Read) are written in the drawing's folder and
//     overwritten on each run.
//   - Needs Civil 3D: the project must reference AeccDbMgd.dll and AecBaseMgd.dll.
//
// The code inside Execute() is carried over from the script almost line for line (same steps, prompts,
// checks, logs, CSVs and report). The script's helper classes are at the bottom of this file.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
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
using Exception = System.Exception;
using Alignment = Autodesk.Civil.DatabaseServices.Alignment;
using Profile = Autodesk.Civil.DatabaseServices.Profile;
using ProfileView = Autodesk.Civil.DatabaseServices.ProfileView;
using Entity = Autodesk.AutoCAD.DatabaseServices.Entity;
using Polyline = Autodesk.AutoCAD.DatabaseServices.Polyline;
using Polyline2d = Autodesk.AutoCAD.DatabaseServices.Polyline2d;
using Polyline3d = Autodesk.AutoCAD.DatabaseServices.Polyline3d;
using Line = Autodesk.AutoCAD.DatabaseServices.Line;
using Arc = Autodesk.AutoCAD.DatabaseServices.Arc;
using Spline = Autodesk.AutoCAD.DatabaseServices.Spline;
using Curve = Autodesk.AutoCAD.DatabaseServices.Curve;
using Hatch = Autodesk.AutoCAD.DatabaseServices.Hatch;
using BlockReference = Autodesk.AutoCAD.DatabaseServices.BlockReference;

[assembly: CommandClass(typeof(KHARibbon.EgSurfTraceCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (EGSURFTRACE)
    // =====================================================================
    public class EgSurfTraceCommand
    {
        // Opens the universal settings window with the EGSURFTRACE options
        [CommandMethod("EGSURFTRACESETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<EgSurfTraceSettings>();

        [CommandMethod("EGSURFTRACE", CommandFlags.Modal)]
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
                result = "EGSURFTRACE error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with EGSURFTRACESETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            EgSurfTraceSettings S = EgSurfTraceSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "EGSURFTRACE cancelled.";
            string PavementSourcePrefix   = S.PavementSourcePrefix ?? "";     // xref layers (name start) treated as pavement edges
            string SidewalkSourcePrefix   = S.SidewalkSourcePrefix ?? "";     // xref layers (name start) treated as sidewalk lines / hatches
            string ProposedGasLayerPrefix = S.ProposedGasLayerPrefix ?? "";   // Plan mode: proposed pipe layers (name start)
            string PavementTraceLayer     = S.PavementTraceLayer ?? "";       // layer for pavement traces in profile views (must exist)
            string SidewalkTraceLayer     = S.SidewalkTraceLayer ?? "";       // layer for sidewalk traces in profile views (must exist)
            string ManualLayerSuffix      = S.ManualLayerSuffix ?? "";        // Read mode also counts traces on <trace layer> + this
            double TraceWidth             = S.TraceWidth;                     // constant width of the drawn traces (drawing units)
            string DefaultXrefPrefixes    = S.DefaultXrefPrefixes ?? "";      // xrefs selected by default (name starts), comma separated
            string PriorityXrefPrefix     = S.PriorityXrefPrefix ?? "";       // default priority xref (name start)
            bool   DefaultTestMode        = S.DefaultTestMode;                // Trace mode: default answer to "Test mode" (true = Yes)
            string ReferencesFolderName   = S.ReferencesFolderName ?? "";     // project folder searched for above the drawing
            string QuantitiesFolderName   = S.QuantitiesFolderName ?? "";     // subfolder of References that receives the CSVs
            string LogFileName            = string.IsNullOrWhiteSpace(S.LogFileName) ? "SurfTrace_log.txt" : S.LogFileName;               // Trace / Plan log
            string ReadLogFileName        = string.IsNullOrWhiteSpace(S.ReadLogFileName) ? "SurfTrace_Read_log.txt" : S.ReadLogFileName;  // Read log
            string DefaultModeText        = S.DefaultMode.ToString();         // default answer at "Choose mode" (Trace / Read / Plan)
            bool   PromptForAnswers       = S.PromptUser;                     // false = every prompt takes its default answer
            // ---------------------------------------------------------------------------

            Editor ed = doc.Editor;
            Database db = doc.Database;
            CivilDocument civilDoc = CivilApplication.ActiveDocument;
            if (civilDoc == null) return "EGSURFTRACE: This command needs Civil 3D.";
            if (presetUsed.Length > 0) ed.WriteMessage("\nEGSURFTRACE: preset \"" + presetUsed + "\".");
            if (!PromptForAnswers) ed.WriteMessage("\nEGSURFTRACE: Prompt User is off - every question takes its default answer.");

            // Mode prompt: Enter (or Prompt User off) = the Mode setting
            (PromptStatus Status, string StringResult) AskMode(PromptKeywordOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.OK, DefaultModeText);
                PromptResult result = ed.GetKeywords(options);
                if (result.Status == PromptStatus.None) return (PromptStatus.OK, DefaultModeText);
                return (result.Status, result.StringResult);
            }

            // Prompt User off: a prompt is not shown; None = use the default answer
            (PromptStatus Status, string StringResult) AskKeywords(PromptKeywordOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.None, "");
                PromptResult result = ed.GetKeywords(options);
                return (result.Status, result.StringResult);
            }

            (PromptStatus Status, string StringResult) AskString(PromptStringOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.None, "");
                PromptResult result = ed.GetString(options);
                return (result.Status, result.StringResult);
            }

            // Prompt User off: no selection = all alignments
            (PromptStatus Status, SelectionSet Value) AskSelectionOrAll()
            {
                if (!PromptForAnswers) return (PromptStatus.None, null);
                PromptSelectionResult result = ed.GetSelection();
                return (result.Status, result.Value);
            }


            bool SurfTraceStartsWithAny(string text, string list)
            {
                foreach (string item in (list ?? "").Split(new[] { ',' }))
                    if (item.Trim().Length > 0 &&
                        text.StartsWith(item.Trim(), StringComparison.OrdinalIgnoreCase)) return true;
                return false;
            }

            // ======================= HELPER FUNCTIONS AND CLASSES =======================
            long SurfTraceTrailingNumber(string name)
            {
                System.Text.RegularExpressions.Match match =
                    System.Text.RegularExpressions.Regex.Match(name, @"(\d+)\s*$");
                long number;
                return match.Success && long.TryParse(match.Value, out number)
                    ? number : long.MaxValue;
            }

            string SurfTraceLayerType(string layer)
            {
                string localName = layer.Substring(layer.LastIndexOf('|') + 1);
                if (localName.StartsWith(PavementSourcePrefix, StringComparison.OrdinalIgnoreCase))
                    return "PAVEMENT";
                if (localName.StartsWith(SidewalkSourcePrefix, StringComparison.OrdinalIgnoreCase))
                    return "SIDEWALK";
                return "";
            }

            bool SurfTraceIsPrioritySource(string source, string priority)
            {
                foreach (string xrefName in source.Split('/'))
                    if (string.Equals(xrefName, priority,
                        StringComparison.OrdinalIgnoreCase))
                        return true;
                return false;
            }

            bool SurfTraceIsCovered(
                List<(double Start, double End)> ranges, double station)
            {
                foreach ((double Start, double End) range in ranges)
                    if (station >= range.Start - 1e-8 &&
                        station <= range.End + 1e-8)
                        return true;
                return false;
            }

            void SurfTraceAddProjectedCurve(
                Curve source, Matrix3d transform, Plane drawingPlane,
                List<(Curve Geometry, string Type, string Xref)> curves,
                string type, string xref)
            {
                using (Curve transformed = (Curve)source.Clone())
                {
                    transformed.TransformBy(transform);
                    Curve projected = transformed.GetProjectedCurve(
                        drawingPlane, Vector3d.ZAxis);
                    if (projected != null)
                        curves.Add((projected, type, xref));
                }
            }


            double SurfTracePointSegmentDistance(
                Point2d point, Point2d a, Point2d b)
            {
                double dx = b.X - a.X;
                double dy = b.Y - a.Y;
                double lengthSquared = dx * dx + dy * dy;
                double t = lengthSquared == 0 ? 0 :
                    Math.Max(0, Math.Min(1,
                        ((point.X - a.X) * dx +
                         (point.Y - a.Y) * dy) / lengthSquared));
                double x = point.X - a.X - t * dx;
                double y = point.Y - a.Y - t * dy;
                return Math.Sqrt(x * x + y * y);
            }

            double SurfTraceSegmentDistance(
                Point2d a, Point2d b, Point2d c, Point2d d)
            {
                double rx = b.X - a.X;
                double ry = b.Y - a.Y;
                double sx = d.X - c.X;
                double sy = d.Y - c.Y;
                double determinant = rx * sy - ry * sx;

                if (Math.Abs(determinant) > 1e-12)
                {
                    double qx = c.X - a.X;
                    double qy = c.Y - a.Y;
                    double t = (qx * sy - qy * sx) / determinant;
                    double u = (qx * ry - qy * rx) / determinant;
                    if (t >= 0 && t <= 1 && u >= 0 && u <= 1)
                        return 0;
                }

                return Math.Min(
                    Math.Min(
                        SurfTracePointSegmentDistance(a, c, d),
                        SurfTracePointSegmentDistance(b, c, d)),
                    Math.Min(
                        SurfTracePointSegmentDistance(c, a, b),
                        SurfTracePointSegmentDistance(d, a, b)));
            }

            double SurfTraceBoundaryDistance(
                SurfTraceHatch hatch, Point2d point)
            {
                double minimum = double.PositiveInfinity;
                foreach (Polyline loop in hatch.OuterLoops)
                {
                    int count = loop.NumberOfVertices;
                    for (int i = 0; i < count; i++)
                    {
                        double distance = SurfTracePointSegmentDistance(
                            point, loop.GetPoint2dAt(i),
                            loop.GetPoint2dAt((i + 1) % count));
                        minimum = Math.Min(minimum, distance);
                    }
                }
                return minimum;
            }

            double SurfTraceBoundaryAlignmentDistance(
                SurfTraceHatch hatch, List<Point2d> alignmentPoints)
            {
                double minimum = double.PositiveInfinity;
                foreach (Polyline loop in hatch.OuterLoops)
                {
                    int count = loop.NumberOfVertices;
                    for (int i = 0; i < count; i++)
                    {
                        Point2d a = loop.GetPoint2dAt(i);
                        Point2d b = loop.GetPoint2dAt((i + 1) % count);
                        if (alignmentPoints.Count == 1)
                            minimum = Math.Min(minimum,
                                SurfTracePointSegmentDistance(
                                    alignmentPoints[0], a, b));

                        for (int j = 1; j < alignmentPoints.Count; j++)
                        {
                            minimum = Math.Min(minimum,
                                SurfTraceSegmentDistance(
                                    alignmentPoints[j - 1],
                                    alignmentPoints[j], a, b));
                            if (minimum == 0)
                                return 0;
                        }
                    }
                }
                return minimum;
            }

            void SurfTraceAddHatch(
                Hatch hatch, Matrix3d transform, string xref,
                List<SurfTraceHatch> hatches,
                System.IO.StreamWriter log, ref int unsupported)
            {
                SurfTraceHatch result = new SurfTraceHatch();
                result.Handle = hatch.Handle.ToString();
                result.Xref = xref;

                try
                {
                    result.LoopCount = hatch.NumberOfLoops;
                    if (result.LoopCount == 0)
                        throw new InvalidOperationException("Hatch has no loops.");

                    Matrix3d toDrawing =
                        transform *
                        Matrix3d.Displacement(hatch.Normal * hatch.Elevation) *
                        Matrix3d.PlaneToWorld(hatch.Normal);

                    for (int loopIndex = 0;
                        loopIndex < hatch.NumberOfLoops; loopIndex++)
                    {
                        HatchLoop loop = hatch.GetLoopAt(loopIndex);
                        List<Point2d> points = new List<Point2d>();

                        if (loop.IsPolyline)
                        {
                            try
                            {
                            BulgeVertexCollection vertices = loop.Polyline;
                            if (vertices.Count < 2)
                                throw new InvalidOperationException(
                                    "Polyline loop has fewer than two vertices.");

                            int segmentCount = vertices.Count;
                            if (vertices.Count > 2 &&
                                vertices[0].Vertex.GetDistanceTo(
                                    vertices[vertices.Count - 1].Vertex) < 1e-8)
                                segmentCount--;

                            for (int i = 0; i < segmentCount; i++)
                            {
                                BulgeVertex current = vertices[i];
                                Point2d a = current.Vertex;
                                Point2d b =
                                    vertices[(i + 1) % segmentCount].Vertex;
                                Point3d world = new Point3d(a.X, a.Y, 0)
                                    .TransformBy(toDrawing);
                                points.Add(new Point2d(world.X, world.Y));

                                double bulge = current.Bulge;
                                double chord = a.GetDistanceTo(b);
                                if (Math.Abs(bulge) < 1e-12 ||
                                    chord < 1e-10)
                                    continue;

                                double factor =
                                    (1 - bulge * bulge) / (4 * bulge);
                                double cx =
                                    (a.X + b.X) / 2 -
                                    (b.Y - a.Y) * factor;
                                double cy =
                                    (a.Y + b.Y) / 2 +
                                    (b.X - a.X) * factor;
                                double radius =
                                    Math.Sqrt((a.X - cx) * (a.X - cx) +
                                              (a.Y - cy) * (a.Y - cy));
                                double sweep = 4 * Math.Atan(bulge);
                                double estimate =
                                    Math.Abs(sweep) *
                                    Math.Sqrt(radius / 0.016);
                                int steps = estimate >= 8192
                                    ? 8192
                                    : Math.Max(2, (int)Math.Ceiling(estimate));
                                double angle =
                                    Math.Atan2(a.Y - cy, a.X - cx);

                                for (int j = 1; j < steps; j++)
                                {
                                    double t = angle + sweep * j / steps;
                                    Point3d arcPoint = new Point3d(
                                        cx + radius * Math.Cos(t),
                                        cy + radius * Math.Sin(t), 0)
                                        .TransformBy(toDrawing);
                                    points.Add(new Point2d(
                                        arcPoint.X, arcPoint.Y));
                                }
                            }
                            }
                            catch (Exception exception)
                            {
                                points.Clear();
                                log.WriteLine("Hatch " + result.Handle +
                                    " in " + result.Xref +
                                    ": polyline loop " + loopIndex +
                                    " unreadable; trying curve edges: " +
                                    exception.Message);
                            }
                        }

                        if (points.Count < 3)
                        {
                            points.Clear();
                            foreach (Curve2d edge in loop.Curves)
                            {
                                Point2d[] samples = edge.GetSamplePoints(
                                    edge is LineSegment2d ? 2 : 513);
                                if (samples.Length < 2)
                                    throw new InvalidOperationException(
                                        "Curve edge could not be sampled.");

                                foreach (Point2d sample in samples)
                                {
                                    Point3d world =
                                        new Point3d(sample.X, sample.Y, 0)
                                            .TransformBy(toDrawing);
                                    Point2d point =
                                        new Point2d(world.X, world.Y);
                                    if (points.Count == 0 ||
                                        points[points.Count - 1]
                                            .GetDistanceTo(point) > 1e-8)
                                        points.Add(point);
                                }
                            }
                        }

                        if (points.Count > 1 &&
                            points[0].GetDistanceTo(
                                points[points.Count - 1]) < 1e-8)
                            points.RemoveAt(points.Count - 1);
                        if (points.Count < 3)
                            throw new InvalidOperationException(
                                "Hatch loop has fewer than three distinct points.");

                        Polyline boundary = new Polyline();
                        result.Loops.Add(boundary);
                        for (int i = 0; i < points.Count; i++)
                            boundary.AddVertexAt(
                                i, points[i], 0, 0, 0);
                        boundary.Closed = true;
                    }

                    for (int i = 0; i < result.Loops.Count; i++)
                    {
                        Polyline candidate = result.Loops[i];
                        int containmentCount = 0;

                        for (int j = 0; j < result.Loops.Count; j++)
                        {
                            if (i == j)
                                continue;

                            Polyline other = result.Loops[j];
                            for (int k = 0; k <= candidate.NumberOfVertices; k++)
                            {
                                Point2d testPoint;
                                if (k == 0)
                                {
                                    testPoint = candidate.GetPoint2dAt(0);
                                }
                                else
                                {
                                    Point2d a = candidate.GetPoint2dAt(k - 1);
                                    Point2d b = candidate.GetPoint2dAt(
                                        k % candidate.NumberOfVertices);
                                    testPoint = new Point2d(
                                        (a.X + b.X) / 2,
                                        (a.Y + b.Y) / 2);
                                }

                                bool onOtherBoundary = false;
                                for (int edge = 0;
                                    edge < other.NumberOfVertices; edge++)
                                {
                                    if (SurfTracePointSegmentDistance(
                                        testPoint,
                                        other.GetPoint2dAt(edge),
                                        other.GetPoint2dAt(
                                            (edge + 1) % other.NumberOfVertices)) <
                                        1e-6)
                                    {
                                        onOtherBoundary = true;
                                        break;
                                    }
                                }

                                if (onOtherBoundary)
                                    continue;

                                if (SurfTraceInsideLoop(other, testPoint))
                                    containmentCount++;
                                break;
                            }
                        }

                        if (containmentCount == 0)
                            result.OuterLoops.Add(candidate);
                        else
                            result.IslandLoops.Add(candidate);
                    }

                    hatches.Add(result);
                    log.WriteLine("Sidewalk hatch " + result.Handle +
                        "; xref " + result.Xref +
                        "; loop count " + result.LoopCount +
                        "; outer loops used " + result.OuterLoops.Count +
                        "; islands ignored " + result.IslandLoops.Count +
                        (result.OuterLoops.Count > 1
                            ? "; MULTI-PANEL HATCH"
                            : "") + ".");
                }
                catch (Exception exception)
                {
                    foreach (Polyline boundary in result.Loops)
                        boundary.Dispose();
                    unsupported++;
                    log.WriteLine("Skipped sidewalk hatch " +
                        result.Handle + ": " + exception);
                }
            }

            bool SurfTraceInsideLoop(Polyline loop, Point2d point)
            {
                bool inside = false;
                int count = loop.NumberOfVertices;
                for (int i = 0, previous = count - 1;
                    i < count; previous = i++)
                {
                    Point2d a = loop.GetPoint2dAt(previous);
                    Point2d b = loop.GetPoint2dAt(i);
                    if (SurfTracePointSegmentDistance(point, a, b) < 1e-6)
                        return true;

                    if ((a.Y > point.Y) != (b.Y > point.Y) &&
                        point.X < a.X + (point.Y - a.Y) *
                            (b.X - a.X) / (b.Y - a.Y))
                        inside = !inside;
                }
                return inside;
            }

            bool SurfTraceInsideAny(
                List<SurfTraceHatch> hatches, Point2d point)
            {
                foreach (SurfTraceHatch hatch in hatches)
                    foreach (Polyline loop in hatch.OuterLoops)
                        if (SurfTraceInsideLoop(loop, point))
                            return true;

                return false;
            }

            void SurfTraceCollect(
                Transaction tr, ObjectId definitionId, Matrix3d transform,
                bool selectedAncestor, HashSet<string> selectedXrefs,
                HashSet<ObjectId> ancestors, Plane drawingPlane,
                string xrefPath,
                List<(Curve Geometry, string Type, string Xref)> curves,
                List<SurfTraceHatch> hatches,
                List<(Curve Geometry, string Type, string Xref)> sidewalkLines,
                System.IO.StreamWriter log, ref int unsupported)
            {
                if (!ancestors.Add(definitionId)) return;

                try
                {
                    BlockTableRecord definition =
                        (BlockTableRecord)tr.GetObject(definitionId, OpenMode.ForRead);
                    bool active = selectedAncestor ||
                        (definition.IsFromExternalReference &&
                            selectedXrefs.Contains(definition.Name));
                    string currentXrefPath = definition.IsFromExternalReference
                        ? (xrefPath.Length == 0
                            ? definition.Name
                            : xrefPath + "/" + definition.Name)
                        : xrefPath;

                    foreach (ObjectId id in definition)
                    {
                        Autodesk.AutoCAD.DatabaseServices.Entity entity =
                            tr.GetObject(id, OpenMode.ForRead)
                                as Autodesk.AutoCAD.DatabaseServices.Entity;
                        if (entity == null) continue;

                        BlockReference reference = entity as BlockReference;
                        if (reference != null)
                        {
                            SurfTraceCollect(tr, reference.BlockTableRecord,
                                transform * reference.BlockTransform, active,
                                selectedXrefs, ancestors, drawingPlane,
                                currentXrefPath,
                                curves, hatches, sidewalkLines,
                                log, ref unsupported);
                            continue;
                        }

                        if (!active) continue;
                        string type = SurfTraceLayerType(entity.Layer);

                        if (type == "SIDEWALK")
                        {
                            Hatch hatch = entity as Hatch;
                            if (hatch != null)
                            {
                                SurfTraceAddHatch(hatch, transform,
                                    currentXrefPath, hatches,
                                    log, ref unsupported);
                            }
                            else if (entity is Line ||
                                entity is Polyline ||
                                entity is Polyline2d ||
                                entity is Polyline3d)
                            {
                                try
                                {
                                    Curve sidewalkLine = (Curve)entity;
                                    if (sidewalkLine is Line)
                                    {
                                        SurfTraceAddProjectedCurve(sidewalkLine,
                                            transform, drawingPlane,
                                            sidewalkLines, "SIDEWALK",
                                            currentXrefPath);
                                    }
                                    else
                                    {
                                        DBObjectCollection pieces =
                                            new DBObjectCollection();
                                        sidewalkLine.Explode(pieces);
                                        try
                                        {
                                            foreach (
                                                Autodesk.AutoCAD.DatabaseServices.DBObject
                                                piece in pieces)
                                            {
                                                Curve pieceCurve = piece as Curve;
                                                if (pieceCurve != null)
                                                    SurfTraceAddProjectedCurve(
                                                        pieceCurve, transform,
                                                        drawingPlane,
                                                        sidewalkLines, "SIDEWALK",
                                                        currentXrefPath);
                                            }
                                        }
                                        finally
                                        {
                                            foreach (
                                                Autodesk.AutoCAD.DatabaseServices.DBObject
                                                piece in pieces)
                                                piece.Dispose();
                                        }
                                    }
                                }
                                catch (Exception exception)
                                {
                                    log.WriteLine("Sidewalk diagnostic linework " +
                                        entity.Handle.ToString() + ": " +
                                        exception);
                                }
                            }
                            continue;
                        }

                        if (type != "PAVEMENT") continue;
                        Curve source = entity as Curve;
                        if (source == null)
                        {
                            unsupported++;
                            log.WriteLine("Unsupported crossing object " +
                                entity.Handle.ToString() + " on " + entity.Layer);
                            continue;
                        }

                        try
                        {
                            if (source is Polyline || source is Polyline2d ||
                                source is Polyline3d)
                            {
                                DBObjectCollection pieces = new DBObjectCollection();
                                source.Explode(pieces);
                                try
                                {
                                    foreach (Autodesk.AutoCAD.DatabaseServices.DBObject piece
                                        in pieces)
                                    {
                                        Curve pieceCurve = piece as Curve;
                                        if (pieceCurve == null)
                                        {
                                            unsupported++;
                                            continue;
                                        }

                                        SurfTraceAddProjectedCurve(pieceCurve,
                                            transform, drawingPlane, curves, type,
                                            currentXrefPath);
                                    }
                                }
                                finally
                                {
                                    foreach (Autodesk.AutoCAD.DatabaseServices.DBObject piece
                                        in pieces)
                                        piece.Dispose();
                                }
                            }
                            else
                            {
                                SurfTraceAddProjectedCurve(source, transform,
                                    drawingPlane, curves, type,
                                    currentXrefPath);
                            }
                        }
                        catch (Exception exception)
                        {
                            unsupported++;
                            log.WriteLine("Crossing geometry " +
                                entity.Handle.ToString() + " on " + entity.Layer +
                                ": " + exception);
                        }
                    }
                }
                finally
                {
                    ancestors.Remove(definitionId);
                }
            }



            string SurfTraceCsvCell(string value)
            {
                return "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
            }


            string SurfTraceWriteProjectQuantities(
                string quantitiesFolder, List<SurfTraceProjectRow> rows,
                System.IO.StreamWriter log)
            {
                System.Globalization.CultureInfo invariant =
                    System.Globalization.CultureInfo.InvariantCulture;
                string path = System.IO.Path.Combine(
                    quantitiesFolder,
                    "Project_Install_Quantities_" +
                    DateTime.Now.ToString("yyyy-MM-dd_HHmm", invariant) + ".csv");

                double total = 0;
                double pavement = 0;
                double sidewalk = 0;
                double driveway = 0;
                double grass = 0;

                using (System.IO.StreamWriter csv =
                    new System.IO.StreamWriter(
                        path, false, new System.Text.UTF8Encoding(true)))
                {
                    csv.WriteLine(
                        "Source (Alignment/Pipe),Name or Handle,Total Length,Under Pavement,Under Sidewalk,Driveway (incl. in Sidewalk),Under Grass");

                    foreach (SurfTraceProjectRow row in rows)
                    {
                        double difference =
                            row.Pavement + row.Sidewalk + row.Grass -
                            row.Total;
                        if (Math.Abs(difference) > 0.01 ||
                            row.Pavement < -1e-8 ||
                            row.Sidewalk < -1e-8 ||
                            row.Grass < -1e-8 ||
                            row.Driveway < -1e-8 ||
                            row.Driveway > row.Sidewalk + 1e-8)
                        {
                            log.WriteLine("QUANTITY BALANCE ERROR: " +
                                row.Source + " " + row.Name +
                                "; difference " +
                                difference.ToString("F3", invariant) +
                                " ft; row not exported.");
                            continue;
                        }

                        csv.WriteLine(string.Join(",", new[]
                        {
                            SurfTraceCsvCell(row.Source),
                            SurfTraceCsvCell(row.Name),
                            row.Total.ToString("F3", invariant),
                            row.Pavement.ToString("F3", invariant),
                            row.Sidewalk.ToString("F3", invariant),
                            row.Driveway.ToString("F3", invariant),
                            row.Grass.ToString("F3", invariant)
                        }));

                        total += row.Total;
                        pavement += row.Pavement;
                        sidewalk += row.Sidewalk;
                        driveway += row.Driveway;
                        grass += row.Grass;
                    }

                    csv.WriteLine();
                    csv.WriteLine("UNDER PAVEMENT," +
                        pavement.ToString("F3", invariant));
                    csv.WriteLine("UNDER SIDEWALK," +
                        sidewalk.ToString("F3", invariant));
                    csv.WriteLine("UNDER GRASS," +
                        grass.ToString("F3", invariant));
                    csv.WriteLine("TOTAL," +
                        total.ToString("F3", invariant));
                    csv.WriteLine("Driveway portion of sidewalk," +
                        driveway.ToString("F3", invariant));
                }

                string totals = "PROJECT TOTALS (LF): UNDER PAVEMENT " +
                    pavement.ToString("F3", invariant) +
                    "; UNDER SIDEWALK " +
                    sidewalk.ToString("F3", invariant) +
                    "; UNDER GRASS " +
                    grass.ToString("F3", invariant) +
                    "; TOTAL " +
                    total.ToString("F3", invariant) +
                    "; Driveway (included in sidewalk) " +
                    driveway.ToString("F3", invariant);
                ed.WriteMessage("\n" + totals);
                log.WriteLine(totals);
                log.WriteLine("Project quantities: " + path);
                return path;
            }



            List<SurfTracePlanPick> SurfTracePickPlanPipes(
                System.IO.StreamWriter log)
            {
                List<SurfTracePlanPick> picks =
                    new List<SurfTracePlanPick>();

                while (true)
                {
                    // Prompt User off: no picking - all pipe on the proposed gas layers
                    if (!PromptForAnswers)
                        break;

                    PromptNestedEntityOptions options =
                        new PromptNestedEntityOptions(
                            "\nSelect proposed pipe in plan view, or press Enter for all pipe on " + ProposedGasLayerPrefix + "*: ");
                    options.AllowNone = true;
                    PromptNestedEntityResult answer =
                        ed.GetNestedEntity(options);

                    if (answer.Status == PromptStatus.Cancel)
                        return null;
                    if (answer.Status == PromptStatus.None)
                        break;
                    if (answer.Status != PromptStatus.OK)
                        continue;

                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        Curve pipe = tr.GetObject(
                            answer.ObjectId, OpenMode.ForRead) as Curve;
                        if (!(pipe is Line) &&
                            !(pipe is Polyline) &&
                            !(pipe is Polyline2d) &&
                            !(pipe is Polyline3d) &&
                            !(pipe is Arc))
                        {
                            ed.WriteMessage(
                                "\nNot pipe linework, pick again");
                            continue;
                        }

                        Point3d start;
                        Point3d end;
                        try
                        {
                            start = pipe.StartPoint.TransformBy(answer.Transform);
                            end = pipe.EndPoint.TransformBy(answer.Transform);
                        }
                        catch (Exception exception)
                        {
                            log.WriteLine("Unreadable plan pipe " +
                                pipe.Handle.ToString() + ": " + exception);
                            ed.WriteMessage(
                                "\nNot pipe linework, pick again");
                            continue;
                        }

                        bool duplicate = false;
                        foreach (SurfTracePlanPick previous in picks)
                        {
                            if (previous.Id != answer.ObjectId)
                                continue;

                            double startError =
                                Math.Pow(previous.Start.X - start.X, 2) +
                                Math.Pow(previous.Start.Y - start.Y, 2) +
                                Math.Pow(previous.Start.Z - start.Z, 2);
                            double endError =
                                Math.Pow(previous.End.X - end.X, 2) +
                                Math.Pow(previous.End.Y - end.Y, 2) +
                                Math.Pow(previous.End.Z - end.Z, 2);
                            if (startError < 1e-8 && endError < 1e-8)
                            {
                                duplicate = true;
                                break;
                            }
                        }

                        if (duplicate)
                            continue;

                        picks.Add(new SurfTracePlanPick
                        {
                            Id = answer.ObjectId,
                            Transform = answer.Transform,
                            Start = start,
                            End = end
                        });

                        try
                        {
                            pipe.Highlight();
                        }
                        catch (Exception exception)
                        {
                            log.WriteLine("Could not highlight plan pipe " +
                                pipe.Handle.ToString() + ": " + exception);
                        }
                    }
                }

                return picks;
            }

            void SurfTraceCollectPipes(
                Transaction tr, ObjectId definitionId, Matrix3d transform,
                HashSet<ObjectId> ancestors, Plane drawingPlane,
                List<SurfTracePipeRun> runs, System.IO.StreamWriter log)
            {
                if (!ancestors.Add(definitionId))
                    return;

                try
                {
                    BlockTableRecord definition =
                        (BlockTableRecord)tr.GetObject(
                            definitionId, OpenMode.ForRead);

                    foreach (ObjectId id in definition)
                    {
                        Autodesk.AutoCAD.DatabaseServices.Entity entity =
                            tr.GetObject(id, OpenMode.ForRead)
                                as Autodesk.AutoCAD.DatabaseServices.Entity;
                        if (entity == null)
                            continue;

                        BlockReference reference = entity as BlockReference;
                        if (reference != null)
                        {
                            SurfTraceCollectPipes(
                                tr, reference.BlockTableRecord,
                                transform * reference.BlockTransform,
                                ancestors, drawingPlane, runs, log);
                            continue;
                        }

                        string layer = entity.Layer;
                        layer = layer.Substring(layer.LastIndexOf('|') + 1);
                        if (!layer.StartsWith(ProposedGasLayerPrefix,
                            StringComparison.OrdinalIgnoreCase))
                            continue;

                        Curve source = entity as Curve;
                        if (!(source is Line) &&
                            !(source is Polyline) &&
                            !(source is Polyline2d) &&
                            !(source is Polyline3d) &&
                            !(source is Arc))
                            continue;

                        try
                        {
                            using (Curve copy = (Curve)source.Clone())
                            {
                                copy.TransformBy(transform);
                                Curve projected = copy.GetProjectedCurve(
                                    drawingPlane, Vector3d.ZAxis);
                                if (projected != null)
                                    runs.Add(new SurfTracePipeRun
                                    {
                                        Geometry = projected,
                                        Handle = entity.Handle.ToString()
                                    });
                            }
                        }
                        catch (Exception exception)
                        {
                            log.WriteLine("Skipped proposed pipe " +
                                entity.Handle.ToString() + ": " + exception);
                        }
                    }
                }
                finally
                {
                    ancestors.Remove(definitionId);
                }
            }

            double SurfTracePipeStation(
                List<Point2d> points, Point2d target, double length)
            {
                double closest = double.PositiveInfinity;
                double station = 0;
                double step = length / (points.Count - 1);

                for (int i = 1; i < points.Count; i++)
                {
                    Point2d a = points[i - 1];
                    Point2d b = points[i];
                    double dx = b.X - a.X;
                    double dy = b.Y - a.Y;
                    double denominator = dx * dx + dy * dy;
                    double fraction = denominator < 1e-16
                        ? 0
                        : Math.Max(0, Math.Min(1,
                            ((target.X - a.X) * dx +
                             (target.Y - a.Y) * dy) / denominator));
                    double error =
                        Math.Pow(target.X - a.X - fraction * dx, 2) +
                        Math.Pow(target.Y - a.Y - fraction * dy, 2);
                    if (error < closest)
                    {
                        closest = error;
                        station = Math.Min(
                            length, ((i - 1) + fraction) * step);
                    }
                }

                return Math.Sqrt(closest) <= 0.05
                    ? station : double.NaN;
            }

            // ======================= PLAN MODE (proposed pipe in plan view) =======================
            string SurfTraceRunPipes(
                string drawingFolder, string quantitiesFolder,
                HashSet<string> chosenXrefs, string priorityXref,
                List<SurfTracePlanPick> picks,
                System.IO.StreamWriter log)
            {
                System.Globalization.CultureInfo invariant =
                    System.Globalization.CultureInfo.InvariantCulture;

                Plane drawingPlane =
                    new Plane(Point3d.Origin, Vector3d.ZAxis);
                List<SurfTracePipeRun> runs =
                    new List<SurfTracePipeRun>();
                List<(Curve Geometry, string Type, string Xref)> eop =
                    new List<(Curve Geometry, string Type, string Xref)>();
                List<SurfTraceHatch> hatches =
                    new List<SurfTraceHatch>();
                List<(Curve Geometry, string Type, string Xref)> diagnostics =
                    new List<(Curve Geometry, string Type, string Xref)>();
                int unsupported = 0;

                try
                {
                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        BlockTable blocks = (BlockTable)tr.GetObject(
                            db.BlockTableId, OpenMode.ForRead);
                        ObjectId modelSpace =
                            blocks[BlockTableRecord.ModelSpace];

                        if (picks.Count == 0)
                        {
                            SurfTraceCollectPipes(
                                tr, modelSpace, Matrix3d.Identity,
                                new HashSet<ObjectId>(), drawingPlane,
                                runs, log);
                        }
                        else
                        {
                            foreach (SurfTracePlanPick pick in picks)
                            {
                                try
                                {
                                    Curve source = (Curve)tr.GetObject(
                                        pick.Id, OpenMode.ForRead);
                                    using (Curve copy = (Curve)source.Clone())
                                    {
                                        copy.TransformBy(pick.Transform);
                                        Curve projected = copy.GetProjectedCurve(
                                            drawingPlane, Vector3d.ZAxis);
                                        if (projected != null)
                                            runs.Add(new SurfTracePipeRun
                                            {
                                                Geometry = projected,
                                                Handle = source.Handle.ToString()
                                            });
                                    }
                                }
                                catch (Exception exception)
                                {
                                    log.WriteLine("Skipped selected plan pipe " +
                                        pick.Id + ": " + exception);
                                }
                            }
                        }

                        if (runs.Count > 0)
                        {
                            SurfTraceCollect(
                                tr, modelSpace, Matrix3d.Identity,
                                false, chosenXrefs, new HashSet<ObjectId>(),
                                drawingPlane, "", eop, hatches,
                                diagnostics, log, ref unsupported);
                        }
                        tr.Commit();
                    }

                    if (runs.Count == 0)
                    {
                        log.WriteLine("NO PIPE FOUND");
                        ed.WriteMessage("\nNO PIPE FOUND");
                        return "NO PIPE FOUND";
                    }

                    log.WriteLine("Proposed pipe runs collected: " +
                        runs.Count);
                    log.WriteLine("Readable sidewalk hatches: " +
                        hatches.Count);
                    log.WriteLine("Projected EOP pieces: " +
                        eop.Count);

                    System.Text.StringBuilder report =
                        new System.Text.StringBuilder();
                    report.AppendLine("EGSURFTRACE ProposedPipe");
                    report.AppendLine(
                        "Distances are 2D feet along each pipe object. No drawing objects were changed.");
                    List<SurfTraceProjectRow> projectRows =
                        new List<SurfTraceProjectRow>();
                    List<Curve> earlierRuns = new List<Curve>();

                    foreach (SurfTracePipeRun run in runs)
                    {
                        try
                        {
                            Curve geometry = run.Geometry;
                            double initialDistance =
                                geometry.GetDistanceAtParameter(
                                    geometry.StartParam);
                            double length =
                                geometry.GetDistanceAtParameter(
                                    geometry.EndParam) - initialDistance;

                            if (length < 0.5)
                            {
                                log.WriteLine("Skipped pipe segment " +
                                    run.Handle + ": shorter than 0.5 ft.");
                                continue;
                            }

                            int segmentCount =
                                (int)Math.Ceiling(length / 0.5);
                            if (segmentCount > 2000000)
                                throw new InvalidOperationException(
                                    "Pipe requires more than two million samples.");

                            List<Point2d> points = new List<Point2d>();
                            for (int i = 0; i <= segmentCount; i++)
                            {
                                Point3d position = geometry.GetPointAtDist(
                                    initialDistance +
                                    length * i / segmentCount);
                                points.Add(new Point2d(
                                    position.X, position.Y));
                            }

                            List<(double Station, string Xref)> crossings =
                                new List<(double Station, string Xref)>();
                            foreach ((Curve Geometry, string Type, string Xref)
                                source in eop)
                            {
                                try
                                {
                                    Point3dCollection intersections =
                                        new Point3dCollection();
                                    source.Geometry.IntersectWith(
                                        geometry, Intersect.OnBothOperands,
                                        drawingPlane, intersections,
                                        IntPtr.Zero, IntPtr.Zero);
                                    foreach (Point3d position in intersections)
                                    {
                                        double station = SurfTracePipeStation(
                                            points,
                                            new Point2d(position.X, position.Y),
                                            length);
                                        if (!double.IsNaN(station))
                                            crossings.Add((
                                                station, source.Xref));
                                    }
                                }
                                catch (Exception exception)
                                {
                                    log.WriteLine("Pipe " + run.Handle +
                                        ": EOP intersection failed: " +
                                        exception.Message);
                                }
                            }

                            List<double> sidewalkCrossings =
                                new List<double>();
                            foreach (SurfTraceHatch hatch in hatches)
                                foreach (Polyline boundary in hatch.OuterLoops)
                                {
                                    try
                                    {
                                        Point3dCollection intersections =
                                            new Point3dCollection();
                                        boundary.IntersectWith(
                                            geometry, Intersect.OnBothOperands,
                                            drawingPlane, intersections,
                                            IntPtr.Zero, IntPtr.Zero);
                                        foreach (Point3d position in intersections)
                                        {
                                            double station =
                                                SurfTracePipeStation(
                                                    points, new Point2d(
                                                        position.X, position.Y),
                                                    length);
                                            if (!double.IsNaN(station))
                                                sidewalkCrossings.Add(station);
                                        }
                                    }
                                    catch (Exception exception)
                                    {
                                        log.WriteLine("Pipe " + run.Handle +
                                            ": hatch " + hatch.Handle +
                                            " intersection failed: " +
                                            exception.Message);
                                    }
                                }

                            List<(double Start, double End)> covered =
                                new List<(double Start, double End)>();
                            List<(double Station, bool Covered)>
                                coverageSamples =
                                new List<(double Station, bool Covered)>();
                            for (double station = 0; ;)
                            {
                                int pointIndex = Math.Min(
                                    segmentCount,
                                    (int)Math.Round(
                                        station * segmentCount / length));
                                Point2d point = points[pointIndex];
                                bool found = false;

                                foreach ((Curve Geometry, string Type,
                                    string Xref) source in eop)
                                {
                                    if (!SurfTraceIsPrioritySource(
                                        source.Xref, priorityXref))
                                        continue;
                                    Point3d nearest =
                                        source.Geometry.GetClosestPointTo(
                                            new Point3d(
                                                point.X, point.Y, 0), false);
                                    double dx = nearest.X - point.X;
                                    double dy = nearest.Y - point.Y;
                                    if (dx * dx + dy * dy <= 625)
                                    {
                                        found = true;
                                        break;
                                    }
                                }

                                coverageSamples.Add((station, found));
                                if (station >= length - 1e-8)
                                    break;
                                station = Math.Min(
                                    length, station + 2.0);
                            }

                            for (int i = 0;
                                i < coverageSamples.Count; i++)
                            {
                                if (!coverageSamples[i].Covered ||
                                    (i > 0 &&
                                     coverageSamples[i - 1].Covered))
                                    continue;

                                int last = i;
                                while (last + 1 <
                                        coverageSamples.Count &&
                                    coverageSamples[last + 1].Covered)
                                    last++;

                                double start = i == 0 ? 0 :
                                    (coverageSamples[i - 1].Station +
                                     coverageSamples[i].Station) / 2;
                                double end =
                                    last == coverageSamples.Count - 1
                                    ? length :
                                    (coverageSamples[last].Station +
                                     coverageSamples[last + 1].Station) / 2;

                                if (covered.Count > 0 &&
                                    start - covered[covered.Count - 1].End <
                                        50)
                                {
                                    int previous = covered.Count - 1;
                                    covered[previous] = (
                                        covered[previous].Start, end);
                                }
                                else
                                    covered.Add((start, end));

                                i = last;
                            }

                            List<double> pavementStations =
                                new List<double>();
                            foreach ((double Station, string Xref)
                                crossing in crossings)
                            {
                                bool inPriorityCoverage =
                                    SurfTraceIsCovered(
                                        covered, crossing.Station);
                                bool isPriority =
                                    SurfTraceIsPrioritySource(
                                        crossing.Xref, priorityXref);
                                if (inPriorityCoverage == isPriority)
                                    pavementStations.Add(
                                        crossing.Station);
                            }

                            pavementStations.Sort();
                            List<(double First, double Last,
                                int Count)> edges =
                                new List<(double First, double Last,
                                    int Count)>();
                            foreach (double station in pavementStations)
                            {
                                if (edges.Count == 0 ||
                                    station - edges[edges.Count - 1].Last >
                                        4.0)
                                {
                                    edges.Add((station, station, 1));
                                }
                                else
                                {
                                    int index = edges.Count - 1;
                                    (double First, double Last, int Count)
                                        previous = edges[index];
                                    edges[index] = (
                                        previous.First, station,
                                        previous.Count + 1);
                                }
                            }

                            foreach ((double First, double Last,
                                int Count) edge in edges)
                                log.WriteLine("Pipe " + run.Handle +
                                    ": EOP group " +
                                    edge.First.ToString("F3", invariant) +
                                    "–" +
                                    edge.Last.ToString("F3", invariant) +
                                    "; " + edge.Count + " lines.");

                            sidewalkCrossings.Sort();
                            List<(double Station, bool Inside, bool Edge)>
                                samples =
                                new List<(double Station, bool Inside,
                                    bool Edge)>();
                            for (double station = 0; ;)
                            {
                                int index = Math.Min(
                                    segmentCount,
                                    (int)Math.Round(
                                        station * segmentCount / length));
                                Point2d point = points[index];
                                bool inside = false;
                                bool nearEdge = false;
                                foreach (SurfTraceHatch hatch in hatches)
                                {
                                    bool hatchInside =
                                        SurfTraceInsideAny(
                                            new List<SurfTraceHatch>
                                                { hatch }, point);
                                    if (hatchInside)
                                        inside = true;
                                    else if (
                                        SurfTraceBoundaryDistance(
                                            hatch, point) <= 1.0)
                                        nearEdge = true;
                                }

                                samples.Add((
                                    station, inside, nearEdge));
                                if (station >= length - 1e-8)
                                    break;
                                station = Math.Min(
                                    length, station + 2.0);
                            }

                            List<(double Start, double End)>
                                sidewalkRanges =
                                new List<(double Start, double End)>();
                            for (int i = 0; i < samples.Count; i++)
                            {
                                if (!samples[i].Inside &&
                                    !samples[i].Edge)
                                    continue;

                                double start = i == 0 ? 0 :
                                    (samples[i - 1].Station +
                                     samples[i].Station) / 2;
                                double end =
                                    i == samples.Count - 1
                                    ? length :
                                    (samples[i].Station +
                                     samples[i + 1].Station) / 2;

                                foreach (double crossing
                                    in sidewalkCrossings)
                                {
                                    if (Math.Abs(crossing - start) <= 2)
                                        start = crossing;
                                    if (Math.Abs(crossing - end) <= 2)
                                        end = crossing;
                                }

                                if (end <= start)
                                    continue;

                                if (sidewalkRanges.Count > 0 &&
                                    start <=
                                        sidewalkRanges[
                                            sidewalkRanges.Count - 1].End)
                                {
                                    int previous =
                                        sidewalkRanges.Count - 1;
                                    sidewalkRanges[previous] = (
                                        sidewalkRanges[previous].Start,
                                        Math.Max(
                                            sidewalkRanges[previous].End,
                                            end));
                                }
                                else
                                    sidewalkRanges.Add((start, end));
                            }

                            List<(double Start, double End)>
                                mergedSidewalk =
                                new List<(double Start, double End)>();
                            foreach ((double Start, double End) range
                                in sidewalkRanges)
                            {
                                if (mergedSidewalk.Count > 0 &&
                                    range.Start -
                                        mergedSidewalk[
                                            mergedSidewalk.Count - 1].End <
                                        3.0)
                                {
                                    int previous =
                                        mergedSidewalk.Count - 1;
                                    mergedSidewalk[previous] = (
                                        mergedSidewalk[previous].Start,
                                        Math.Max(
                                            mergedSidewalk[previous].End,
                                            range.End));
                                }
                                else
                                    mergedSidewalk.Add(range);
                            }

                            sidewalkRanges.Clear();
                            foreach ((double Start, double End) range
                                in mergedSidewalk)
                            {
                                if (range.End - range.Start >= 2)
                                    sidewalkRanges.Add((
                                        Math.Max(0, range.Start),
                                        Math.Min(length, range.End)));
                            }

                            List<(double Start, double End,
                                string Type)> zones =
                                new List<(double Start, double End,
                                    string Type)>();
                            double cursor = 0;

                            for (int gapIndex = 0;
                                gapIndex <= sidewalkRanges.Count;
                                gapIndex++)
                            {
                                double gapEnd =
                                    gapIndex == sidewalkRanges.Count
                                    ? length :
                                    sidewalkRanges[gapIndex].Start;
                                double gapStart = cursor;

                                if (gapEnd > gapStart + 1e-8)
                                {
                                    List<(double First, double Last,
                                        int Count)> gapEdges =
                                        new List<(double First,
                                            double Last, int Count)>();
                                    foreach ((double First, double Last,
                                        int Count) edge in edges)
                                    {
                                        double middle =
                                            (edge.First + edge.Last) / 2;
                                        if (middle >= gapStart - 1e-6 &&
                                            middle <= gapEnd + 1e-6)
                                            gapEdges.Add(edge);
                                    }

                                    bool firstGap =
                                        Math.Abs(gapStart) < 1e-6;
                                    bool lastGap =
                                        Math.Abs(gapEnd - length) < 1e-6;
                                    bool odd = gapEdges.Count % 2 != 0;

                                    if (odd && !firstGap && !lastGap)
                                    {
                                        log.WriteLine(
                                            "Pipe " + run.Handle +
                                            ": ODD EDGES IN GAP " +
                                            gapStart.ToString("F3", invariant) +
                                            "–" +
                                            gapEnd.ToString("F3", invariant) +
                                            "; classified GRASS.");
                                        zones.Add((
                                            gapStart, gapEnd, "GRASS"));
                                    }
                                    else
                                    {
                                        bool pavementOn =
                                            odd && firstGap && !lastGap;
                                        if (odd && lastGap)
                                            log.WriteLine(
                                                "Pipe " + run.Handle +
                                                ": ALIGNMENT ENDS IN PAVEMENT; applying end-gap rule.");

                                        double position = gapStart;
                                        foreach ((double First,
                                            double Last, int Count)
                                            edge in gapEdges)
                                        {
                                            double used = Math.Max(
                                                gapStart, Math.Min(
                                                    gapEnd,
                                                    pavementOn
                                                        ? edge.First
                                                        : edge.Last));
                                            log.WriteLine(
                                                "Pipe " + run.Handle +
                                                ": EOP group " +
                                                edge.First.ToString(
                                                    "F3", invariant) +
                                                "–" +
                                                edge.Last.ToString(
                                                    "F3", invariant) +
                                                "; switch " +
                                                (pavementOn
                                                    ? "OFF" : "ON") +
                                                " at " +
                                                used.ToString(
                                                    "F3", invariant) + ".");
                                            if (used > position + 1e-8)
                                                zones.Add((
                                                    position, used,
                                                    pavementOn
                                                        ? "PAVEMENT"
                                                        : "GRASS"));
                                            position = Math.Max(
                                                position, used);
                                            pavementOn = !pavementOn;
                                        }
                                        if (gapEnd > position + 1e-8)
                                            zones.Add((
                                                position, gapEnd,
                                                pavementOn
                                                    ? "PAVEMENT"
                                                    : "GRASS"));
                                    }
                                }

                                if (gapIndex < sidewalkRanges.Count)
                                {
                                    (double Start, double End) sidewalk =
                                        sidewalkRanges[gapIndex];
                                    zones.Add((
                                        sidewalk.Start,
                                        sidewalk.End,
                                        "SIDEWALK"));
                                    cursor = sidewalk.End;
                                }
                            }

                            List<(double Start, double End,
                                string Type)> finished =
                                new List<(double Start, double End,
                                    string Type)>();
                            foreach ((double Start, double End,
                                string Type) zone in zones)
                            {
                                string type = zone.Type;
                                if (type != "GRASS" &&
                                    zone.End - zone.Start < 1)
                                {
                                    log.WriteLine(
                                        "Pipe " + run.Handle + ": " +
                                        type + " stretch " +
                                        zone.Start.ToString(
                                            "F3", invariant) +
                                        "–" +
                                        zone.End.ToString(
                                            "F3", invariant) +
                                        " shorter than 1 ft; GRASS.");
                                    type = "GRASS";
                                }
                                if (finished.Count > 0 &&
                                    finished[finished.Count - 1].Type ==
                                        type)
                                {
                                    int previous = finished.Count - 1;
                                    finished[previous] = (
                                        finished[previous].Start,
                                        zone.End, type);
                                }
                                else
                                    finished.Add((
                                        zone.Start, zone.End, type));
                            }

                            zones = finished;
                            List<(double Start, double End)> driveways =
                                new List<(double Start, double End)>();
                            for (int i = 1;
                                i + 1 < zones.Count; i++)
                            {
                                (double Start, double End,
                                    string Type) gap = zones[i];
                                if (gap.Type != "GRASS" ||
                                    zones[i - 1].Type != "SIDEWALK" ||
                                    zones[i + 1].Type != "SIDEWALK" ||
                                    gap.End - gap.Start > 40.0)
                                    continue;

                                bool hasEdge = false;
                                foreach ((double First, double Last,
                                    int Count) edge in edges)
                                    if (edge.Last >= gap.Start - 1e-6 &&
                                        edge.First <= gap.End + 1e-6)
                                    {
                                        hasEdge = true;
                                        break;
                                    }
                                if (hasEdge)
                                    continue;

                                driveways.Add((
                                    gap.Start, gap.End));
                                zones[i] = (
                                    gap.Start, gap.End, "SIDEWALK");
                                log.WriteLine(
                                    "Pipe " + run.Handle +
                                    ": DRIVEWAY [" +
                                    gap.Start.ToString("F3", invariant) +
                                    "]–[" +
                                    gap.End.ToString("F3", invariant) +
                                    "] | length [" +
                                    (gap.End - gap.Start).ToString(
                                        "F3", invariant) + "]");
                            }

                            List<(double Start, double End)>
                                duplicateRanges =
                                new List<(double Start, double End)>();
                            double overlapStart =
                                double.NaN;

                            for (int i = 0; i < segmentCount; i++)
                            {
                                double start =
                                    length * i / segmentCount;
                                double end =
                                    length * (i + 1) / segmentCount;
                                double middle = (start + end) / 2;
                                Point3d position = geometry.GetPointAtDist(
                                    initialDistance + middle);
                                bool duplicate = false;

                                foreach (Curve previous in earlierRuns)
                                {
                                    try
                                    {
                                        Point3d nearest =
                                            previous.GetClosestPointTo(
                                                position, false);
                                        double dx =
                                            position.X - nearest.X;
                                        double dy =
                                            position.Y - nearest.Y;
                                        if (dx * dx + dy * dy <= 0.25)
                                        {
                                            duplicate = true;
                                            break;
                                        }
                                    }
                                    catch (Exception exception)
                                    {
                                        log.WriteLine(
                                            "Pipe overlap test failed: " +
                                            exception.Message);
                                    }
                                }

                                if (duplicate)
                                {
                                    if (double.IsNaN(overlapStart))
                                        overlapStart = start;
                                }
                                else if (!double.IsNaN(overlapStart))
                                {
                                    if (start - overlapStart > 5.0)
                                        duplicateRanges.Add((
                                            overlapStart, start));
                                    overlapStart = double.NaN;
                                }
                            }

                            if (!double.IsNaN(overlapStart) &&
                                length - overlapStart > 5.0)
                                duplicateRanges.Add((
                                    overlapStart, length));

                            foreach ((double Start, double End) range
                                in duplicateRanges)
                                log.WriteLine(
                                    "DUPLICATE PIPE OVERLAP: pipe " +
                                    run.Handle + ", " +
                                    range.Start.ToString("F3", invariant) +
                                    "–" +
                                    range.End.ToString("F3", invariant) +
                                    "; " +
                                    (range.End - range.Start).ToString(
                                        "F3", invariant) +
                                    " ft counted once.");

                            SurfTraceProjectRow row =
                                new SurfTraceProjectRow
                                {
                                    Source = "Pipe",
                                    Name = run.Handle
                                };

                            foreach ((double Start, double End,
                                string Type) zone in zones)
                            {
                                double retained =
                                    zone.End - zone.Start;
                                foreach ((double Start, double End)
                                    duplicate in duplicateRanges)
                                    retained -= Math.Max(
                                        0, Math.Min(
                                            zone.End, duplicate.End) -
                                        Math.Max(
                                            zone.Start, duplicate.Start));

                                retained = Math.Max(0, retained);
                                row.Total += retained;
                                if (zone.Type == "SIDEWALK")
                                    row.Sidewalk += retained;
                                else if (zone.Type == "PAVEMENT")
                                    row.Pavement += retained;
                                else
                                    row.Grass += retained;

                                report.AppendLine(
                                    "Pipe " + run.Handle + ": " +
                                    zone.Start.ToString("F3", invariant) +
                                    "–" +
                                    zone.End.ToString("F3", invariant) +
                                    " " + zone.Type +
                                    " | retained " +
                                    retained.ToString("F3", invariant) +
                                    " ft.");
                            }

                            foreach ((double Start, double End)
                                driveway in driveways)
                            {
                                double retained =
                                    driveway.End - driveway.Start;
                                foreach ((double Start, double End)
                                    duplicate in duplicateRanges)
                                    retained -= Math.Max(
                                        0, Math.Min(
                                            driveway.End, duplicate.End) -
                                        Math.Max(
                                            driveway.Start,
                                            duplicate.Start));
                                row.Driveway += Math.Max(
                                    0, retained);
                            }

                            report.AppendLine(
                                "Pipe " + run.Handle +
                                ": Total " +
                                row.Total.ToString("F3", invariant) +
                                "; PAVEMENT " +
                                row.Pavement.ToString("F3", invariant) +
                                "; SIDEWALK " +
                                row.Sidewalk.ToString("F3", invariant) +
                                "; GRASS " +
                                row.Grass.ToString("F3", invariant));
                            report.AppendLine(
                                "Driveway (included in sidewalk): " +
                                row.Driveway.ToString("F3", invariant) +
                                " ft.");

                            projectRows.Add(row);
                            earlierRuns.Add(geometry);
                        }
                        catch (Exception exception)
                        {
                            log.WriteLine("Pipe " + run.Handle +
                                ": " + exception);
                            report.AppendLine(
                                "Pipe " + run.Handle +
                                ": ERROR; skipped. " +
                                exception.Message);
                        }
                    }

                    string csvPath = SurfTraceWriteProjectQuantities(
                        quantitiesFolder, projectRows, log);
                    report.AppendLine("Project quantities: " +
                        csvPath);
                    return report.ToString();
                }
                finally
                {
                    foreach (SurfTracePipeRun run in runs)
                        run.Geometry.Dispose();
                    foreach ((Curve Geometry, string Type, string Xref)
                        source in eop)
                        source.Geometry.Dispose();
                    foreach ((Curve Geometry, string Type, string Xref)
                        source in diagnostics)
                        source.Geometry.Dispose();
                    foreach (SurfTraceHatch hatch in hatches)
                        foreach (Polyline loop in hatch.Loops)
                            loop.Dispose();
                    drawingPlane.Dispose();
                }
            }

            List<(double Start, double End)> SurfTraceMergeRanges(
                List<(double Start, double End)> ranges)
            {
                ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
                List<(double Start, double End)> merged =
                    new List<(double Start, double End)>();

                foreach ((double Start, double End) range in ranges)
                {
                    if (range.End <= range.Start)
                        continue;

                    if (merged.Count > 0 &&
                        range.Start <= merged[merged.Count - 1].End + 0.10)
                    {
                        int index = merged.Count - 1;
                        merged[index] = (
                            merged[index].Start,
                            Math.Max(merged[index].End, range.End));
                    }
                    else
                    {
                        merged.Add(range);
                    }
                }

                return merged;
            }

            double SurfTraceReadLength(List<(double Start, double End)> ranges)
            {
                double length = 0;
                foreach ((double Start, double End) range in ranges)
                    length += range.End - range.Start;
                return length;
            }

            void SurfTraceReadLogRanges(
                System.IO.StreamWriter log, string label,
                List<(double Start, double End)> ranges,
                System.Globalization.CultureInfo invariant)
            {
                if (ranges.Count == 0)
                {
                    log.WriteLine(label + ": none");
                    return;
                }

                foreach ((double Start, double End) range in ranges)
                    log.WriteLine(label + ": " +
                        range.Start.ToString("F3", invariant) + "–" +
                        range.End.ToString("F3", invariant));
            }

            List<(double Start, double End)> SurfTraceReadMerge(
                List<(double Start, double End)> ranges,
                List<(double Start, double End)> otherType,
                string type, System.IO.StreamWriter log,
                System.Globalization.CultureInfo invariant)
            {
                ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
                List<(double Start, double End)> merged =
                    new List<(double Start, double End)>();

                foreach ((double Start, double End) range in ranges)
                {
                    if (range.End <= range.Start)
                        continue;

                    if (merged.Count == 0)
                    {
                        merged.Add(range);
                        continue;
                    }

                    int index = merged.Count - 1;
                    (double Start, double End) previous = merged[index];
                    double gap = range.Start - previous.End;
                    bool blocked = false;
                    if (gap > 1e-8)
                    {
                        foreach ((double Start, double End) other in otherType)
                        {
                            if (other.Start < range.Start - 1e-8 &&
                                other.End > previous.End + 1e-8)
                            {
                                blocked = true;
                                break;
                            }
                        }
                    }

                    if (gap <= 5.0 + 1e-8 && !blocked)
                    {
                        if (gap > 1e-8)
                            log.WriteLine("MERGED " + type + " GAP: " +
                                previous.End.ToString("F3", invariant) + "–" +
                                range.Start.ToString("F3", invariant) +
                                " | length " + gap.ToString("F3", invariant) +
                                " ft.");
                        merged[index] = (
                            previous.Start, Math.Max(previous.End, range.End));
                    }
                    else
                    {
                        merged.Add(range);
                    }
                }

                return merged;
            }

            List<(double Start, double End)> SurfTraceReadUncovered(
                double start, double end,
                List<(double Start, double End)> sidewalk,
                List<(double Start, double End)> pavement)
            {
                List<(double Start, double End)> occupied =
                    new List<(double Start, double End)>();
                occupied.AddRange(sidewalk);
                occupied.AddRange(pavement);
                occupied.Sort((a, b) => a.Start.CompareTo(b.Start));

                List<(double Start, double End)> uncovered =
                    new List<(double Start, double End)>();
                double cursor = start;
                foreach ((double Start, double End) range in occupied)
                {
                    if (range.Start > cursor + 1e-8)
                        uncovered.Add((cursor, Math.Min(end, range.Start)));
                    cursor = Math.Max(cursor, range.End);
                }
                if (cursor < end - 1e-8)
                    uncovered.Add((cursor, end));
                return uncovered;
            }

            List<(double Start, double End)> SurfTraceRemoveSidewalk(
                List<(double Start, double End)> pavement,
                List<(double Start, double End)> sidewalk)
            {
                List<(double Start, double End)> remaining =
                    new List<(double Start, double End)>();

                foreach ((double Start, double End) pavementRange in pavement)
                {
                    double cursor = pavementRange.Start;
                    foreach ((double Start, double End) sidewalkRange in sidewalk)
                    {
                        if (sidewalkRange.End <= cursor)
                            continue;
                        if (sidewalkRange.Start >= pavementRange.End)
                            break;

                        if (sidewalkRange.Start > cursor)
                            remaining.Add((
                                cursor,
                                Math.Min(sidewalkRange.Start, pavementRange.End)));

                        cursor = Math.Max(cursor, sidewalkRange.End);
                        if (cursor >= pavementRange.End)
                            break;
                    }

                    if (cursor < pavementRange.End)
                        remaining.Add((cursor, pavementRange.End));
                }

                return remaining;
            }

            string SurfTraceReadExisting()
            {
                string drawingFolder =
                    System.IO.Path.GetDirectoryName(doc.Name);
                string logPath = System.IO.Path.Combine(
                    drawingFolder, ReadLogFileName);
                System.Globalization.CultureInfo invariant =
                    System.Globalization.CultureInfo.InvariantCulture;

                using (System.IO.StreamWriter log =
                    new System.IO.StreamWriter(logPath, false))
                {
                    log.AutoFlush = true;
                    log.WriteLine("EGSURFTRACE Read " +
                        DateTime.Now.ToString("O"));

                    ed.WriteMessage(
                        "\nSelect profile views to include in this quantity report: ");
                    PromptSelectionResult selection = ed.GetSelection();
                    if (selection.Status != PromptStatus.OK)
                    {
                        string message =
                            "No valid profile views selected.";
                        log.WriteLine(message);
                        ed.WriteMessage("\n" + message);
                        return message;
                    }

                    List<(ObjectId Id, ObjectId AlignmentId,
                        string ViewName, string ViewHandle,
                        string AlignmentName, double Start, double End)> views =
                        new List<(ObjectId Id, ObjectId AlignmentId,
                            string ViewName, string ViewHandle,
                            string AlignmentName, double Start, double End)>();
                    HashSet<ObjectId> seen = new HashSet<ObjectId>();

                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        foreach (SelectedObject selected in selection.Value)
                        {
                            if (selected == null || !seen.Add(selected.ObjectId))
                                continue;

                            try
                            {
                                ProfileView view = tr.GetObject(
                                    selected.ObjectId, OpenMode.ForRead)
                                    as ProfileView;
                                if (view == null)
                                    continue;

                                Alignment alignment = (Alignment)tr.GetObject(
                                    view.AlignmentId, OpenMode.ForRead);
                                views.Add((
                                    selected.ObjectId,
                                    view.AlignmentId,
                                    view.Name,
                                    view.Handle.ToString(),
                                    alignment.Name,
                                    view.StationStart,
                                    view.StationEnd));
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine(
                                    "Skipped selected object " +
                                    selected.ObjectId + ": " + exception);
                            }
                        }
                    }

                    if (views.Count == 0)
                    {
                        string message =
                            "No valid profile views selected.";
                        log.WriteLine(message);
                        ed.WriteMessage("\n" + message);
                        return message;
                    }

                    views.Sort((a, b) =>
                    {
                        int comparison = SurfTraceTrailingNumber(a.AlignmentName)
                            .CompareTo(
                                SurfTraceTrailingNumber(b.AlignmentName));
                        if (comparison != 0) return comparison;

                        comparison = StringComparer.OrdinalIgnoreCase.Compare(
                            a.AlignmentName, b.AlignmentName);
                        if (comparison != 0) return comparison;

                        comparison = a.Start.CompareTo(b.Start);
                        if (comparison != 0) return comparison;

                        return StringComparer.OrdinalIgnoreCase.Compare(
                            a.ViewHandle, b.ViewHandle);
                    });

                    string referencesFolder = null;
                    System.IO.DirectoryInfo directory =
                        new System.IO.DirectoryInfo(drawingFolder);
                    while (directory != null)
                    {
                        string candidate = System.IO.Path.Combine(
                            directory.FullName, ReferencesFolderName);
                        if (System.IO.Directory.Exists(candidate))
                        {
                            referencesFolder = candidate;
                            break;
                        }
                        directory = directory.Parent;
                    }

                    if (referencesFolder == null)
                    {
                        using (System.Windows.Forms.FolderBrowserDialog browser =
                            new System.Windows.Forms.FolderBrowserDialog())
                        {
                            browser.Description =
                                "Select the project's References folder";
                            if (browser.ShowDialog() !=
                                System.Windows.Forms.DialogResult.OK)
                            {
                                log.WriteLine(
                                    "References folder not selected; no files created.");
                                return "EGSURFTRACE Read: References folder not selected.";
                            }
                            referencesFolder = browser.SelectedPath;
                        }

                        if (!string.Equals(
                            System.IO.Path.GetFileName(
                                referencesFolder.TrimEnd(
                                    System.IO.Path.DirectorySeparatorChar)),
                            ReferencesFolderName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            log.WriteLine(
                                "Selected folder is not named References.");
                            return "EGSURFTRACE Read: Selected folder is not named References.";
                        }
                    }

                    string quantitiesFolder = System.IO.Path.Combine(
                        referencesFolder, QuantitiesFolderName);
                    System.IO.Directory.CreateDirectory(quantitiesFolder);

                    string timestamp =
                        DateTime.Now.ToString("yyyy-MM-dd_HHmm", invariant);
                    string csvPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_" +
                        timestamp + ".csv");
                    string summaryPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_Summary_" +
                        timestamp + ".csv");

                    System.Text.StringBuilder report =
                        new System.Text.StringBuilder();
                    report.AppendLine(
                        "Drawing File,Profile View,Alignment,Start Station,End Station,View Length,Grass Length,Sidewalk Length,EOP/Pavement Length,Status/Notes,Trace Coverage Before Adjustment,Residual Length Absorbed,Quantity Check");

                    double totalView = 0;
                    double totalGrass = 0;
                    double totalSidewalk = 0;
                    double totalPavement = 0;
                    Dictionary<ObjectId, double> countedThrough =
                        new Dictionary<ObjectId, double>();

                    using (System.IO.StreamWriter csv =
                        new System.IO.StreamWriter(
                            csvPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        csv.WriteLine(
                            "Drawing File,Profile View,Alignment,Start Station,End Station,View Length,Grass Length,Sidewalk Length,EOP/Pavement Length,Status/Notes,Trace Coverage Before Adjustment,Residual Length Absorbed,Quantity Check");

                        foreach ((ObjectId Id, ObjectId AlignmentId,
                            string ViewName, string ViewHandle,
                            string AlignmentName, double Start, double End)
                            selectedView in views)
                        {
                            double effectiveStart = selectedView.Start;
                            double previousEnd;
                            string notes = "";

                            if (countedThrough.TryGetValue(
                                selectedView.AlignmentId, out previousEnd) &&
                                previousEnd > effectiveStart)
                            {
                                double overlapEnd =
                                    Math.Min(previousEnd, selectedView.End);
                                log.WriteLine(
                                    "OVERLAPPING VIEWS: " +
                                    selectedView.AlignmentName + " / " +
                                    selectedView.ViewName + " (" +
                                    selectedView.ViewHandle + ") overlaps an earlier selected view at " +
                                    effectiveStart.ToString("F3", invariant) +
                                    "–" +
                                    overlapEnd.ToString("F3", invariant) +
                                    "; overlap assigned to earlier view.");
                                notes = "OVERLAP ASSIGNED TO EARLIER VIEW";
                                effectiveStart =
                                    Math.Min(selectedView.End, previousEnd);
                            }

                            countedThrough[selectedView.AlignmentId] =
                                Math.Max(
                                    countedThrough.ContainsKey(
                                        selectedView.AlignmentId)
                                        ? countedThrough[selectedView.AlignmentId]
                                        : selectedView.Start,
                                    selectedView.End);

                            double viewLength = Math.Max(
                                0, selectedView.End - effectiveStart);
                            double grass = 0;
                            double sidewalkLength = 0;
                            double pavementLength = 0;
                            int taggedCount = 0;
                            int untaggedCount = 0;
                            double coverageBeforeAdjustment = 0;
                            double residualAbsorbed = 0;
                            bool quantityCheckPassed = false;

                            log.WriteLine(
                                "View: " + selectedView.ViewName +
                                " | handle: " + selectedView.ViewHandle +
                                " | alignment: " + selectedView.AlignmentName);
                            log.WriteLine(
                                "Original StationStart and StationEnd: " +
                                selectedView.Start.ToString("F3", invariant) +
                                "–" + selectedView.End.ToString("F3", invariant));
                            log.WriteLine(
                                "Adjusted station range after selected-view overlap: " +
                                effectiveStart.ToString("F3", invariant) +
                                "–" + selectedView.End.ToString("F3", invariant));

                            try
                            {
                                List<(double Start, double End)> sidewalkRanges =
                                    new List<(double Start, double End)>();
                                List<(double Start, double End)> pavementRanges =
                                    new List<(double Start, double End)>();

                                using (Transaction tr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)tr.GetObject(
                                        selectedView.Id, OpenMode.ForRead);
                                    Extents3d viewExtents =
                                        view.GeometricExtents;

                                    BlockTable blocks = (BlockTable)tr.GetObject(
                                        db.BlockTableId, OpenMode.ForRead);
                                    BlockTableRecord modelSpace =
                                        (BlockTableRecord)tr.GetObject(
                                            blocks[BlockTableRecord.ModelSpace],
                                            OpenMode.ForRead);

                                    foreach (ObjectId entityId in modelSpace)
                                    {
                                        Polyline trace = tr.GetObject(
                                            entityId, OpenMode.ForRead)
                                            as Polyline;
                                        if (trace == null)
                                            continue;

                                        string layerType;
                                        if (string.Equals(
                                            trace.Layer, PavementTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                            layerType = "PAVEMENT";
                                        else if (string.Equals(
                                            trace.Layer, SidewalkTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                            layerType = "SIDEWALK";
                                        else
                                            continue;

                                        try
                                        {
                                            bool tagged = false;
                                            string type = layerType;
                                            double minimum = double.PositiveInfinity;
                                            double maximum = double.NegativeInfinity;

                                            using (ResultBuffer data =
                                                trace.GetXDataForApplication(
                                                    "KH_SURFTRACE"))
                                            {
                                                if (data != null)
                                                {
                                                    TypedValue[] values = data.AsArray();
                                                    if (values.Length < 2 ||
                                                        values[1].TypeCode != 1000 ||
                                                        !string.Equals(
                                                            values[1].Value as string,
                                                            selectedView.ViewHandle,
                                                            StringComparison.OrdinalIgnoreCase))
                                                        continue;

                                                    tagged = true;
                                                    if (values.Length < 5 ||
                                                        values[2].TypeCode != 1000 ||
                                                        values[3].TypeCode != 1040 ||
                                                        values[4].TypeCode != 1040)
                                                    {
                                                        log.WriteLine(
                                                            "Skipped tagged polyline " +
                                                            trace.Handle.ToString() +
                                                            ": incomplete KH_SURFTRACE XData station range.");
                                                        continue;
                                                    }

                                                    string storedType =
                                                        values[2].Value as string;
                                                    if (!string.Equals(
                                                            storedType, "SIDEWALK",
                                                            StringComparison.OrdinalIgnoreCase) &&
                                                        !string.Equals(
                                                            storedType, "PAVEMENT",
                                                            StringComparison.OrdinalIgnoreCase))
                                                    {
                                                        log.WriteLine(
                                                            "Skipped tagged polyline " +
                                                            trace.Handle.ToString() +
                                                            ": invalid XData trace type.");
                                                        continue;
                                                    }

                                                    type = string.Equals(
                                                        storedType, "SIDEWALK",
                                                        StringComparison.OrdinalIgnoreCase)
                                                        ? "SIDEWALK" : "PAVEMENT";
                                                    minimum = Convert.ToDouble(
                                                        values[3].Value, invariant);
                                                    maximum = Convert.ToDouble(
                                                        values[4].Value, invariant);

                                                    log.WriteLine(
                                                        "Raw XData trace range " +
                                                        trace.Handle.ToString() +
                                                        " (" + type + "): " +
                                                        minimum.ToString("F3", invariant) +
                                                        "–" +
                                                        maximum.ToString("F3", invariant));
                                                }
                                            }

                                            if (!tagged)
                                            {
                                                Extents3d traceExtents =
                                                    trace.GeometricExtents;
                                                if (traceExtents.MaxPoint.X <
                                                        viewExtents.MinPoint.X ||
                                                    traceExtents.MinPoint.X >
                                                        viewExtents.MaxPoint.X ||
                                                    traceExtents.MaxPoint.Y <
                                                        viewExtents.MinPoint.Y ||
                                                    traceExtents.MinPoint.Y >
                                                        viewExtents.MaxPoint.Y)
                                                    continue;

                                                int validVertices = 0;
                                                for (int vertex = 0;
                                                    vertex < trace.NumberOfVertices;
                                                    vertex++)
                                                {
                                                    Point2d point =
                                                        trace.GetPoint2dAt(vertex);
                                                    double station = 0;
                                                    double elevation = 0;
                                                    bool converted;

                                                    try
                                                    {
                                                        converted =
                                                            view.FindStationAndElevationAtXY(
                                                                point.X, point.Y,
                                                                ref station,
                                                                ref elevation);
                                                    }
                                                    catch (Exception exception)
                                                    {
                                                        log.WriteLine(
                                                            "Polyline " +
                                                            trace.Handle.ToString() +
                                                            ", vertex " + vertex +
                                                            ": station conversion failed: " +
                                                            exception.Message);
                                                        continue;
                                                    }

                                                    if (!converted ||
                                                        double.IsNaN(station) ||
                                                        double.IsInfinity(station) ||
                                                        station <
                                                            selectedView.Start - 0.01 ||
                                                        station >
                                                            selectedView.End + 0.01)
                                                        continue;

                                                    validVertices++;
                                                    minimum = Math.Min(
                                                        minimum, station);
                                                    maximum = Math.Max(
                                                        maximum, station);
                                                }

                                                if (validVertices < 2)
                                                {
                                                    log.WriteLine(
                                                        "Skipped untagged polyline " +
                                                        trace.Handle.ToString() +
                                                        ": fewer than two vertices converted to stations in this view.");
                                                    continue;
                                                }

                                                log.WriteLine(
                                                    "Vertex-derived range " +
                                                    trace.Handle.ToString() +
                                                    " (" + type + "): " +
                                                    minimum.ToString("F3", invariant) +
                                                    "–" +
                                                    maximum.ToString("F3", invariant));
                                            }

                                            if (double.IsNaN(minimum) ||
                                                double.IsInfinity(minimum) ||
                                                double.IsNaN(maximum) ||
                                                double.IsInfinity(maximum) ||
                                                maximum <= minimum)
                                            {
                                                log.WriteLine(
                                                    "Skipped polyline " +
                                                    trace.Handle.ToString() +
                                                    ": invalid station range.");
                                                continue;
                                            }

                                            double start = Math.Max(
                                                effectiveStart, minimum);
                                            double end = Math.Min(
                                                selectedView.End, maximum);
                                            if (end <= start)
                                            {
                                                log.WriteLine(
                                                    "Polyline " +
                                                    trace.Handle.ToString() +
                                                    ": range lies outside the adjusted selected view.");
                                                continue;
                                            }

                                            if (start > effectiveStart &&
                                                start - effectiveStart <= 5.0)
                                            {
                                                log.WriteLine(
                                                    "SNAPPED TRACE TO VIEW START: " +
                                                    start.ToString("F3", invariant) +
                                                    " → " +
                                                    effectiveStart.ToString(
                                                        "F3", invariant));
                                                start = effectiveStart;
                                            }

                                            if (end < selectedView.End &&
                                                selectedView.End - end <= 5.0)
                                            {
                                                log.WriteLine(
                                                    "SNAPPED TRACE TO VIEW END: " +
                                                    end.ToString("F3", invariant) +
                                                    " → " +
                                                    selectedView.End.ToString(
                                                        "F3", invariant));
                                                end = selectedView.End;
                                            }

                                            log.WriteLine(
                                                "Snapped range " +
                                                trace.Handle.ToString() +
                                                " (" + type + "): " +
                                                start.ToString("F3", invariant) +
                                                "–" +
                                                end.ToString("F3", invariant));

                                            if (tagged)
                                                taggedCount++;
                                            else
                                                untaggedCount++;

                                            if (type == "SIDEWALK")
                                                sidewalkRanges.Add((start, end));
                                            else
                                                pavementRanges.Add((start, end));
                                        }
                                        catch (Exception exception)
                                        {
                                            log.WriteLine(
                                                "Skipped unreadable polyline " +
                                                trace.Handle.ToString() +
                                                ": " + exception);
                                        }
                                    }
                                }

                                log.WriteLine(
                                    "Tagged trace polylines found: " + taggedCount);
                                log.WriteLine(
                                    "Untagged trace polylines found: " + untaggedCount);

                                List<(double Start, double End)> rawSidewalk =
                                    new List<(double Start, double End)>(
                                        sidewalkRanges);
                                List<(double Start, double End)> rawPavement =
                                    new List<(double Start, double End)>(
                                        pavementRanges);

                                sidewalkRanges = SurfTraceReadMerge(
                                    rawSidewalk, rawPavement, "SIDEWALK",
                                    log, invariant);
                                pavementRanges = SurfTraceReadMerge(
                                    rawPavement, rawSidewalk, "PAVEMENT",
                                    log, invariant);
                                SurfTraceReadLogRanges(
                                    log, "Merged SIDEWALK", sidewalkRanges,
                                    invariant);
                                SurfTraceReadLogRanges(
                                    log, "Merged PAVEMENT", pavementRanges,
                                    invariant);

                                pavementRanges = SurfTraceRemoveSidewalk(
                                    pavementRanges, sidewalkRanges);
                                SurfTraceReadLogRanges(
                                    log, "PAVEMENT after SIDEWALK priority",
                                    pavementRanges, invariant);

                                List<(double Start, double End)> uncovered =
                                    SurfTraceReadUncovered(
                                        effectiveStart, selectedView.End,
                                        sidewalkRanges, pavementRanges);
                                SurfTraceReadLogRanges(
                                    log,
                                    "Remaining uncovered range before grass assignment",
                                    uncovered, invariant);

                                double initialSidewalk =
                                    SurfTraceReadLength(sidewalkRanges);
                                double initialPavement =
                                    SurfTraceReadLength(pavementRanges);
                                coverageBeforeAdjustment = viewLength > 0
                                    ? 100.0 * (initialSidewalk +
                                        initialPavement) / viewLength
                                    : 0;

                                bool allResidualsSmall = true;
                                foreach ((double Start, double End) gap
                                    in uncovered)
                                    if (gap.End - gap.Start > 5.0 + 1e-8)
                                        allResidualsSmall = false;

                                if (viewLength > 0 && allResidualsSmall &&
                                    initialPavement <= 1e-8 &&
                                    initialSidewalk / viewLength >= 0.95)
                                {
                                    residualAbsorbed =
                                        viewLength - initialSidewalk;
                                    sidewalkRanges.Clear();
                                    sidewalkRanges.Add((
                                        effectiveStart, selectedView.End));
                                    pavementRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW DOMINANCE: SIDEWALK; residual absorbed " +
                                        residualAbsorbed.ToString("F3", invariant) +
                                        " ft.");
                                }
                                else if (viewLength > 0 &&
                                    allResidualsSmall &&
                                    initialSidewalk <= 1e-8 &&
                                    initialPavement / viewLength >= 0.95)
                                {
                                    residualAbsorbed =
                                        viewLength - initialPavement;
                                    pavementRanges.Clear();
                                    pavementRanges.Add((
                                        effectiveStart, selectedView.End));
                                    sidewalkRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW DOMINANCE: PAVEMENT; residual absorbed " +
                                        residualAbsorbed.ToString("F3", invariant) +
                                        " ft.");
                                }
                                else
                                {
                                    foreach ((double Start, double End) gap
                                        in uncovered)
                                    {
                                        double gapLength =
                                            gap.End - gap.Start;
                                        if (gapLength > 5.0 + 1e-8)
                                            continue;

                                        string leftType = "";
                                        string rightType = "";
                                        double leftLength = 0;
                                        double rightLength = 0;

                                        foreach ((double Start, double End)
                                            range in sidewalkRanges)
                                        {
                                            if (Math.Abs(range.End -
                                                gap.Start) <= 1e-8)
                                            {
                                                leftType = "SIDEWALK";
                                                leftLength =
                                                    range.End - range.Start;
                                            }
                                            if (Math.Abs(range.Start -
                                                gap.End) <= 1e-8)
                                            {
                                                rightType = "SIDEWALK";
                                                rightLength =
                                                    range.End - range.Start;
                                            }
                                        }
                                        foreach ((double Start, double End)
                                            range in pavementRanges)
                                        {
                                            if (Math.Abs(range.End -
                                                gap.Start) <= 1e-8)
                                            {
                                                leftType = "PAVEMENT";
                                                leftLength =
                                                    range.End - range.Start;
                                            }
                                            if (Math.Abs(range.Start -
                                                gap.End) <= 1e-8)
                                            {
                                                rightType = "PAVEMENT";
                                                rightLength =
                                                    range.End - range.Start;
                                            }
                                        }

                                        string assignedType = "";
                                        if (leftType.Length == 0)
                                            assignedType = rightType;
                                        else if (rightType.Length == 0 ||
                                            leftType == rightType)
                                            assignedType = leftType;
                                        else if (leftLength >
                                            rightLength + 1e-8)
                                            assignedType = leftType;
                                        else if (rightLength >
                                            leftLength + 1e-8)
                                            assignedType = rightType;
                                        else
                                        {
                                            log.WriteLine(
                                                "AMBIGUOUS TRACE GAP - REVIEW: " +
                                                gap.Start.ToString(
                                                    "F3", invariant) + "–" +
                                                gap.End.ToString(
                                                    "F3", invariant) +
                                                "; different adjacent types have equal-length sides; counted as GRASS.");
                                            notes = notes.Length == 0
                                                ? "AMBIGUOUS TRACE GAP - REVIEW"
                                                : notes +
                                                    "; AMBIGUOUS TRACE GAP - REVIEW";
                                        }

                                        if (assignedType.Length == 0)
                                            continue;

                                        if (assignedType == "SIDEWALK")
                                            sidewalkRanges.Add(gap);
                                        else
                                            pavementRanges.Add(gap);
                                        residualAbsorbed += gapLength;
                                        log.WriteLine(
                                            "ABSORBED " + assignedType +
                                            " RESIDUAL: " +
                                            gap.Start.ToString(
                                                "F3", invariant) + "–" +
                                            gap.End.ToString(
                                                "F3", invariant) +
                                            " | length " +
                                            gapLength.ToString(
                                                "F3", invariant) + " ft.");
                                    }

                                    sidewalkRanges =
                                        SurfTraceReadMerge(
                                            sidewalkRanges,
                                            new List<(double Start, double End)>(),
                                            "SIDEWALK", log, invariant);
                                    pavementRanges =
                                        SurfTraceReadMerge(
                                            pavementRanges, sidewalkRanges,
                                            "PAVEMENT", log, invariant);
                                    pavementRanges =
                                        SurfTraceRemoveSidewalk(
                                            pavementRanges, sidewalkRanges);
                                }

                                List<(double Start, double End)> grassRanges =
                                    SurfTraceReadUncovered(
                                        effectiveStart, selectedView.End,
                                        sidewalkRanges, pavementRanges);

                                if (taggedCount + untaggedCount == 0)
                                {
                                    notes = notes.Length == 0
                                        ? "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS"
                                        : notes +
                                            "; NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS";
                                    log.WriteLine(
                                        "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS");
                                }

                                SurfTraceReadLogRanges(
                                    log, "Final GRASS ranges",
                                    grassRanges, invariant);
                                SurfTraceReadLogRanges(
                                    log, "Final SIDEWALK ranges",
                                    sidewalkRanges, invariant);
                                SurfTraceReadLogRanges(
                                    log, "Final PAVEMENT ranges",
                                    pavementRanges, invariant);

                                grass = SurfTraceReadLength(grassRanges);
                                sidewalkLength =
                                    SurfTraceReadLength(sidewalkRanges);
                                pavementLength =
                                    SurfTraceReadLength(pavementRanges);

                                double balance = grass +
                                    sidewalkLength + pavementLength -
                                    viewLength;
                                quantityCheckPassed =
                                    Math.Abs(balance) <= 0.01 &&
                                    grass >= -1e-8 &&
                                    sidewalkLength >= -1e-8 &&
                                    pavementLength >= -1e-8;
                                log.WriteLine(
                                    "Final quantity balance: " +
                                    balance.ToString("F3", invariant) +
                                    " ft; " +
                                    (quantityCheckPassed
                                        ? "PASS" : "QUANTITY BALANCE ERROR"));
                                if (!quantityCheckPassed)
                                {
                                    log.WriteLine(
                                        "QUANTITY BALANCE ERROR: " +
                                        selectedView.ViewName +
                                        "; quantities withheld from CSV and totals.");
                                    notes = notes.Length == 0
                                        ? "QUANTITY BALANCE ERROR - REVIEW"
                                        : notes +
                                            "; QUANTITY BALANCE ERROR - REVIEW";
                                }
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine(
                                    "View read failed: " +
                                    selectedView.ViewName + " (" +
                                    selectedView.ViewHandle + "): " +
                                    exception);
                                notes = notes.Length == 0
                                    ? "VIEW READ ERROR - REVIEW"
                                    : notes +
                                        "; VIEW READ ERROR - REVIEW";
                                grass = 0;
                                sidewalkLength = 0;
                                pavementLength = 0;
                                quantityCheckPassed = false;
                                log.WriteLine(
                                    "Final quantity balance: NOT CHECKED; view quantities withheld.");
                            }

                            log.WriteLine(
                                "Totals: Grass " +
                                grass.ToString("F3", invariant) +
                                " LF; Sidewalk " +
                                sidewalkLength.ToString("F3", invariant) +
                                " LF; Pavement " +
                                pavementLength.ToString("F3", invariant) +
                                " LF; Counted view length " +
                                viewLength.ToString("F3", invariant) +
                                " LF; status: " +
                                (notes.Length == 0 ? "OK" : notes));

                            if (quantityCheckPassed)
                            {
                                totalView += viewLength;
                                totalGrass += grass;
                                totalSidewalk += sidewalkLength;
                                totalPavement += pavementLength;
                            }

                            string row = string.Join(",", new[]
                            {
                                SurfTraceCsvCell(
                                    System.IO.Path.GetFileName(doc.Name)),
                                SurfTraceCsvCell(selectedView.ViewName),
                                SurfTraceCsvCell(selectedView.AlignmentName),
                                selectedView.Start.ToString("F3", invariant),
                                selectedView.End.ToString("F3", invariant),
                                quantityCheckPassed
                                    ? viewLength.ToString("F3", invariant) : "",
                                quantityCheckPassed
                                    ? grass.ToString("F3", invariant) : "",
                                quantityCheckPassed
                                    ? sidewalkLength.ToString("F3", invariant) : "",
                                quantityCheckPassed
                                    ? pavementLength.ToString("F3", invariant) : "",
                                SurfTraceCsvCell(
                                    notes.Length == 0 ? "OK" : notes),
                                coverageBeforeAdjustment.ToString(
                                    "F2", invariant) + "%",
                                residualAbsorbed.ToString("F3", invariant),
                                SurfTraceCsvCell(
                                    quantityCheckPassed
                                        ? "PASS" : "QUANTITY BALANCE ERROR - REVIEW")
                            });
                            csv.WriteLine(row);
                            report.AppendLine(row);
                        }

                        csv.WriteLine();
                        csv.WriteLine("SELECTED VIEW TOTALS");
                        csv.WriteLine(
                            "Total View Length," +
                            totalView.ToString("F3", invariant));
                        csv.WriteLine(
                            "Total Grass," +
                            totalGrass.ToString("F3", invariant));
                        csv.WriteLine(
                            "Total Sidewalk," +
                            totalSidewalk.ToString("F3", invariant));
                        csv.WriteLine(
                            "Total EOP/Pavement," +
                            totalPavement.ToString("F3", invariant));
                    }

                    using (System.IO.StreamWriter summary =
                        new System.IO.StreamWriter(
                            summaryPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        summary.WriteLine("Quantity Type,Total Length");
                        summary.WriteLine(
                            "GRASS," +
                            totalGrass.ToString("F3", invariant));
                        summary.WriteLine(
                            "SIDEWALK," +
                            totalSidewalk.ToString("F3", invariant));
                        summary.WriteLine(
                            "EOP/PAVEMENT," +
                            totalPavement.ToString("F3", invariant));
                        summary.WriteLine(
                            "TOTAL SELECTED PROFILE LENGTH," +
                            totalView.ToString("F3", invariant));
                    }

                    report.AppendLine();
                    report.AppendLine("SELECTED VIEW TOTALS");
                    report.AppendLine(
                        "Total View Length," +
                        totalView.ToString("F3", invariant));
                    report.AppendLine(
                        "Total Grass," +
                        totalGrass.ToString("F3", invariant));
                    report.AppendLine(
                        "Total Sidewalk," +
                        totalSidewalk.ToString("F3", invariant));
                    report.AppendLine(
                        "Total EOP/Pavement," +
                        totalPavement.ToString("F3", invariant));
                    report.AppendLine("Combined CSV: " + csvPath);
                    report.AppendLine("Summary CSV: " + summaryPath);
                    report.AppendLine("Read log: " + logPath);

                    ed.WriteMessage(
                        "\nSelected views: " + views.Count +
                        " | Grass: " +
                        totalGrass.ToString("F3", invariant) +
                        " LF | Sidewalk: " +
                        totalSidewalk.ToString("F3", invariant) +
                        " LF | EOP/Pavement: " +
                        totalPavement.ToString("F3", invariant) +
                        " LF | Output: " + csvPath);

                    return report.ToString();
                }
            }

            List<(double Start, double End)> SurfTraceGeometryRanges(
                Curve trace, ProfileView view, double gridLeft, double gridRight,
                Extents3d viewExtents, System.IO.StreamWriter log,
                out bool reachesLeft, out bool reachesRight)
            {
                reachesLeft = false;
                reachesRight = false;
                List<double?> stations = new List<double?>();
                DBObjectCollection pieces = new DBObjectCollection();

                try
                {
                    trace.Explode(pieces);

                    foreach (Autodesk.AutoCAD.DatabaseServices.DBObject piece in pieces)
                    {
                        Curve segment = piece as Curve;
                        if (segment == null)
                        {
                            log.WriteLine("Polyline " + trace.Handle.ToString() +
                                ": skipped unsupported exploded segment.");
                            stations.Add(null);
                            continue;
                        }

                        try
                        {
                            double length =
                                segment.GetDistanceAtParameter(segment.EndParam) -
                                segment.GetDistanceAtParameter(segment.StartParam);
                            if (double.IsNaN(length) ||
                                double.IsInfinity(length) || length < 0)
                                throw new InvalidOperationException(
                                    "Invalid segment length.");

                            double requiredSteps = Math.Ceiling(length / 0.5);
                            if (requiredSteps > 2000000)
                                throw new InvalidOperationException(
                                    "Segment requires more than two million samples.");
                            int steps = Math.Max(1, (int)requiredSteps);

                            if (stations.Count > 0)
                                stations.Add(null);

                            for (int i = 0; i <= steps; i++)
                            {
                                try
                                {
                                    Point3d point = i == 0
                                        ? segment.StartPoint
                                        : i == steps
                                            ? segment.EndPoint
                                            : segment.GetPointAtDist(
                                                length * i / steps);

                                    if (point.Y >= viewExtents.MinPoint.Y - 0.01 &&
                                        point.Y <= viewExtents.MaxPoint.Y + 0.01)
                                    {
                                        if (Math.Abs(point.X - gridLeft) <= 2.0)
                                            reachesLeft = true;
                                        if (Math.Abs(point.X - gridRight) <= 2.0)
                                            reachesRight = true;
                                    }

                                    double station = 0;
                                    double elevation = 0;
                                    bool converted =
                                        view.FindStationAndElevationAtXY(
                                            point.X, point.Y,
                                            ref station, ref elevation);

                                    stations.Add(converted &&
                                        !double.IsNaN(station) &&
                                        !double.IsInfinity(station) &&
                                        station >= view.StationStart - 0.01 &&
                                        station <= view.StationEnd + 0.01
                                            ? (double?)station : null);
                                }
                                catch (Exception)
                                {
                                    stations.Add(null);
                                }
                            }
                        }
                        catch (Exception exception)
                        {
                            stations.Add(null);
                            log.WriteLine("Polyline " + trace.Handle.ToString() +
                                ": skipped unreadable segment: " +
                                exception.Message);
                        }
                    }
                }
                finally
                {
                    foreach (Autodesk.AutoCAD.DatabaseServices.DBObject piece
                        in pieces)
                        piece.Dispose();
                }

                for (int i = 1; i + 1 < stations.Count; i++)
                {
                    if (!stations[i].HasValue &&
                        stations[i - 1].HasValue &&
                        stations[i + 1].HasValue &&
                        Math.Abs(stations[i + 1].Value -
                            stations[i - 1].Value) < 2.0)
                    {
                        stations[i] =
                            (stations[i - 1].Value +
                             stations[i + 1].Value) / 2.0;
                        log.WriteLine("Polyline " + trace.Handle.ToString() +
                            ": interpolated one failed sample between stations " +
                            stations[i - 1].Value.ToString("F3",
                                System.Globalization.CultureInfo.InvariantCulture) +
                            " and " +
                            stations[i + 1].Value.ToString("F3",
                                System.Globalization.CultureInfo.InvariantCulture) +
                            ".");
                    }
                }

                List<(double Start, double End)> ranges =
                    new List<(double Start, double End)>();
                double minimum = double.PositiveInfinity;
                double maximum = double.NegativeInfinity;
                int successes = 0;

                for (int i = 0; i <= stations.Count; i++)
                {
                    double? station = i < stations.Count
                        ? stations[i] : null;
                    if (station.HasValue)
                    {
                        minimum = Math.Min(minimum, station.Value);
                        maximum = Math.Max(maximum, station.Value);
                        successes++;
                    }
                    else
                    {
                        if (successes >= 2)
                        {
                            double start = Math.Max(
                                view.StationStart, minimum);
                            double end = Math.Min(
                                view.StationEnd, maximum);
                            if (end > start)
                                ranges.Add((start, end));
                        }

                        minimum = double.PositiveInfinity;
                        maximum = double.NegativeInfinity;
                        successes = 0;
                    }
                }

                if (ranges.Count == 0)
                    log.WriteLine("Skipped polyline " +
                        trace.Handle.ToString() +
                        ": fewer than two contiguous successful samples produced a station range.");

                return ranges;
            }

            string SurfTraceReadGeometryModeLegacy()
            {
                string drawingFolder =
                    System.IO.Path.GetDirectoryName(doc.Name);
                string logPath = System.IO.Path.Combine(
                    drawingFolder, ReadLogFileName);
                System.Globalization.CultureInfo invariant =
                    System.Globalization.CultureInfo.InvariantCulture;

                using (System.IO.StreamWriter log =
                    new System.IO.StreamWriter(logPath, false))
                {
                    log.AutoFlush = true;
                    log.WriteLine("EGSURFTRACE Read " +
                        DateTime.Now.ToString("O"));

                    ed.WriteMessage(
                        "\nSelect profile views to include in this quantity report: ");
                    PromptSelectionResult selection = ed.GetSelection();
                    if (selection.Status != PromptStatus.OK)
                    {
                        ed.WriteMessage(
                            "\nNo valid profile views selected.");
                        log.WriteLine("No valid profile views selected.");
                        return "No valid profile views selected.";
                    }

                    List<(ObjectId Id, ObjectId AlignmentId,
                        string ViewName, string ViewHandle,
                        string AlignmentName, double Start, double End)> views =
                        new List<(ObjectId Id, ObjectId AlignmentId,
                            string ViewName, string ViewHandle,
                            string AlignmentName, double Start, double End)>();
                    HashSet<ObjectId> seen = new HashSet<ObjectId>();

                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        foreach (SelectedObject selected in selection.Value)
                        {
                            if (selected == null ||
                                !seen.Add(selected.ObjectId))
                                continue;

                            try
                            {
                                ProfileView view = tr.GetObject(
                                    selected.ObjectId, OpenMode.ForRead)
                                    as ProfileView;
                                if (view == null)
                                    continue;

                                Alignment alignment = (Alignment)tr.GetObject(
                                    view.AlignmentId, OpenMode.ForRead);
                                views.Add((
                                    selected.ObjectId,
                                    view.AlignmentId,
                                    view.Name,
                                    view.Handle.ToString(),
                                    alignment.Name,
                                    view.StationStart,
                                    view.StationEnd));
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine("Skipped selected object " +
                                    selected.ObjectId + ": " + exception);
                            }
                        }
                    }

                    if (views.Count == 0)
                    {
                        ed.WriteMessage(
                            "\nNo valid profile views selected.");
                        log.WriteLine("No valid profile views selected.");
                        return "No valid profile views selected.";
                    }

                    views.Sort((a, b) =>
                    {
                        int comparison =
                            SurfTraceTrailingNumber(a.AlignmentName)
                                .CompareTo(
                                    SurfTraceTrailingNumber(b.AlignmentName));
                        if (comparison != 0) return comparison;
                        comparison =
                            StringComparer.OrdinalIgnoreCase.Compare(
                                a.AlignmentName, b.AlignmentName);
                        if (comparison != 0) return comparison;
                        comparison = a.Start.CompareTo(b.Start);
                        if (comparison != 0) return comparison;
                        return StringComparer.OrdinalIgnoreCase.Compare(
                            a.ViewHandle, b.ViewHandle);
                    });

                    string referencesFolder = null;
                    System.IO.DirectoryInfo directory =
                        new System.IO.DirectoryInfo(drawingFolder);
                    while (directory != null)
                    {
                        string candidate = System.IO.Path.Combine(
                            directory.FullName, ReferencesFolderName);
                        if (System.IO.Directory.Exists(candidate))
                        {
                            referencesFolder = candidate;
                            break;
                        }
                        directory = directory.Parent;
                    }

                    if (referencesFolder == null)
                    {
                        using (System.Windows.Forms.FolderBrowserDialog browser =
                            new System.Windows.Forms.FolderBrowserDialog())
                        {
                            browser.Description =
                                "Select the project's References folder";
                            if (browser.ShowDialog() !=
                                System.Windows.Forms.DialogResult.OK)
                            {
                                log.WriteLine(
                                    "References folder not selected; no files created.");
                                return "EGSURFTRACE Read: References folder not selected.";
                            }
                            referencesFolder = browser.SelectedPath;
                        }

                        if (!string.Equals(
                            System.IO.Path.GetFileName(
                                referencesFolder.TrimEnd(
                                    System.IO.Path.DirectorySeparatorChar)),
                            ReferencesFolderName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            log.WriteLine(
                                "Selected folder is not named References.");
                            return "EGSURFTRACE Read: Selected folder is not named References.";
                        }
                    }

                    string quantitiesFolder = System.IO.Path.Combine(
                        referencesFolder, QuantitiesFolderName);
                    System.IO.Directory.CreateDirectory(quantitiesFolder);

                    string timestamp =
                        DateTime.Now.ToString("yyyy-MM-dd_HHmm", invariant);
                    string csvPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_" +
                        timestamp + ".csv");
                    string summaryPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_Summary_" +
                        timestamp + ".csv");

                    string header =
                        "Drawing File,Profile View,Alignment,Start Station,End Station,View Length,Grass Length,Sidewalk Length,EOP/Pavement Length,Status/Notes,Trace Coverage Before Adjustment,Residual Length Absorbed,Quantity Check";
                    System.Text.StringBuilder report =
                        new System.Text.StringBuilder();
                    report.AppendLine(header);

                    double totalView = 0;
                    double totalGrass = 0;
                    double totalSidewalk = 0;
                    double totalPavement = 0;
                    Dictionary<ObjectId, double> countedThrough =
                        new Dictionary<ObjectId, double>();

                    using (System.IO.StreamWriter csv =
                        new System.IO.StreamWriter(
                            csvPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        csv.WriteLine(header);

                        foreach ((ObjectId Id, ObjectId AlignmentId,
                            string ViewName, string ViewHandle,
                            string AlignmentName, double Start, double End)
                            selectedView in views)
                        {
                            double effectiveStart = selectedView.Start;
                            double previousEnd;
                            string notes = "";

                            if (countedThrough.TryGetValue(
                                selectedView.AlignmentId, out previousEnd) &&
                                previousEnd > effectiveStart)
                            {
                                double overlapEnd =
                                    Math.Min(previousEnd, selectedView.End);
                                log.WriteLine(
                                    "OVERLAPPING VIEWS: " +
                                    selectedView.AlignmentName + " / " +
                                    selectedView.ViewName + " (" +
                                    selectedView.ViewHandle + ") at " +
                                    effectiveStart.ToString("F3", invariant) +
                                    "–" +
                                    overlapEnd.ToString("F3", invariant) +
                                    "; overlap assigned to earlier view.");
                                notes = "OVERLAP ASSIGNED TO EARLIER VIEW";
                                effectiveStart =
                                    Math.Min(selectedView.End, previousEnd);
                            }

                            countedThrough[selectedView.AlignmentId] =
                                Math.Max(
                                    countedThrough.ContainsKey(
                                        selectedView.AlignmentId)
                                        ? countedThrough[selectedView.AlignmentId]
                                        : selectedView.Start,
                                    selectedView.End);

                            double viewLength = Math.Max(
                                0, selectedView.End - effectiveStart);
                            double grass = 0;
                            double sidewalkLength = 0;
                            double pavementLength = 0;
                            double coverageBeforeAdjustment = 0;
                            bool quantityCheckPassed = false;
                            int taggedCount = 0;
                            int untaggedCount = 0;
                            int sidewalkTraceCount = 0;
                            int pavementTraceCount = 0;
                            bool fullSidewalkGeometry = false;
                            bool fullPavementGeometry = false;

                            log.WriteLine("View: " +
                                selectedView.ViewName + " | handle: " +
                                selectedView.ViewHandle + " | alignment: " +
                                selectedView.AlignmentName);
                            log.WriteLine(
                                "Profile-view StationStart and StationEnd: " +
                                selectedView.Start.ToString("F3", invariant) +
                                "–" +
                                selectedView.End.ToString("F3", invariant));
                            log.WriteLine(
                                "Adjusted selected station range: " +
                                effectiveStart.ToString("F3", invariant) +
                                "–" +
                                selectedView.End.ToString("F3", invariant));

                            try
                            {
                                List<(double Start, double End)> sidewalkRanges =
                                    new List<(double Start, double End)>();
                                List<(double Start, double End)> pavementRanges =
                                    new List<(double Start, double End)>();

                                using (Transaction tr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)tr.GetObject(
                                        selectedView.Id, OpenMode.ForRead);
                                    Extents3d viewExtents =
                                        view.GeometricExtents;

                                    double gridLeft = 0;
                                    double gridLeftY = 0;
                                    double gridRight = 0;
                                    double gridRightY = 0;
                                    double gridElevation =
                                        (view.ElevationMin +
                                         view.ElevationMax) / 2.0;
                                    if (!view.FindXYAtStationAndElevation(
                                            view.StationStart, gridElevation,
                                            ref gridLeft, ref gridLeftY) ||
                                        !view.FindXYAtStationAndElevation(
                                            view.StationEnd, gridElevation,
                                            ref gridRight, ref gridRightY))
                                        throw new InvalidOperationException(
                                            "Could not determine profile-view grid boundaries.");

                                    log.WriteLine(
                                        "Profile-view geometric left and right grid X limits: " +
                                        gridLeft.ToString("F3", invariant) +
                                        "–" +
                                        gridRight.ToString("F3", invariant));
                                    log.WriteLine(
                                        "Profile-view geometric extents X: " +
                                        viewExtents.MinPoint.X.ToString(
                                            "F3", invariant) + "–" +
                                        viewExtents.MaxPoint.X.ToString(
                                            "F3", invariant));

                                    BlockTable blocks = (BlockTable)tr.GetObject(
                                        db.BlockTableId, OpenMode.ForRead);
                                    BlockTableRecord modelSpace =
                                        (BlockTableRecord)tr.GetObject(
                                            blocks[BlockTableRecord.ModelSpace],
                                            OpenMode.ForRead);

                                    foreach (ObjectId entityId in modelSpace)
                                    {
                                        Curve trace = tr.GetObject(
                                            entityId, OpenMode.ForRead)
                                            as Curve;
                                        if (!(trace is Polyline) &&
                                            !(trace is Polyline2d))
                                            continue;

                                        string type;
                                        if (string.Equals(
                                            trace.Layer, SidewalkTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                            type = "SIDEWALK";
                                        else if (string.Equals(
                                            trace.Layer, PavementTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                            type = "PAVEMENT";
                                        else
                                            continue;

                                        try
                                        {
                                            Extents3d traceExtents =
                                                trace.GeometricExtents;
                                            if (traceExtents.MaxPoint.X <
                                                    viewExtents.MinPoint.X ||
                                                traceExtents.MinPoint.X >
                                                    viewExtents.MaxPoint.X ||
                                                traceExtents.MaxPoint.Y <
                                                    viewExtents.MinPoint.Y ||
                                                traceExtents.MinPoint.Y >
                                                    viewExtents.MaxPoint.Y)
                                                continue;

                                            bool tagged = false;
                                            string oldRange = "none";
                                            string oldHandle = "none";
                                            using (ResultBuffer data =
                                                trace.GetXDataForApplication(
                                                    "KH_SURFTRACE"))
                                            {
                                                if (data != null)
                                                {
                                                    tagged = true;
                                                    TypedValue[] values =
                                                        data.AsArray();
                                                    if (values.Length > 1 &&
                                                        values[1].TypeCode == 1000)
                                                        oldHandle =
                                                            values[1].Value as string
                                                            ?? "unreadable";
                                                    if (values.Length > 4 &&
                                                        values[3].TypeCode == 1040 &&
                                                        values[4].TypeCode == 1040)
                                                    {
                                                        try
                                                        {
                                                            oldRange =
                                                                Convert.ToDouble(
                                                                    values[3].Value,
                                                                    invariant)
                                                                    .ToString("F3",
                                                                        invariant) +
                                                                "–" +
                                                                Convert.ToDouble(
                                                                    values[4].Value,
                                                                    invariant)
                                                                    .ToString("F3",
                                                                        invariant);
                                                        }
                                                        catch (Exception)
                                                        {
                                                            oldRange =
                                                                "unreadable";
                                                        }
                                                    }

                                                    if (values.Length > 2 &&
                                                        values[2].TypeCode == 1000 &&
                                                        !string.Equals(
                                                            values[2].Value as string,
                                                            type,
                                                            StringComparison.OrdinalIgnoreCase))
                                                        log.WriteLine(
                                                            "Polyline " +
                                                            trace.Handle.ToString() +
                                                            ": XData type differs from its trace layer; classified by layer.");
                                                }
                                            }

                                            log.WriteLine(
                                                "Qualifying trace: " +
                                                trace.Handle.ToString() +
                                                " | layer " + trace.Layer +
                                                " | " +
                                                (tagged ? "tagged" : "untagged") +
                                                " | old XData view handle " +
                                                oldHandle +
                                                " | old XData station range " +
                                                oldRange +
                                                " (diagnostic only).");

                                            bool reachesLeft;
                                            bool reachesRight;
                                            List<(double Start, double End)>
                                                geometryRanges =
                                                SurfTraceGeometryRanges(
                                                    trace, view,
                                                    gridLeft, gridRight,
                                                    viewExtents, log,
                                                    out reachesLeft,
                                                    out reachesRight);

                                            SurfTraceReadLogRanges(
                                                log,
                                                "Geometry-derived " + type +
                                                    " ranges for " +
                                                    trace.Handle.ToString(),
                                                geometryRanges, invariant);
                                            log.WriteLine(
                                                "Trace " +
                                                trace.Handle.ToString() +
                                                " reached left grid boundary: " +
                                                (reachesLeft ? "Yes" : "No") +
                                                "; reached right grid boundary: " +
                                                (reachesRight ? "Yes" : "No"));

                                            if (tagged)
                                                taggedCount++;
                                            else
                                                untaggedCount++;
                                            if (type == "SIDEWALK")
                                                sidewalkTraceCount++;
                                            else
                                                pavementTraceCount++;

                                            if (geometryRanges.Count == 0)
                                                continue;

                                            if (reachesLeft && reachesRight)
                                            {
                                                if (type == "SIDEWALK")
                                                    fullSidewalkGeometry = true;
                                                else
                                                    fullPavementGeometry = true;
                                            }

                                            geometryRanges.Sort((a, b) =>
                                                a.Start.CompareTo(b.Start));
                                            if (reachesLeft)
                                            {
                                                (double Start, double End)
                                                    first = geometryRanges[0];
                                                geometryRanges[0] = (
                                                    view.StationStart,
                                                    first.End);
                                            }
                                            if (reachesRight)
                                            {
                                                int last =
                                                    geometryRanges.Count - 1;
                                                (double Start, double End)
                                                    lastRange =
                                                    geometryRanges[last];
                                                geometryRanges[last] = (
                                                    lastRange.Start,
                                                    view.StationEnd);
                                            }

                                            foreach ((double Start, double End)
                                                range in geometryRanges)
                                            {
                                                double start = Math.Max(
                                                    effectiveStart, range.Start);
                                                double end = Math.Min(
                                                    selectedView.End, range.End);
                                                if (end <= start)
                                                    continue;

                                                if (type == "SIDEWALK")
                                                    sidewalkRanges.Add((
                                                        start, end));
                                                else
                                                    pavementRanges.Add((
                                                        start, end));
                                            }
                                        }
                                        catch (Exception exception)
                                        {
                                            log.WriteLine(
                                                "Skipped unreadable polyline " +
                                                trace.Handle.ToString() +
                                                ": " + exception);
                                        }
                                    }
                                }

                                log.WriteLine(
                                    "Tagged trace polylines found: " +
                                    taggedCount);
                                log.WriteLine(
                                    "Untagged trace polylines found: " +
                                    untaggedCount);

                                sidewalkRanges =
                                    SurfTraceMergeRanges(sidewalkRanges);
                                pavementRanges =
                                    SurfTraceMergeRanges(pavementRanges);
                                pavementRanges = SurfTraceRemoveSidewalk(
                                    pavementRanges, sidewalkRanges);

                                coverageBeforeAdjustment = viewLength > 0
                                    ? 100.0 *
                                        (SurfTraceReadLength(sidewalkRanges) +
                                         SurfTraceReadLength(pavementRanges)) /
                                        viewLength
                                    : 0;

                                if (viewLength > 0 &&
                                    fullSidewalkGeometry &&
                                    pavementTraceCount == 0)
                                {
                                    sidewalkRanges.Clear();
                                    sidewalkRanges.Add((
                                        effectiveStart, selectedView.End));
                                    pavementRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW SIDEWALK COVERAGE FROM GEOMETRY");
                                }
                                else if (viewLength > 0 &&
                                    fullPavementGeometry &&
                                    sidewalkTraceCount == 0)
                                {
                                    pavementRanges.Clear();
                                    pavementRanges.Add((
                                        effectiveStart, selectedView.End));
                                    sidewalkRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW PAVEMENT COVERAGE FROM GEOMETRY");
                                }

                                sidewalkRanges =
                                    SurfTraceMergeRanges(sidewalkRanges);
                                pavementRanges =
                                    SurfTraceMergeRanges(pavementRanges);
                                pavementRanges = SurfTraceRemoveSidewalk(
                                    pavementRanges, sidewalkRanges);
                                List<(double Start, double End)> grassRanges =
                                    SurfTraceReadUncovered(
                                        effectiveStart, selectedView.End,
                                        sidewalkRanges, pavementRanges);

                                if (taggedCount + untaggedCount == 0)
                                {
                                    notes = notes.Length == 0
                                        ? "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS"
                                        : notes +
                                            "; NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS";
                                    log.WriteLine(
                                        "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS");
                                }

                                SurfTraceReadLogRanges(
                                    log, "Final merged SIDEWALK ranges",
                                    sidewalkRanges, invariant);
                                SurfTraceReadLogRanges(
                                    log, "Final merged PAVEMENT ranges",
                                    pavementRanges, invariant);
                                SurfTraceReadLogRanges(
                                    log, "Final uncovered GRASS ranges",
                                    grassRanges, invariant);

                                grass = SurfTraceReadLength(grassRanges);
                                sidewalkLength =
                                    SurfTraceReadLength(sidewalkRanges);
                                pavementLength =
                                    SurfTraceReadLength(pavementRanges);

                                double balance =
                                    grass + sidewalkLength +
                                    pavementLength - viewLength;
                                quantityCheckPassed =
                                    Math.Abs(balance) <= 0.01 &&
                                    grass >= -1e-8 &&
                                    sidewalkLength >= -1e-8 &&
                                    pavementLength >= -1e-8;

                                log.WriteLine(
                                    "Final quantity balance: " +
                                    balance.ToString("F3", invariant) +
                                    " ft; " +
                                    (quantityCheckPassed
                                        ? "PASS"
                                        : "QUANTITY BALANCE ERROR"));
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine("View read failed: " +
                                    selectedView.ViewName + " (" +
                                    selectedView.ViewHandle + "): " +
                                    exception);
                                notes = notes.Length == 0
                                    ? "VIEW READ ERROR - REVIEW"
                                    : notes +
                                        "; VIEW READ ERROR - REVIEW";
                                log.WriteLine("QUANTITY BALANCE ERROR");
                            }

                            ed.WriteMessage(
                                "\n" + selectedView.ViewName +
                                ": View length " +
                                viewLength.ToString("F3", invariant) +
                                " | Geometry sidewalk " +
                                sidewalkLength.ToString("F3", invariant) +
                                " | Geometry pavement " +
                                pavementLength.ToString("F3", invariant) +
                                " | Uncovered grass " +
                                grass.ToString("F3", invariant));

                            if (!quantityCheckPassed)
                            {
                                log.WriteLine(
                                    "QUANTITY BALANCE ERROR: " +
                                    selectedView.ViewName +
                                    "; view not exported.");
                                report.AppendLine(
                                    "QUANTITY BALANCE ERROR: " +
                                    selectedView.ViewName +
                                    " (" + selectedView.ViewHandle +
                                    "); view not exported.");
                                continue;
                            }

                            totalView += viewLength;
                            totalGrass += grass;
                            totalSidewalk += sidewalkLength;
                            totalPavement += pavementLength;

                            string row = string.Join(",", new[]
                            {
                                SurfTraceCsvCell(
                                    System.IO.Path.GetFileName(doc.Name)),
                                SurfTraceCsvCell(selectedView.ViewName),
                                SurfTraceCsvCell(selectedView.AlignmentName),
                                effectiveStart.ToString("F3", invariant),
                                selectedView.End.ToString("F3", invariant),
                                viewLength.ToString("F3", invariant),
                                grass.ToString("F3", invariant),
                                sidewalkLength.ToString("F3", invariant),
                                pavementLength.ToString("F3", invariant),
                                SurfTraceCsvCell(
                                    notes.Length == 0 ? "OK" : notes),
                                coverageBeforeAdjustment.ToString(
                                    "F2", invariant) + "%",
                                "0.000",
                                SurfTraceCsvCell("PASS")
                            });
                            csv.WriteLine(row);
                            report.AppendLine(row);
                        }

                        csv.WriteLine();
                        csv.WriteLine("SELECTED VIEW TOTALS");
                        csv.WriteLine("Total View Length," +
                            totalView.ToString("F3", invariant));
                        csv.WriteLine("Total Grass," +
                            totalGrass.ToString("F3", invariant));
                        csv.WriteLine("Total Sidewalk," +
                            totalSidewalk.ToString("F3", invariant));
                        csv.WriteLine("Total EOP/Pavement," +
                            totalPavement.ToString("F3", invariant));
                    }

                    using (System.IO.StreamWriter summary =
                        new System.IO.StreamWriter(
                            summaryPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        summary.WriteLine("Quantity Type,Total Length");
                        summary.WriteLine("GRASS," +
                            totalGrass.ToString("F3", invariant));
                        summary.WriteLine("SIDEWALK," +
                            totalSidewalk.ToString("F3", invariant));
                        summary.WriteLine("EOP/PAVEMENT," +
                            totalPavement.ToString("F3", invariant));
                        summary.WriteLine(
                            "TOTAL SELECTED PROFILE LENGTH," +
                            totalView.ToString("F3", invariant));
                    }

                    report.AppendLine();
                    report.AppendLine("SELECTED VIEW TOTALS");
                    report.AppendLine("Total View Length," +
                        totalView.ToString("F3", invariant));
                    report.AppendLine("Total Grass," +
                        totalGrass.ToString("F3", invariant));
                    report.AppendLine("Total Sidewalk," +
                        totalSidewalk.ToString("F3", invariant));
                    report.AppendLine("Total EOP/Pavement," +
                        totalPavement.ToString("F3", invariant));
                    report.AppendLine("Combined CSV: " + csvPath);
                    report.AppendLine("Summary CSV: " + summaryPath);
                    report.AppendLine("Read log: " + logPath);

                    ed.WriteMessage(
                        "\nSelected views: " + views.Count +
                        " | Grass: " +
                        totalGrass.ToString("F3", invariant) +
                        " LF | Sidewalk: " +
                        totalSidewalk.ToString("F3", invariant) +
                        " LF | EOP/Pavement: " +
                        totalPavement.ToString("F3", invariant) +
                        " LF | Output: " + csvPath);

                    return report.ToString();
                }
            }

            // ======================= READ MODE =======================
            string SurfTraceReadGeometryMode()
            {
                string drawingFolder =
                    System.IO.Path.GetDirectoryName(doc.Name);
                string logPath = System.IO.Path.Combine(
                    drawingFolder, ReadLogFileName);
                System.Globalization.CultureInfo invariant =
                    System.Globalization.CultureInfo.InvariantCulture;

                using (System.IO.StreamWriter log =
                    new System.IO.StreamWriter(logPath, false))
                {
                    log.AutoFlush = true;
                    log.WriteLine("EGSURFTRACE Read " + DateTime.Now.ToString("O"));

                    ed.WriteMessage(
                        "\nSelect profile views to include in this quantity report: ");
                    PromptSelectionResult selection = ed.GetSelection();
                    if (selection.Status != PromptStatus.OK)
                    {
                        log.WriteLine("No valid profile views selected.");
                        ed.WriteMessage("\nNo valid profile views selected.");
                        return "No valid profile views selected.";
                    }

                    List<(ObjectId Id, ObjectId AlignmentId, string Name,
                        string Handle, string Alignment, double Start, double End)>
                        views =
                        new List<(ObjectId Id, ObjectId AlignmentId, string Name,
                            string Handle, string Alignment, double Start, double End)>();
                    HashSet<ObjectId> seen = new HashSet<ObjectId>();

                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        foreach (SelectedObject selected in selection.Value)
                        {
                            if (selected == null || !seen.Add(selected.ObjectId))
                                continue;

                            try
                            {
                                ProfileView view = tr.GetObject(
                                    selected.ObjectId, OpenMode.ForRead) as ProfileView;
                                if (view == null)
                                    continue;

                                Alignment alignment = (Alignment)tr.GetObject(
                                    view.AlignmentId, OpenMode.ForRead);
                                views.Add((selected.ObjectId, view.AlignmentId,
                                    view.Name, view.Handle.ToString(), alignment.Name,
                                    view.StationStart, view.StationEnd));
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine("Skipped selected object " +
                                    selected.ObjectId + ": " + exception);
                            }
                        }
                    }

                    if (views.Count == 0)
                    {
                        log.WriteLine("No valid profile views selected.");
                        ed.WriteMessage("\nNo valid profile views selected.");
                        return "No valid profile views selected.";
                    }

                    views.Sort((a, b) =>
                    {
                        int comparison =
                            SurfTraceTrailingNumber(a.Alignment).CompareTo(
                                SurfTraceTrailingNumber(b.Alignment));
                        if (comparison != 0) return comparison;
                        comparison = StringComparer.OrdinalIgnoreCase.Compare(
                            a.Alignment, b.Alignment);
                        if (comparison != 0) return comparison;
                        comparison = a.Start.CompareTo(b.Start);
                        return comparison != 0 ? comparison :
                            StringComparer.OrdinalIgnoreCase.Compare(
                                a.Handle, b.Handle);
                    });

                    string referencesFolder = null;
                    System.IO.DirectoryInfo directory =
                        new System.IO.DirectoryInfo(drawingFolder);
                    while (directory != null)
                    {
                        string candidate = System.IO.Path.Combine(
                            directory.FullName, ReferencesFolderName);
                        if (System.IO.Directory.Exists(candidate))
                        {
                            referencesFolder = candidate;
                            break;
                        }
                        directory = directory.Parent;
                    }

                    if (referencesFolder == null)
                    {
                        using (System.Windows.Forms.FolderBrowserDialog browser =
                            new System.Windows.Forms.FolderBrowserDialog())
                        {
                            browser.Description =
                                "Select the project's References folder";
                            if (browser.ShowDialog() !=
                                System.Windows.Forms.DialogResult.OK)
                            {
                                log.WriteLine(
                                    "References folder not selected; no files created.");
                                return "EGSURFTRACE Read: References folder not selected.";
                            }
                            referencesFolder = browser.SelectedPath;
                        }

                        if (!string.Equals(
                            System.IO.Path.GetFileName(referencesFolder.TrimEnd(
                                System.IO.Path.DirectorySeparatorChar)),
                            ReferencesFolderName, StringComparison.OrdinalIgnoreCase))
                        {
                            log.WriteLine("Selected folder is not named References.");
                            return "EGSURFTRACE Read: Selected folder is not named References.";
                        }
                    }

                    string quantitiesFolder = System.IO.Path.Combine(
                        referencesFolder, QuantitiesFolderName);
                    System.IO.Directory.CreateDirectory(quantitiesFolder);
                    string timestamp = DateTime.Now.ToString(
                        "yyyy-MM-dd_HHmm", invariant);
                    string csvPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_" + timestamp + ".csv");
                    string summaryPath = System.IO.Path.Combine(
                        quantitiesFolder,
                        "Selected_Profile_View_Quantities_Summary_" +
                        timestamp + ".csv");

                    string header =
                        "Drawing File,Profile View,Alignment,Start Station,End Station,View Length,Grass Length,Sidewalk Length,EOP/Pavement Length,Status/Notes,Trace Coverage Before Adjustment,Residual Length Absorbed,Quantity Check";
                    System.Text.StringBuilder report =
                        new System.Text.StringBuilder();
                    report.AppendLine(header);

                    double totalView = 0;
                    double totalGrass = 0;
                    double totalSidewalk = 0;
                    double totalPavement = 0;
                    Dictionary<ObjectId, double> countedThrough =
                        new Dictionary<ObjectId, double>();

                    using (System.IO.StreamWriter csv =
                        new System.IO.StreamWriter(csvPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        csv.WriteLine(header);

                        foreach ((ObjectId Id, ObjectId AlignmentId, string Name,
                            string Handle, string Alignment, double Start, double End)
                            selectedView in views)
                        {
                            double effectiveStart = selectedView.Start;
                            double previousEnd;
                            string notes = "";

                            if (countedThrough.TryGetValue(
                                selectedView.AlignmentId, out previousEnd) &&
                                previousEnd > effectiveStart)
                            {
                                log.WriteLine("OVERLAPPING VIEWS: " +
                                    selectedView.Name + " overlaps an earlier selected " +
                                    "view at " +
                                    effectiveStart.ToString("F3", invariant) + "–" +
                                    Math.Min(previousEnd, selectedView.End)
                                        .ToString("F3", invariant) +
                                    "; assigned to earlier view.");
                                notes = "OVERLAP ASSIGNED TO EARLIER VIEW";
                                effectiveStart = Math.Min(
                                    selectedView.End, previousEnd);
                            }

                            countedThrough[selectedView.AlignmentId] = Math.Max(
                                countedThrough.ContainsKey(selectedView.AlignmentId)
                                    ? countedThrough[selectedView.AlignmentId]
                                    : selectedView.Start,
                                selectedView.End);

                            double viewLength = Math.Max(
                                0, selectedView.End - effectiveStart);
                            double grass = 0;
                            double sidewalkLength = 0;
                            double pavementLength = 0;
                            double coverage = 0;
                            int sidewalkCount = 0;
                            int pavementCount = 0;
                            int taggedCount = 0;
                            int untaggedCount = 0;
                            bool fullSidewalk = false;
                            bool fullPavement = false;
                            bool balanced = false;
                            double[] layerLengths = new double[4];

                            log.WriteLine("View: " + selectedView.Name +
                                " | handle: " + selectedView.Handle +
                                " | alignment: " + selectedView.Alignment);
                            log.WriteLine("Profile-view StationStart and StationEnd: " +
                                selectedView.Start.ToString("F3", invariant) + "–" +
                                selectedView.End.ToString("F3", invariant));
                            log.WriteLine("Adjusted selected station range: " +
                                effectiveStart.ToString("F3", invariant) + "–" +
                                selectedView.End.ToString("F3", invariant));

                            try
                            {
                                List<(double Start, double End)> sidewalkRanges =
                                    new List<(double Start, double End)>();
                                List<(double Start, double End)> pavementRanges =
                                    new List<(double Start, double End)>();
                                List<(double Start, double End)>[] layerRanges =
                                    new List<(double Start, double End)>[4];
                                List<string>[] layerHandles = new List<string>[4];
                                for (int i = 0; i < 4; i++)
                                {
                                    layerRanges[i] =
                                        new List<(double Start, double End)>();
                                    layerHandles[i] = new List<string>();
                                }

                                using (Transaction tr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    ProfileView view = (ProfileView)tr.GetObject(
                                        selectedView.Id, OpenMode.ForRead);
                                    Extents3d extents = view.GeometricExtents;

                                    double gridLeft = 0;
                                    double gridLeftY = 0;
                                    double gridRight = 0;
                                    double gridRightY = 0;
                                    double gridElevation =
                                        (view.ElevationMin + view.ElevationMax) / 2.0;
                                    if (!view.FindXYAtStationAndElevation(
                                            view.StationStart, gridElevation,
                                            ref gridLeft, ref gridLeftY) ||
                                        !view.FindXYAtStationAndElevation(
                                            view.StationEnd, gridElevation,
                                            ref gridRight, ref gridRightY))
                                        throw new InvalidOperationException(
                                            "Cannot determine profile-view grid limits.");

                                    log.WriteLine("Profile-view geometric left and right grid X limits: " +
                                        gridLeft.ToString("F3", invariant) + "–" +
                                        gridRight.ToString("F3", invariant));

                                    BlockTable blocks = (BlockTable)tr.GetObject(
                                        db.BlockTableId, OpenMode.ForRead);
                                    BlockTableRecord modelSpace =
                                        (BlockTableRecord)tr.GetObject(
                                            blocks[BlockTableRecord.ModelSpace],
                                            OpenMode.ForRead);

                                    foreach (ObjectId entityId in modelSpace)
                                    {
                                        Curve trace;
                                        try
                                        {
                                            trace = tr.GetObject(
                                                entityId, OpenMode.ForRead) as Curve;
                                        }
                                        catch (Exception exception)
                                        {
                                            log.WriteLine("Skipped unreadable model-space object " +
                                                entityId + ": " + exception);
                                            continue;
                                        }

                                        if (!(trace is Polyline) &&
                                            !(trace is Polyline2d))
                                            continue;

                                        int layerIndex;
                                        string type;
                                        if (string.Equals(trace.Layer, SidewalkTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                        {
                                            layerIndex = 0;
                                            type = "SIDEWALK";
                                        }
                                        else if (string.Equals(
                                            trace.Layer, SidewalkTraceLayer + ManualLayerSuffix,
                                            StringComparison.OrdinalIgnoreCase))
                                        {
                                            layerIndex = 1;
                                            type = "SIDEWALK";
                                        }
                                        else if (string.Equals(
                                            trace.Layer, PavementTraceLayer,
                                            StringComparison.OrdinalIgnoreCase))
                                        {
                                            layerIndex = 2;
                                            type = "PAVEMENT";
                                        }
                                        else if (string.Equals(
                                            trace.Layer, PavementTraceLayer + ManualLayerSuffix,
                                            StringComparison.OrdinalIgnoreCase))
                                        {
                                            layerIndex = 3;
                                            type = "PAVEMENT";
                                        }
                                        else
                                            continue;

                                        try
                                        {
                                            Extents3d traceExtents =
                                                trace.GeometricExtents;
                                            if (traceExtents.MaxPoint.X <
                                                    extents.MinPoint.X ||
                                                traceExtents.MinPoint.X >
                                                    extents.MaxPoint.X ||
                                                traceExtents.MaxPoint.Y <
                                                    extents.MinPoint.Y ||
                                                traceExtents.MinPoint.Y >
                                                    extents.MaxPoint.Y)
                                                continue;

                                            bool tagged = false;
                                            string oldRange = "none";
                                            string oldHandle = "none";
                                            using (ResultBuffer data =
                                                trace.GetXDataForApplication(
                                                    "KH_SURFTRACE"))
                                            {
                                                if (data != null)
                                                {
                                                    tagged = true;
                                                    TypedValue[] values = data.AsArray();
                                                    if (values.Length > 1 &&
                                                        values[1].TypeCode == 1000)
                                                        oldHandle =
                                                            values[1].Value as string
                                                            ?? "unreadable";
                                                    if (values.Length > 4 &&
                                                        values[3].TypeCode == 1040 &&
                                                        values[4].TypeCode == 1040)
                                                        oldRange =
                                                            Convert.ToDouble(
                                                                values[3].Value,
                                                                invariant).ToString(
                                                                    "F3", invariant) +
                                                            "–" +
                                                            Convert.ToDouble(
                                                                values[4].Value,
                                                                invariant).ToString(
                                                                    "F3", invariant);
                                                }
                                            }

                                            bool reachesLeft;
                                            bool reachesRight;
                                            List<(double Start, double End)> ranges =
                                                SurfTraceGeometryRanges(
                                                    trace, view, gridLeft, gridRight,
                                                    extents, log, out reachesLeft,
                                                    out reachesRight);

                                            if (ranges.Count == 0)
                                            {
                                                log.WriteLine("Skipped " +
                                                    trace.Handle.ToString() + " | " +
                                                    trace.Layer + " | " +
                                                    selectedView.Name +
                                                    ": no geometry-derived station range.");
                                                continue;
                                            }

                                            layerHandles[layerIndex].Add(
                                                trace.Handle.ToString());
                                            ranges.Sort((a, b) =>
                                                a.Start.CompareTo(b.Start));
                                            log.WriteLine(
                                                trace.Handle.ToString() + " | " +
                                                trace.Layer + " | " +
                                                selectedView.Name +
                                                " | geometry-derived station " +
                                                ranges[0].Start.ToString(
                                                    "F3", invariant) + "–" +
                                                ranges[ranges.Count - 1].End.ToString(
                                                    "F3", invariant));
                                            log.WriteLine("  " +
                                                (tagged ? "Tagged" : "Untagged") +
                                                " | old XData view " + oldHandle +
                                                " | old XData range " + oldRange +
                                                " (diagnostic only) | left grid " +
                                                (reachesLeft ? "Yes" : "No") +
                                                " | right grid " +
                                                (reachesRight ? "Yes" : "No"));
                                            SurfTraceReadLogRanges(log,
                                                "  Geometry-derived " + type +
                                                " ranges", ranges, invariant);

                                            if (tagged) taggedCount++;
                                            else untaggedCount++;
                                            if (type == "SIDEWALK")
                                            {
                                                sidewalkCount++;
                                                if (reachesLeft && reachesRight)
                                                    fullSidewalk = true;
                                            }
                                            else
                                            {
                                                pavementCount++;
                                                if (reachesLeft && reachesRight)
                                                    fullPavement = true;
                                            }

                                            if (reachesLeft)
                                                ranges[0] = (
                                                    view.StationStart,
                                                    ranges[0].End);
                                            if (reachesRight)
                                            {
                                                int last = ranges.Count - 1;
                                                ranges[last] = (
                                                    ranges[last].Start,
                                                    view.StationEnd);
                                            }

                                            foreach ((double Start, double End)
                                                range in ranges)
                                            {
                                                double start = Math.Max(
                                                    effectiveStart, range.Start);
                                                double end = Math.Min(
                                                    selectedView.End, range.End);
                                                if (end <= start)
                                                    continue;
                                                layerRanges[layerIndex].Add(
                                                    (start, end));
                                            }
                                        }
                                        catch (Exception exception)
                                        {
                                            log.WriteLine("Skipped unreadable polyline " +
                                                trace.Handle.ToString() + " | " +
                                                trace.Layer + " | " +
                                                selectedView.Name + ": " +
                                                exception);
                                        }
                                    }
                                }

                                for (int i = 0; i < 4; i++)
                                {
                                    layerRanges[i] =
                                        SurfTraceMergeRanges(layerRanges[i]);
                                    layerLengths[i] =
                                        SurfTraceReadLength(layerRanges[i]);
                                }

                                sidewalkRanges.AddRange(layerRanges[0]);
                                sidewalkRanges.AddRange(layerRanges[1]);
                                sidewalkRanges =
                                    SurfTraceMergeRanges(sidewalkRanges);

                                pavementRanges.AddRange(layerRanges[2]);
                                pavementRanges.AddRange(layerRanges[3]);
                                pavementRanges =
                                    SurfTraceMergeRanges(pavementRanges);

                                // Manual pavement overrides both sidewalk layers.
                                // Elsewhere, sidewalk overrides original pavement.
                                sidewalkRanges = SurfTraceRemoveSidewalk(
                                    sidewalkRanges, layerRanges[3]);
                                pavementRanges = SurfTraceRemoveSidewalk(
                                    pavementRanges, sidewalkRanges);

                                coverage = viewLength > 0
                                    ? 100.0 *
                                        (SurfTraceReadLength(sidewalkRanges) +
                                         SurfTraceReadLength(pavementRanges)) /
                                        viewLength
                                    : 0;

                                if (viewLength > 0 && fullSidewalk &&
                                    pavementCount == 0)
                                {
                                    sidewalkRanges.Clear();
                                    sidewalkRanges.Add((
                                        effectiveStart, selectedView.End));
                                    pavementRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW SIDEWALK COVERAGE FROM GEOMETRY");
                                }
                                else if (viewLength > 0 && fullPavement &&
                                    sidewalkCount == 0)
                                {
                                    pavementRanges.Clear();
                                    pavementRanges.Add((
                                        effectiveStart, selectedView.End));
                                    sidewalkRanges.Clear();
                                    log.WriteLine(
                                        "FULL-VIEW PAVEMENT COVERAGE FROM GEOMETRY");
                                }

                                List<(double Start, double End)> grassRanges =
                                    SurfTraceReadUncovered(
                                        effectiveStart, selectedView.End,
                                        sidewalkRanges, pavementRanges);

                                if (sidewalkCount + pavementCount == 0)
                                {
                                    notes = notes.Length == 0
                                        ? "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS"
                                        : notes +
                                            "; NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS";
                                    log.WriteLine(
                                        "NO TRACES FOUND - ENTIRE VIEW COUNTED AS GRASS");
                                }

                                grass = SurfTraceReadLength(grassRanges);
                                sidewalkLength =
                                    SurfTraceReadLength(sidewalkRanges);
                                pavementLength =
                                    SurfTraceReadLength(pavementRanges);
                                double difference = grass + sidewalkLength +
                                    pavementLength - viewLength;
                                balanced = Math.Abs(difference) <= 0.01 &&
                                    grass >= -1e-8 &&
                                    sidewalkLength >= -1e-8 &&
                                    pavementLength >= -1e-8;

                                string[] traceLayerNames =
                                {
                                    SidewalkTraceLayer,
                                    SidewalkTraceLayer + ManualLayerSuffix,
                                    PavementTraceLayer,
                                    PavementTraceLayer + ManualLayerSuffix
                                };
                                for (int i = 0; i < traceLayerNames.Length; i++)
                                    log.WriteLine(
                                        "Number of " + traceLayerNames[i] +
                                        " traces found: " +
                                        layerHandles[i].Count +
                                        " | handles: " +
                                        (layerHandles[i].Count == 0
                                            ? "none"
                                            : string.Join(", ", layerHandles[i])));
                                log.WriteLine(
                                    "Tagged traces: " + taggedCount +
                                    "; untagged traces: " + untaggedCount);
                                SurfTraceReadLogRanges(log,
                                    "Final merged SIDEWALK station ranges",
                                    sidewalkRanges, invariant);
                                SurfTraceReadLogRanges(log,
                                    "Final merged EOP/PAVEMENT station ranges",
                                    pavementRanges, invariant);
                                SurfTraceReadLogRanges(log,
                                    "Remaining GRASS station ranges",
                                    grassRanges, invariant);
                                log.WriteLine("Grass: " +
                                    grass.ToString("F3", invariant) +
                                    " LF | Sidewalk: " +
                                    sidewalkLength.ToString("F3", invariant) +
                                    " LF | EOP/Pavement: " +
                                    pavementLength.ToString("F3", invariant) +
                                    " LF | Quantity balance: " +
                                    difference.ToString("F3", invariant) +
                                    " LF | " + (balanced
                                        ? "PASS" : "QUANTITY BALANCE ERROR"));
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine("View read failed: " +
                                    selectedView.Name + " (" +
                                    selectedView.Handle + "): " + exception);
                                log.WriteLine("QUANTITY BALANCE ERROR");
                            }

                            ed.WriteMessage(
                                "\nOriginal sidewalk " +
                                layerLengths[0].ToString("F3", invariant) +
                                " | Manual sidewalk " +
                                layerLengths[1].ToString("F3", invariant) +
                                " | Original pavement " +
                                layerLengths[2].ToString("F3", invariant) +
                                " | Manual pavement " +
                                layerLengths[3].ToString("F3", invariant) +
                                " | Final grass " +
                                grass.ToString("F3", invariant));

                            ed.WriteMessage("\n" + selectedView.Name +
                                ": View length " +
                                viewLength.ToString("F3", invariant) +
                                " | Geometry sidewalk " +
                                sidewalkLength.ToString("F3", invariant) +
                                " | Geometry pavement " +
                                pavementLength.ToString("F3", invariant) +
                                " | Uncovered grass " +
                                grass.ToString("F3", invariant));

                            if (!balanced)
                            {
                                ed.WriteMessage(
                                    "\nQUANTITY BALANCE ERROR: " +
                                    selectedView.Name +
                                    "; view not exported.");
                                log.WriteLine("QUANTITY BALANCE ERROR: " +
                                    selectedView.Name + "; view not exported.");
                                report.AppendLine("QUANTITY BALANCE ERROR: " +
                                    selectedView.Name + " (" +
                                    selectedView.Handle + "); view not exported.");
                                continue;
                            }

                            totalView += viewLength;
                            totalGrass += grass;
                            totalSidewalk += sidewalkLength;
                            totalPavement += pavementLength;

                            string row = string.Join(",", new[]
                            {
                                SurfTraceCsvCell(
                                    System.IO.Path.GetFileName(doc.Name)),
                                SurfTraceCsvCell(selectedView.Name),
                                SurfTraceCsvCell(selectedView.Alignment),
                                effectiveStart.ToString("F3", invariant),
                                selectedView.End.ToString("F3", invariant),
                                viewLength.ToString("F3", invariant),
                                grass.ToString("F3", invariant),
                                sidewalkLength.ToString("F3", invariant),
                                pavementLength.ToString("F3", invariant),
                                SurfTraceCsvCell(
                                    notes.Length == 0 ? "OK" : notes),
                                coverage.ToString("F2", invariant) + "%",
                                "0.000",
                                SurfTraceCsvCell("PASS")
                            });
                            csv.WriteLine(row);
                            report.AppendLine(row);
                        }

                        csv.WriteLine();
                        csv.WriteLine("SELECTED VIEW TOTALS");
                        csv.WriteLine("Total View Length," +
                            totalView.ToString("F3", invariant));
                        csv.WriteLine("Total Grass," +
                            totalGrass.ToString("F3", invariant));
                        csv.WriteLine("Total Sidewalk," +
                            totalSidewalk.ToString("F3", invariant));
                        csv.WriteLine("Total EOP/Pavement," +
                            totalPavement.ToString("F3", invariant));
                    }

                    using (System.IO.StreamWriter summary =
                        new System.IO.StreamWriter(summaryPath, false,
                            new System.Text.UTF8Encoding(true)))
                    {
                        summary.WriteLine("Quantity Type,Total Length");
                        summary.WriteLine("GRASS," +
                            totalGrass.ToString("F3", invariant));
                        summary.WriteLine("SIDEWALK," +
                            totalSidewalk.ToString("F3", invariant));
                        summary.WriteLine("EOP/PAVEMENT," +
                            totalPavement.ToString("F3", invariant));
                        summary.WriteLine("TOTAL SELECTED PROFILE LENGTH," +
                            totalView.ToString("F3", invariant));
                    }

                    report.AppendLine();
                    report.AppendLine("SELECTED VIEW TOTALS");
                    report.AppendLine("Total View Length," +
                        totalView.ToString("F3", invariant));
                    report.AppendLine("Total Grass," +
                        totalGrass.ToString("F3", invariant));
                    report.AppendLine("Total Sidewalk," +
                        totalSidewalk.ToString("F3", invariant));
                    report.AppendLine("Total EOP/Pavement," +
                        totalPavement.ToString("F3", invariant));
                    report.AppendLine("Combined CSV: " + csvPath);
                    report.AppendLine("Summary CSV: " + summaryPath);
                    report.AppendLine("Read log: " + logPath);

                    ed.WriteMessage("\nSelected views: " +
                        views.Count + " | Grass: " +
                        totalGrass.ToString("F3", invariant) +
                        " LF | Sidewalk: " +
                        totalSidewalk.ToString("F3", invariant) +
                        " LF | EOP/Pavement: " +
                        totalPavement.ToString("F3", invariant) +
                        " LF | Output: " + csvPath);

                    return report.ToString();
                }
            }

            // ======================= MAIN: MODE PROMPT, TRACE AND PLAN WORKFLOWS =======================
            string SurfTraceRun()
            {
                string drawingPath = doc.Name;
                string drawingFolder = System.IO.Path.GetDirectoryName(drawingPath);
                if (string.IsNullOrEmpty(drawingFolder) ||
                    !System.IO.Directory.Exists(drawingFolder))
                    return "EGSURFTRACE: Save the drawing before running this command.";

                if (doc.IsReadOnly ||
                    (System.IO.File.Exists(drawingPath) &&
                     (System.IO.File.GetAttributes(drawingPath) &
                      System.IO.FileAttributes.ReadOnly) != 0))
                {
                    ed.WriteMessage("\nDRAWING IS READ-ONLY");
                    return "DRAWING IS READ-ONLY";
                }

                ed.WriteMessage(
                    "\nTrace: Classify alignments, draw profile-view traces and export quantities." +
                    "\nRead: Measure existing traces in selected profile views." +
                    "\nPlan: Classify proposed pipe in plan view and export quantities without profiles.");
                PromptKeywordOptions modeOptions =
                    new PromptKeywordOptions(
                        "\nChoose mode [Trace/Read/Plan] <" + DefaultModeText + ">: ");
                modeOptions.AllowNone = true;
                modeOptions.Keywords.Add("Trace");
                modeOptions.Keywords.Add("Read");
                modeOptions.Keywords.Add("Plan");
                var modeAnswer = AskMode(modeOptions);
                if (modeAnswer.Status == PromptStatus.Cancel)
                    return "EGSURFTRACE cancelled.";
                if (modeAnswer.Status == PromptStatus.OK &&
                    string.Equals(modeAnswer.StringResult, "Read",
                        StringComparison.OrdinalIgnoreCase))
                    return SurfTraceReadGeometryMode();

                bool pipeMode = modeAnswer.Status == PromptStatus.OK &&
                    string.Equals(modeAnswer.StringResult, "Plan",
                        StringComparison.OrdinalIgnoreCase);

                string logPath =
                    System.IO.Path.Combine(drawingFolder, LogFileName);
                using (System.IO.StreamWriter log =
                    new System.IO.StreamWriter(logPath, false))
                {
                    log.AutoFlush = true;
                    log.WriteLine("EGSURFTRACE " + DateTime.Now.ToString("O"));

                    if (!pipeMode)
                    {
                        using (Transaction tr =
                            db.TransactionManager.StartTransaction())
                        {
                            LayerTable layers =
                                (LayerTable)tr.GetObject(
                                    db.LayerTableId, OpenMode.ForRead);
                            foreach (string name in
                                new[] { PavementTraceLayer, SidewalkTraceLayer })
                            {
                                if (!layers.Has(name))
                                {
                                    log.WriteLine("Missing required layer: " + name);
                                    ed.WriteMessage("\n" + name);
                                    return name;
                                }
                            }
                            tr.Commit();
                        }
                    }

                    List<SurfTracePlanPick> planPicks = null;
                    if (pipeMode)
                    {
                        planPicks = SurfTracePickPlanPipes(log);
                        if (planPicks == null)
                            return "EGSURFTRACE cancelled.";

                        if (planPicks.Count == 0)
                        {
                            Plane checkPlane =
                                new Plane(Point3d.Origin, Vector3d.ZAxis);
                            List<SurfTracePipeRun> checkRuns =
                                new List<SurfTracePipeRun>();
                            try
                            {
                                using (Transaction checkTr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    BlockTable checkBlocks =
                                        (BlockTable)checkTr.GetObject(
                                            db.BlockTableId, OpenMode.ForRead);
                                    SurfTraceCollectPipes(
                                        checkTr,
                                        checkBlocks[BlockTableRecord.ModelSpace],
                                        Matrix3d.Identity, new HashSet<ObjectId>(),
                                        checkPlane, checkRuns, log);
                                    checkTr.Commit();
                                }

                                if (checkRuns.Count == 0)
                                {
                                    log.WriteLine("NO PIPE FOUND");
                                    ed.WriteMessage("\nNO PIPE FOUND");
                                    return "NO PIPE FOUND";
                                }
                            }
                            finally
                            {
                                foreach (SurfTracePipeRun checkRun in checkRuns)
                                    checkRun.Geometry.Dispose();
                                checkPlane.Dispose();
                            }
                        }
                    }

                    bool testMode = false;
                    HashSet<ObjectId> selectedAlignments =
                        new HashSet<ObjectId>();
                    bool useAllAlignments = true;

                    if (!pipeMode)
                    {
                        PromptKeywordOptions testOptions =
                            new PromptKeywordOptions(
                                "\nTest mode: process only the first alignment? [Yes/No] <" + (DefaultTestMode ? "Yes" : "No") + ">: ");
                        testOptions.AllowNone = true;
                        testOptions.Keywords.Add("Yes");
                        testOptions.Keywords.Add("No");
                        var testAnswer = AskKeywords(testOptions);
                        if (testAnswer.Status == PromptStatus.Cancel)
                            return "EGSURFTRACE cancelled.";
                        testMode = testAnswer.Status == PromptStatus.OK
                            ? !string.Equals(testAnswer.StringResult, "No",
                                StringComparison.OrdinalIgnoreCase)
                            : DefaultTestMode;

                        ed.WriteMessage(
                            "\nSelect alignments, or press Enter for all: ");
                        var alignmentSelection =
                            AskSelectionOrAll();
                        if (alignmentSelection.Status == PromptStatus.Cancel)
                            return "EGSURFTRACE cancelled.";

                        useAllAlignments =
                            alignmentSelection.Status != PromptStatus.OK;
                        if (!useAllAlignments)
                        {
                            foreach (SelectedObject selected in
                                alignmentSelection.Value)
                            {
                                if (selected != null)
                                    selectedAlignments.Add(selected.ObjectId);
                            }
                        }
                    }

                    List<(ObjectId Id, string Name)> alignments =
                        new List<(ObjectId Id, string Name)>();
                    List<string> xrefNames = new List<string>();

                    using (Transaction tr =
                        db.TransactionManager.StartTransaction())
                    {
                        if (!pipeMode)
                        {
                            foreach (ObjectId id in civilDoc.GetAlignmentIds())
                            {
                                if (!useAllAlignments &&
                                    !selectedAlignments.Contains(id))
                                    continue;

                                Alignment alignment =
                                    (Alignment)tr.GetObject(id, OpenMode.ForRead);
                                alignments.Add((id, alignment.Name));
                            }
                        }

                        BlockTable blocks =
                            (BlockTable)tr.GetObject(
                                db.BlockTableId, OpenMode.ForRead);
                        foreach (ObjectId id in blocks)
                        {
                            BlockTableRecord definition =
                                (BlockTableRecord)tr.GetObject(
                                    id, OpenMode.ForRead);
                            if (definition.IsFromExternalReference)
                                xrefNames.Add(definition.Name);
                        }
                        tr.Commit();
                    }

                    alignments.Sort((left, right) =>
                    {
                        int order = SurfTraceTrailingNumber(left.Name)
                            .CompareTo(SurfTraceTrailingNumber(right.Name));
                        return order != 0
                            ? order
                            : StringComparer.OrdinalIgnoreCase.Compare(
                                left.Name, right.Name);
                    });
                    xrefNames.Sort(StringComparer.OrdinalIgnoreCase);

                    if (!pipeMode && alignments.Count == 0)
                        return "EGSURFTRACE: No alignments selected.";

                    if (testMode && alignments.Count > 1)
                        alignments.RemoveRange(1, alignments.Count - 1);

                    HashSet<string> defaultXrefs =
                        new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    ed.WriteMessage("\nAttached xrefs (* = default):");
                    for (int i = 0; i < xrefNames.Count; i++)
                    {
                        string name = xrefNames[i];
                        string localName =
                            name.Substring(name.LastIndexOf('|') + 1);
                        bool isDefault =
                            SurfTraceStartsWithAny(localName, DefaultXrefPrefixes);
                        if (isDefault)
                            defaultXrefs.Add(name);
                        ed.WriteMessage("\n  " + (i + 1) +
                            (isDefault ? "* " : "  ") + name);
                    }

                    HashSet<string> chosenXrefs =
                        new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    while (true)
                    {
                        PromptStringOptions xrefOptions =
                            new PromptStringOptions(
                                "\nXrefs to read (numbers, ranges, A for all, or Enter for defaults): ");
                        xrefOptions.AllowSpaces = true;
                        var xrefAnswer =
                            AskString(xrefOptions);
                        if (xrefAnswer.Status == PromptStatus.Cancel)
                            return "EGSURFTRACE cancelled.";

                        string input = xrefAnswer.Status == PromptStatus.OK
                            ? xrefAnswer.StringResult.Replace(" ", "").Trim()
                            : "";
                        HashSet<string> proposed =
                            new HashSet<string>(
                                StringComparer.OrdinalIgnoreCase);
                        bool valid = true;

                        if (input.Length == 0)
                        {
                            proposed.UnionWith(defaultXrefs);
                        }
                        else if (string.Equals(input, "A",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            proposed.UnionWith(xrefNames);
                        }
                        else
                        {
                            foreach (string part in input.Split(','))
                            {
                                string[] ends = part.Split('-');
                                int first;
                                int last;
                                if (ends.Length == 1)
                                {
                                    if (!int.TryParse(ends[0], out first))
                                    {
                                        valid = false;
                                        break;
                                    }
                                    last = first;
                                }
                                else if (ends.Length == 2)
                                {
                                    if (!int.TryParse(ends[0], out first) ||
                                        !int.TryParse(ends[1], out last))
                                    {
                                        valid = false;
                                        break;
                                    }
                                }
                                else
                                {
                                    valid = false;
                                    break;
                                }

                                if (first < 1 || last < first ||
                                    last > xrefNames.Count)
                                {
                                    valid = false;
                                    break;
                                }

                                for (int number = first;
                                    number <= last; number++)
                                    proposed.Add(xrefNames[number - 1]);
                            }
                        }

                        if (!valid)
                        {
                            ed.WriteMessage(
                                "\nInvalid selection or xref number out of range; try again.");
                            continue;
                        }

                        chosenXrefs = proposed;
                        break;
                    }

                    if (chosenXrefs.Count == 0)
                    {
                        log.WriteLine(
                            "No xrefs selected; no quantities or traces produced.");
                        return "EGSURFTRACE: No xrefs selected; no quantities or traces produced.";
                    }

                    List<string> selectedXrefNames = new List<string>();
                    foreach (string name in xrefNames)
                        if (chosenXrefs.Contains(name))
                            selectedXrefNames.Add(name);

                    int priorityNumber = 1;
                    for (int i = 0; i < selectedXrefNames.Count; i++)
                    {
                        string localName = selectedXrefNames[i].Substring(
                            selectedXrefNames[i].LastIndexOf('|') + 1);
                        if (PriorityXrefPrefix.Length > 0 &&
                            localName.StartsWith(PriorityXrefPrefix,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            priorityNumber = i + 1;
                            break;
                        }
                    }

                    if (selectedXrefNames.Count > 1)
                    {
                        ed.WriteMessage("\nSelected xrefs:");
                        for (int i = 0; i < selectedXrefNames.Count; i++)
                            ed.WriteMessage("\n  " + (i + 1) + "  " +
                                selectedXrefNames[i]);

                        while (true)
                        {
                            PromptStringOptions priorityOptions =
                                new PromptStringOptions(
                                    "\nPriority xref where files overlap <" +
                                    priorityNumber + ">: ");
                            var priorityAnswer =
                                AskString(priorityOptions);
                            if (priorityAnswer.Status == PromptStatus.Cancel)
                                return "EGSURFTRACE cancelled.";

                            if (priorityAnswer.Status != PromptStatus.OK ||
                                string.IsNullOrWhiteSpace(
                                    priorityAnswer.StringResult))
                                break;

                            int requestedNumber;
                            if (int.TryParse(
                                    priorityAnswer.StringResult.Trim(),
                                    out requestedNumber) &&
                                requestedNumber >= 1 &&
                                requestedNumber <= selectedXrefNames.Count)
                            {
                                priorityNumber = requestedNumber;
                                break;
                            }

                            ed.WriteMessage(
                                "\nXref number out of range; try again.");
                        }
                    }

                    string priorityXref =
                        selectedXrefNames[priorityNumber - 1];
                    log.WriteLine("Priority xref: " + priorityXref);

                    if (pipeMode)
                    {
                        string pipeReferences = null;
                        System.IO.DirectoryInfo pipeDirectory =
                            new System.IO.DirectoryInfo(drawingFolder);
                        while (pipeDirectory != null)
                        {
                            string candidate = System.IO.Path.Combine(
                                pipeDirectory.FullName, ReferencesFolderName);
                            if (System.IO.Directory.Exists(candidate))
                            {
                                pipeReferences = candidate;
                                break;
                            }
                            pipeDirectory = pipeDirectory.Parent;
                        }

                        if (pipeReferences == null)
                        {
                            using (System.Windows.Forms.FolderBrowserDialog browser =
                                new System.Windows.Forms.FolderBrowserDialog())
                            {
                                browser.Description =
                                    "Select the project's References folder";
                                if (browser.ShowDialog() !=
                                    System.Windows.Forms.DialogResult.OK)
                                    return "EGSURFTRACE: References folder not selected; nothing exported.";
                                pipeReferences = browser.SelectedPath;
                            }

                            if (!string.Equals(
                                System.IO.Path.GetFileName(
                                    pipeReferences.TrimEnd(
                                        System.IO.Path.DirectorySeparatorChar)),
                                ReferencesFolderName,
                                StringComparison.OrdinalIgnoreCase))
                                return "EGSURFTRACE: The selected folder is not named References; nothing exported.";
                        }

                        string pipeQuantities = System.IO.Path.Combine(
                            pipeReferences, QuantitiesFolderName);
                        System.IO.Directory.CreateDirectory(pipeQuantities);
                        return SurfTraceRunPipes(
                            drawingFolder, pipeQuantities,
                            chosenXrefs, priorityXref,
                            planPicks, log);
                    }

                    Plane drawingPlane =
                        new Plane(Point3d.Origin, Vector3d.ZAxis);
                    List<(Curve Geometry, string Type, string Xref)>
                        sourceCurves =
                            new List<(Curve Geometry, string Type, string Xref)>();
                    List<SurfTraceHatch> sidewalkHatches =
                        new List<SurfTraceHatch>();
                    List<(Curve Geometry, string Type, string Xref)>
                        sidewalkLines =
                            new List<(Curve Geometry, string Type, string Xref)>();
                    int unsupported = 0;

                    try
                    {
                        using (Transaction tr =
                            db.TransactionManager.StartTransaction())
                        {
                            BlockTable blocks =
                                (BlockTable)tr.GetObject(
                                    db.BlockTableId, OpenMode.ForRead);
                            SurfTraceCollect(tr,
                                blocks[BlockTableRecord.ModelSpace],
                                Matrix3d.Identity, false, chosenXrefs,
                                new HashSet<ObjectId>(), drawingPlane,
                                "",
                                sourceCurves, sidewalkHatches,
                                sidewalkLines, log, ref unsupported);
                            tr.Commit();
                        }

                        log.WriteLine("Selected xrefs: " +
                            string.Join(", ", chosenXrefs));
                        log.WriteLine("Projected EOP crossing curves: " +
                            sourceCurves.Count);
                        log.WriteLine("Readable sidewalk hatches: " +
                            sidewalkHatches.Count);
                        log.WriteLine("Unsupported or failed crossing pieces and hatches: " +
                            unsupported);

                        if (sourceCurves.Count == 0 &&
                            sidewalkHatches.Count == 0)
                            return "EGSURFTRACE: No usable EOP linework or sidewalk hatches found in the selected xrefs; no quantities or traces produced.";

                        System.IO.DirectoryInfo directory =
                            new System.IO.DirectoryInfo(drawingFolder);
                        string referencesFolder = null;
                        while (directory != null)
                        {
                            string candidate =
                                System.IO.Path.Combine(
                                    directory.FullName, ReferencesFolderName);
                            if (System.IO.Directory.Exists(candidate))
                            {
                                referencesFolder = candidate;
                                break;
                            }
                            directory = directory.Parent;
                        }

                        if (referencesFolder == null)
                        {
                            using (System.Windows.Forms.FolderBrowserDialog browser =
                                new System.Windows.Forms.FolderBrowserDialog())
                            {
                                browser.Description =
                                    "Select the project's References folder";
                                if (browser.ShowDialog() !=
                                    System.Windows.Forms.DialogResult.OK)
                                    return "EGSURFTRACE: References folder not selected; nothing drawn.";
                                referencesFolder = browser.SelectedPath;
                            }

                            if (!string.Equals(
                                System.IO.Path.GetFileName(
                                    referencesFolder.TrimEnd(
                                        System.IO.Path.DirectorySeparatorChar)),
                                ReferencesFolderName,
                                StringComparison.OrdinalIgnoreCase))
                                return "EGSURFTRACE: The selected folder is not named References; nothing drawn.";
                        }

                        string quantitiesFolder =
                            System.IO.Path.Combine(
                                referencesFolder, QuantitiesFolderName);
                        System.IO.Directory.CreateDirectory(quantitiesFolder);

                        System.Text.StringBuilder report =
                            new System.Text.StringBuilder();
                        List<SurfTraceProjectRow> projectRows =
                            new List<SurfTraceProjectRow>();
                        report.AppendLine("EGSURFTRACE");
                        report.AppendLine(
                            "Lengths assume drawing units are feet. Unsupported crossing geometry is recorded in the log.");
                        report.AppendLine(
                            "Hatch bulges and curve edges are sampled for 2D boundary intersections and containment; resulting stations are approximate.");
                        double runGrass = 0;
                        double runSidewalk = 0;
                        double runPavement = 0;
                        System.Globalization.CultureInfo invariant =
                            System.Globalization.CultureInfo.InvariantCulture;

                        foreach ((ObjectId Id, string Name) item in alignments)
                        {
                            try
                            {
                                double firstStation;
                                double lastStation;
                                Point3d startPoint = Point3d.Origin;
                                ObjectId egId = ObjectId.Null;
                                List<ObjectId> viewIds =
                                    new List<ObjectId>();
                                List<(double Station, string Type, string Xref)>
                                    crossings =
                                        new List<(double Station, string Type,
                                            string Xref)>();
                                HashSet<SurfTraceHatch> crossedHatches =
                                    new HashSet<SurfTraceHatch>();

                                using (Transaction tr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    Alignment alignment =
                                        (Alignment)tr.GetObject(
                                            item.Id, OpenMode.ForRead);
                                    firstStation = alignment.StartingStation;
                                    lastStation = alignment.EndingStation;

                                    double startX = 0;
                                    double startY = 0;
                                    alignment.PointLocation(firstStation, 0,
                                        ref startX, ref startY);
                                    startPoint = new Point3d(
                                        startX, startY, 0);

                                    foreach (ObjectId profileId in
                                        alignment.GetProfileIds())
                                    {
                                        Profile profile =
                                            (Profile)tr.GetObject(
                                                profileId, OpenMode.ForRead);
                                        if (string.Equals(profile.Name,
                                            item.Name + "-EG",
                                            StringComparison.OrdinalIgnoreCase))
                                        {
                                            egId = profileId;
                                            break;
                                        }
                                    }

                                    foreach (ObjectId viewId in
                                        alignment.GetProfileViewIds())
                                        viewIds.Add(viewId);

                                    if (!egId.IsNull)
                                    {
                                        foreach ((Curve Geometry, string Type,
                                            string Xref) source in sourceCurves)
                                        {
                                            Point3dCollection points =
                                                new Point3dCollection();

                                            source.Geometry.IntersectWith(
                                                alignment,
                                                Intersect.OnBothOperands,
                                                drawingPlane, points,
                                                IntPtr.Zero, IntPtr.Zero);

                                            foreach (Point3d point in points)
                                            {
                                                double station = 0;
                                                double offset = 0;
                                                alignment.StationOffset(
                                                    point.X, point.Y,
                                                    ref station, ref offset);
                                                if (station >= firstStation - 1e-6 &&
                                                    station <= lastStation + 1e-6 &&
                                                    Math.Abs(offset) <= 0.02)
                                                    crossings.Add((
                                                        Math.Max(firstStation,
                                                            Math.Min(
                                                                lastStation,
                                                                station)),
                                                        "PAVEMENT", source.Xref));
                                            }
                                        }

                                        foreach (SurfTraceHatch hatch
                                            in sidewalkHatches)
                                        {
                                            foreach (Polyline boundary
                                                in hatch.OuterLoops)
                                            {
                                                Point3dCollection points =
                                                    new Point3dCollection();
                                                boundary.IntersectWith(
                                                    alignment,
                                                    Intersect.OnBothOperands,
                                                    drawingPlane, points,
                                                    IntPtr.Zero, IntPtr.Zero);

                                                foreach (Point3d point in points)
                                                {
                                                    double station = 0;
                                                    double offset = 0;
                                                    alignment.StationOffset(
                                                        point.X, point.Y,
                                                        ref station, ref offset);
                                                    if (station >=
                                                            firstStation - 1e-6 &&
                                                        station <=
                                                            lastStation + 1e-6 &&
                                                        Math.Abs(offset) <= 0.02)
                                                    {
                                                        crossedHatches.Add(hatch);
                                                        crossings.Add((
                                                            Math.Max(firstStation,
                                                                Math.Min(
                                                                    lastStation,
                                                                    station)),
                                                            "SIDEWALK",
                                                            hatch.Xref));
                                                    }
                                                }
                                            }
                                        }
                                    }

                                    tr.Commit();
                                }

                                report.AppendLine();
                                report.AppendLine(item.Name);

                                if (egId.IsNull)
                                {
                                    string missing =
                                        "Missing profile " + item.Name +
                                        "-EG; alignment skipped.";
                                    log.WriteLine(item.Name + ": " + missing);
                                    report.AppendLine(missing);
                                    continue;
                                }

                                List<(double Start, double End)> coveredRanges =
                                    new List<(double Start, double End)>();
                                List<(double Station, bool Covered)>
                                    coverageSamples =
                                        new List<(double Station, bool Covered)>();

                                using (Transaction coverageTr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    Alignment coverageAlignment =
                                        (Alignment)coverageTr.GetObject(
                                            item.Id, OpenMode.ForRead);

                                    double coverageStation = firstStation;
                                    while (true)
                                    {
                                        double x = 0;
                                        double y = 0;
                                        coverageAlignment.PointLocation(
                                            coverageStation, 0, ref x, ref y);
                                        Point2d point = new Point2d(x, y);
                                        bool covered = false;

                                        foreach ((Curve Geometry, string Type,
                                            string Xref) source in sourceCurves)
                                        {
                                            if (!SurfTraceIsPrioritySource(
                                                source.Xref, priorityXref))
                                                continue;

                                            Point3d nearest =
                                                source.Geometry.GetClosestPointTo(
                                                    new Point3d(x, y, 0), false);
                                            double dx = nearest.X - x;
                                            double dy = nearest.Y - y;
                                            if (dx * dx + dy * dy <= 25.0 * 25.0)
                                            {
                                                covered = true;
                                                break;
                                            }
                                        }

                                        coverageSamples.Add((
                                            coverageStation, covered));
                                        if (coverageStation >= lastStation - 1e-8)
                                            break;
                                        coverageStation = Math.Min(
                                            lastStation, coverageStation + 2.0);
                                    }
                                    coverageTr.Commit();
                                }

                                for (int i = 0; i < coverageSamples.Count; i++)
                                {
                                    if (!coverageSamples[i].Covered)
                                        continue;

                                    if (i > 0 && coverageSamples[i - 1].Covered)
                                        continue;

                                    int last = i;
                                    while (last + 1 < coverageSamples.Count &&
                                        coverageSamples[last + 1].Covered)
                                        last++;

                                    double start = i == 0
                                        ? firstStation
                                        : (coverageSamples[i - 1].Station +
                                           coverageSamples[i].Station) / 2.0;
                                    double end = last ==
                                            coverageSamples.Count - 1
                                        ? lastStation
                                        : (coverageSamples[last].Station +
                                           coverageSamples[last + 1].Station) / 2.0;

                                    if (coveredRanges.Count > 0 &&
                                        start -
                                            coveredRanges[
                                                coveredRanges.Count - 1].End <
                                                50.0)
                                    {
                                        int previous = coveredRanges.Count - 1;
                                        coveredRanges[previous] = (
                                            coveredRanges[previous].Start, end);
                                    }
                                    else
                                    {
                                        coveredRanges.Add((start, end));
                                    }

                                    i = last;
                                }

                                foreach ((double Start, double End) range
                                    in coveredRanges)
                                    log.WriteLine(
                                        item.Name + ": priority EOP coverage " +
                                        range.Start.ToString("F3", invariant) +
                                        "–" +
                                        range.End.ToString("F3", invariant) +
                                        "; xref " + priorityXref + ".");

                                int droppedEopCrossings = 0;
                                List<(double Station, string Type, string Xref)>
                                    selectedCrossings =
                                        new List<(double Station, string Type,
                                            string Xref)>();
                                foreach ((double Station, string Type,
                                    string Xref) crossing in crossings)
                                {
                                    if (crossing.Type == "SIDEWALK")
                                    {
                                        selectedCrossings.Add(crossing);
                                        continue;
                                    }

                                    bool covered = SurfTraceIsCovered(
                                        coveredRanges, crossing.Station);
                                    bool priority = SurfTraceIsPrioritySource(
                                        crossing.Xref, priorityXref);
                                    if (covered == priority)
                                        selectedCrossings.Add(crossing);
                                    else if (covered && !priority)
                                        droppedEopCrossings++;
                                }
                                crossings = selectedCrossings;
                                crossings.Sort((a, b) =>
                                    a.Station.CompareTo(b.Station));

                                List<double> eopStations =
                                    new List<double>();
                                List<double> sidewalkStations =
                                    new List<double>();
                                foreach ((double Station, string Type,
                                    string Xref) crossing in crossings)
                                {
                                    if (crossing.Type == "PAVEMENT")
                                        eopStations.Add(crossing.Station);
                                    else
                                        sidewalkStations.Add(
                                            crossing.Station);
                                }

                                List<(double First, double Last,
                                    List<double> Stations)> edges =
                                    new List<(double First, double Last,
                                        List<double> Stations)>();
                                foreach (double station in eopStations)
                                {
                                    if (edges.Count == 0 ||
                                        station -
                                            edges[edges.Count - 1].Last >
                                                4.0)
                                    {
                                        edges.Add((
                                            station, station,
                                            new List<double> { station }));
                                    }
                                    else
                                    {
                                        int lastIndex = edges.Count - 1;
                                        (double First, double Last,
                                            List<double> Stations) edge =
                                            edges[lastIndex];
                                        edge.Last = station;
                                        edge.Stations.Add(station);
                                        edges[lastIndex] = edge;
                                    }
                                }



                                sidewalkStations.Sort();

                                List<(double Station, Point2d Point,
                                    bool Inside, bool Edge)> samples =
                                    new List<(double Station, Point2d Point,
                                        bool Inside, bool Edge)>();
                                List<HashSet<string>> sidewalkSampleXrefs =
                                    new List<HashSet<string>>();
                                List<Point2d> alignmentPoints =
                                    new List<Point2d>();
                                Dictionary<SurfTraceHatch, double> sampledDistances =
                                    new Dictionary<SurfTraceHatch, double>();
                                using (Transaction sampleTr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    Alignment sampleAlignment =
                                        (Alignment)sampleTr.GetObject(
                                            item.Id, OpenMode.ForRead);

                                    double station = firstStation;
                                    while (true)
                                    {
                                        double x = 0;
                                        double y = 0;
                                        sampleAlignment.PointLocation(
                                            station, 0, ref x, ref y);
                                        Point2d point = new Point2d(x, y);
                                        alignmentPoints.Add(point);

                                        bool inside = false;
                                        bool edge = false;
                                        HashSet<string> contributingXrefs =
                                            new HashSet<string>(
                                                StringComparer.OrdinalIgnoreCase);
                                        foreach (SurfTraceHatch hatch
                                            in sidewalkHatches)
                                        {
                                            double distance =
                                                SurfTraceBoundaryDistance(
                                                    hatch, point);
                                            double previous;
                                            if (!sampledDistances.TryGetValue(
                                                hatch, out previous) ||
                                                distance < previous)
                                                sampledDistances[hatch] = distance;

                                            bool hatchInside =
                                                SurfTraceInsideAny(
                                                    new List<SurfTraceHatch>
                                                        { hatch }, point);
                                            bool hatchEdge =
                                                !hatchInside &&
                                                distance <= 1.0;

                                            if (hatchInside)
                                            {
                                                inside = true;
                                                contributingXrefs.Add(hatch.Xref);
                                            }
                                            else if (hatchEdge)
                                            {
                                                edge = true;
                                                contributingXrefs.Add(hatch.Xref);
                                            }
                                        }

                                        samples.Add((
                                            station, point, inside, edge));
                                        sidewalkSampleXrefs.Add(
                                            contributingXrefs);

                                        if (station >= lastStation - 1e-8)
                                            break;
                                        station = Math.Min(
                                            lastStation, station + 2.0);
                                    }
                                    sampleTr.Commit();
                                }

                                bool sidewalkAtStart =
                                    samples.Count > 0 && samples[0].Inside;
                                log.WriteLine(item.Name +
                                    ": alignment start point " +
                                    (sidewalkAtStart
                                        ? "inside"
                                        : "outside") +
                                    " selected sidewalk hatches.");
                                log.WriteLine(item.Name +
                                    ": non-priority EOP crossings dropped: " +
                                    droppedEopCrossings + ".");

                                foreach (SurfTraceHatch hatch
                                    in sidewalkHatches)
                                {
                                    double sampledMinimum =
                                        sampledDistances[hatch];
                                    if (sampledMinimum > 52.0 &&
                                        !crossedHatches.Contains(hatch))
                                        continue;

                                    double minimum =
                                        crossedHatches.Contains(hatch)
                                            ? 0
                                            : SurfTraceBoundaryAlignmentDistance(
                                                hatch, alignmentPoints);
                                    if (minimum <= 50.0)
                                        log.WriteLine(
                                            item.Name +
                                            ": sidewalk hatch handle " +
                                            hatch.Handle + "; xref " +
                                            hatch.Xref + "; loop count " +
                                            hatch.LoopCount +
                                            "; minimum boundary distance (2-foot alignment approximation) " +
                                            minimum.ToString(
                                                "F3", invariant) + " ft.");
                                }

                                List<(double Start, double End,
                                    bool Inside, bool Edge,
                                    HashSet<string> Xrefs)> sidewalkRuns =
                                    new List<(double Start, double End,
                                        bool Inside, bool Edge,
                                        HashSet<string> Xrefs)>();

                                for (int i = 0; i < samples.Count; i++)
                                {
                                    if (!samples[i].Inside &&
                                        !samples[i].Edge)
                                        continue;

                                    double start = i == 0
                                        ? firstStation
                                        : (samples[i - 1].Station +
                                           samples[i].Station) / 2.0;
                                    double end = i == samples.Count - 1
                                        ? lastStation
                                        : (samples[i].Station +
                                           samples[i + 1].Station) / 2.0;

                                    if (sidewalkRuns.Count > 0 &&
                                        start <= sidewalkRuns[
                                            sidewalkRuns.Count - 1].End +
                                                1e-8)
                                    {
                                        int index =
                                            sidewalkRuns.Count - 1;
                                        (double Start, double End,
                                            bool Inside, bool Edge,
                                            HashSet<string> Xrefs) previous =
                                            sidewalkRuns[index];
                                        previous.Xrefs.UnionWith(
                                            sidewalkSampleXrefs[i]);
                                        sidewalkRuns[index] = (
                                            previous.Start,
                                            Math.Max(previous.End, end),
                                            previous.Inside ||
                                                samples[i].Inside,
                                            previous.Edge ||
                                                samples[i].Edge,
                                            previous.Xrefs);
                                    }
                                    else
                                    {
                                        sidewalkRuns.Add((
                                            start, end,
                                            samples[i].Inside,
                                            samples[i].Edge,
                                            new HashSet<string>(
                                                sidewalkSampleXrefs[i],
                                                StringComparer.OrdinalIgnoreCase)));
                                    }
                                }

                                for (int i = 0; i < sidewalkRuns.Count; i++)
                                {
                                    (double Start, double End,
                                        bool Inside, bool Edge,
                                        HashSet<string> Xrefs) run =
                                        sidewalkRuns[i];
                                    double start = run.Start;
                                    double end = run.End;
                                    double startDistance = 2.0 + 1e-8;
                                    double endDistance = 2.0 + 1e-8;

                                    foreach (double crossing
                                        in sidewalkStations)
                                    {
                                        double fromStart =
                                            Math.Abs(crossing - run.Start);
                                        if (fromStart < startDistance)
                                        {
                                            start = crossing;
                                            startDistance = fromStart;
                                        }

                                        double fromEnd =
                                            Math.Abs(crossing - run.End);
                                        if (fromEnd < endDistance)
                                        {
                                            end = crossing;
                                            endDistance = fromEnd;
                                        }
                                    }

                                    if (end <= start + 1e-8)
                                    {
                                        start = run.Start;
                                        end = run.End;
                                    }

                                    sidewalkRuns[i] = (
                                        Math.Max(firstStation, start),
                                        Math.Min(lastStation, end),
                                        run.Inside, run.Edge, run.Xrefs);
                                }

                                sidewalkRuns.Sort((a, b) =>
                                    a.Start.CompareTo(b.Start));
                                List<(double Start, double End,
                                    bool Inside, bool Edge,
                                    HashSet<string> Xrefs)> mergedSidewalk =
                                    new List<(double Start, double End,
                                        bool Inside, bool Edge,
                                        HashSet<string> Xrefs)>();

                                foreach ((double Start, double End,
                                    bool Inside, bool Edge,
                                    HashSet<string> Xrefs) run
                                    in sidewalkRuns)
                                {
                                    if (mergedSidewalk.Count > 0 &&
                                        run.Start - mergedSidewalk[
                                            mergedSidewalk.Count - 1].End <
                                                3.0)
                                    {
                                        int index =
                                            mergedSidewalk.Count - 1;
                                        (double Start, double End,
                                            bool Inside, bool Edge,
                                            HashSet<string> Xrefs) previous =
                                            mergedSidewalk[index];
                                        if (run.Start > previous.End)
                                            log.WriteLine(
                                                item.Name +
                                                ": merged sidewalk gap " +
                                                previous.End.ToString(
                                                    "F3", invariant) +
                                                "-" +
                                                run.Start.ToString(
                                                    "F3", invariant) + ".");
                                        previous.Xrefs.UnionWith(run.Xrefs);
                                        mergedSidewalk[index] = (
                                            previous.Start,
                                            Math.Max(previous.End, run.End),
                                            previous.Inside || run.Inside,
                                            previous.Edge || run.Edge,
                                            previous.Xrefs);
                                    }
                                    else
                                    {
                                        mergedSidewalk.Add(run);
                                    }
                                }

                                List<(double Start, double End, string Type)>
                                    zones =
                                    new List<(double Start, double End,
                                        string Type)>();
                                double sidewalkCursor = firstStation;
                                foreach ((double Start, double End,
                                    bool Inside, bool Edge,
                                    HashSet<string> Xrefs) run
                                    in mergedSidewalk)
                                {
                                    if (run.End - run.Start < 2.0)
                                    {
                                        log.WriteLine(
                                            item.Name +
                                            ": SIDEWALK stretch " +
                                            run.Start.ToString(
                                                "F3", invariant) +
                                            "-" +
                                            run.End.ToString(
                                                "F3", invariant) +
                                            " shorter than 2 feet; classified GRASS.");
                                        continue;
                                    }

                                    if (run.Start > sidewalkCursor + 1e-8)
                                        zones.Add((
                                            sidewalkCursor,
                                            run.Start, "GRASS"));
                                    zones.Add((
                                        run.Start, run.End, "SIDEWALK"));
                                    sidewalkCursor = run.End;

                                    List<string> stretchXrefs =
                                        new List<string>(run.Xrefs);
                                    stretchXrefs.Sort(
                                        StringComparer.OrdinalIgnoreCase);
                                    log.WriteLine(
                                        item.Name +
                                        ": SIDEWALK stretch " +
                                        run.Start.ToString(
                                            "F3", invariant) +
                                        "-" +
                                        run.End.ToString(
                                            "F3", invariant) +
                                        "; source: " +
                                        (run.Inside && run.Edge
                                            ? "inside and edge tolerance samples"
                                            : run.Inside
                                                ? "inside samples"
                                                : "edge tolerance samples") +
                                        "; xref(s): " +
                                        string.Join(", ", stretchXrefs) +
                                        ".");
                                }

                                if (lastStation >
                                    sidewalkCursor + 1e-8)
                                    zones.Add((
                                        sidewalkCursor,
                                        lastStation, "GRASS"));

                                List<(double Start, double End, string Type)>
                                    consolidated =
                                    new List<(double Start, double End,
                                        string Type)>();
                                foreach ((double Start, double End,
                                    string Type) zone in zones)
                                {
                                    if (consolidated.Count > 0 &&
                                        consolidated[
                                            consolidated.Count - 1]
                                            .Type == zone.Type)
                                    {
                                        int index =
                                            consolidated.Count - 1;
                                        (double Start, double End,
                                            string Type) previous =
                                            consolidated[index];
                                        consolidated[index] = (
                                            previous.Start,
                                            zone.End,
                                            zone.Type);
                                    }
                                    else
                                    {
                                        consolidated.Add(zone);
                                    }
                                }

                                zones.Clear();
                                List<(double Start, double End, int EdgeCount)>
                                    gaps =
                                    new List<(double Start, double End,
                                        int EdgeCount)>();
                                HashSet<int> assignedEdges =
                                    new HashSet<int>();
                                for (int gapIndex = 0;
                                    gapIndex < consolidated.Count; gapIndex++)
                                {
                                    (double Start, double End, string Type)
                                        region = consolidated[gapIndex];
                                    if (region.Type == "SIDEWALK")
                                    {
                                        zones.Add(region);
                                        continue;
                                    }

                                    List<int> gapEdgeIndices =
                                        new List<int>();
                                    for (int edgeIndex = 0;
                                        edgeIndex < edges.Count; edgeIndex++)
                                    {
                                        double groupStation =
                                            (edges[edgeIndex].First +
                                             edges[edgeIndex].Last) / 2.0;
                                        if (groupStation >=
                                                region.Start - 1e-6 &&
                                            groupStation <=
                                                region.End + 1e-6)
                                        {
                                            gapEdgeIndices.Add(edgeIndex);
                                            assignedEdges.Add(edgeIndex);
                                        }
                                    }

                                    gaps.Add((
                                        region.Start, region.End,
                                        gapEdgeIndices.Count));

                                    bool odd =
                                        gapEdgeIndices.Count % 2 != 0;
                                    bool firstGap =
                                        gapIndex == 0 &&
                                        Math.Abs(region.Start -
                                            firstStation) < 1e-6;
                                    bool lastGap =
                                        gapIndex == consolidated.Count - 1 &&
                                        Math.Abs(region.End -
                                            lastStation) < 1e-6;

                                    if (odd && !firstGap && !lastGap)
                                    {
                                        log.WriteLine(
                                            item.Name +
                                            ": ODD EDGES IN GAP " +
                                            region.Start.ToString(
                                                "F3", invariant) +
                                            "–" +
                                            region.End.ToString(
                                                "F3", invariant));

                                        foreach (int edgeIndex in
                                            gapEdgeIndices)
                                        {
                                            (double First, double Last,
                                                List<double> Stations) edge =
                                                edges[edgeIndex];
                                            log.WriteLine(
                                                item.Name +
                                                ": EOP group stations [" +
                                                string.Join(", ",
                                                    edge.Stations.ConvertAll(
                                                        station =>
                                                            station.ToString(
                                                                "F3",
                                                                invariant))) +
                                                "]; " +
                                                edge.Stations.Count +
                                                " lines; no edge station used (odd interior gap classified GRASS).");
                                        }

                                        zones.Add((
                                            region.Start, region.End,
                                            "GRASS"));
                                        continue;
                                    }

                                    bool startsInPavement =
                                        odd && firstGap && !lastGap;

                                    if (odd && lastGap)
                                    {
                                        (double First, double Last,
                                            List<double> Stations) finalEdge =
                                            edges[gapEdgeIndices[
                                                gapEdgeIndices.Count - 1]];
                                        if (firstGap)
                                            log.WriteLine(
                                                item.Name +
                                                ": whole alignment is one odd-edge gap; applying last-gap rule.");
                                        log.WriteLine(
                                            item.Name +
                                            ": ALIGNMENT ENDS IN PAVEMENT; edge station " +
                                            finalEdge.Last.ToString(
                                                "F3", invariant) +
                                            ", alignment end station " +
                                            lastStation.ToString(
                                                "F3", invariant) + ".");
                                    }
                                    else if (startsInPavement)
                                    {
                                        (double First, double Last,
                                            List<double> Stations) initialEdge =
                                            edges[gapEdgeIndices[0]];
                                        log.WriteLine(
                                            item.Name +
                                            ": ALIGNMENT STARTS IN PAVEMENT; alignment start station " +
                                            firstStation.ToString(
                                                "F3", invariant) +
                                            ", edge station " +
                                            initialEdge.First.ToString(
                                                "F3", invariant) + ".");
                                    }

                                    bool pavementOn =
                                        startsInPavement;
                                    double cursor = region.Start;
                                    foreach (int edgeIndex in
                                        gapEdgeIndices)
                                    {
                                        (double First, double Last,
                                            List<double> Stations) edge =
                                            edges[edgeIndex];
                                        double usedStation =
                                            pavementOn
                                                ? edge.First
                                                : edge.Last;
                                        usedStation = Math.Max(
                                            region.Start,
                                            Math.Min(
                                                region.End,
                                                usedStation));

                                        log.WriteLine(
                                            item.Name +
                                            ": EOP group stations [" +
                                            string.Join(", ",
                                                edge.Stations.ConvertAll(
                                                    station =>
                                                        station.ToString(
                                                            "F3",
                                                            invariant))) +
                                            "]; " +
                                            edge.Stations.Count +
                                            " lines; " +
                                            (pavementOn
                                                ? "switch OFF at "
                                                : "switch ON at ") +
                                            usedStation.ToString(
                                                "F3", invariant) + ".");

                                        if (usedStation > cursor + 1e-8)
                                            zones.Add((
                                                cursor, usedStation,
                                                pavementOn
                                                    ? "PAVEMENT"
                                                    : "GRASS"));

                                        cursor = Math.Max(
                                            cursor, usedStation);
                                        pavementOn = !pavementOn;
                                    }

                                    if (region.End > cursor + 1e-8)
                                        zones.Add((
                                            cursor, region.End,
                                            pavementOn
                                                ? "PAVEMENT"
                                                : "GRASS"));
                                }



                                for (int edgeIndex = 0;
                                    edgeIndex < edges.Count; edgeIndex++)
                                {
                                    if (assignedEdges.Contains(edgeIndex))
                                        continue;

                                    (double First, double Last,
                                        List<double> Stations) edge =
                                        edges[edgeIndex];
                                    log.WriteLine(
                                        item.Name +
                                        ": EOP group stations [" +
                                        string.Join(", ",
                                            edge.Stations.ConvertAll(
                                                station =>
                                                    station.ToString(
                                                        "F3", invariant))) +
                                        "]; " + edge.Stations.Count +
                                        " lines; no edge station used (outside a gap).");
                                }

                                List<(double Start, double End, string Type)>
                                    finished =
                                    new List<(double Start, double End,
                                        string Type)>();
                                foreach ((double Start, double End,
                                    string Type) zone in zones)
                                {
                                    string type = zone.Type;
                                    if (type != "GRASS" &&
                                        zone.End - zone.Start < 1.0)
                                    {
                                        log.WriteLine(item.Name + ": " +
                                            type + " stretch " +
                                            zone.Start.ToString(
                                                "F3", invariant) + "-" +
                                            zone.End.ToString(
                                                "F3", invariant) +
                                            " shorter than 1 foot; classified GRASS.");
                                        type = "GRASS";
                                    }

                                    if (finished.Count > 0 &&
                                        finished[finished.Count - 1]
                                            .Type == type)
                                    {
                                        int index = finished.Count - 1;
                                        (double Start, double End,
                                            string Type) previous =
                                            finished[index];
                                        finished[index] = (
                                            previous.Start,
                                            zone.End,
                                            type);
                                    }
                                    else
                                    {
                                        finished.Add((
                                            zone.Start,
                                            zone.End,
                                            type));
                                    }
                                }
                                zones = finished;

                                List<(double Start, double End)> driveways =
                                    new List<(double Start, double End)>();
                                for (int zoneIndex = 1;
                                    zoneIndex + 1 < zones.Count; zoneIndex++)
                                {
                                    (double Start, double End, string Type)
                                        gap = zones[zoneIndex];
                                    if (gap.Type != "GRASS" ||
                                        zones[zoneIndex - 1].Type != "SIDEWALK" ||
                                        zones[zoneIndex + 1].Type != "SIDEWALK" ||
                                        gap.End - gap.Start > 40.0)
                                        continue;

                                    bool containsPavementEdge = false;
                                    foreach ((double First, double Last,
                                        List<double> Stations) edge in edges)
                                    {
                                        if (edge.Last >= gap.Start - 1e-6 &&
                                            edge.First <= gap.End + 1e-6)
                                        {
                                            containsPavementEdge = true;
                                            break;
                                        }
                                    }
                                    if (containsPavementEdge)
                                        continue;

                                    driveways.Add((gap.Start, gap.End));
                                    zones[zoneIndex] = (
                                        gap.Start, gap.End, "SIDEWALK");
                                    log.WriteLine(
                                        item.Name + ": DRIVEWAY [" +
                                        gap.Start.ToString("F3", invariant) +
                                        "]–[" +
                                        gap.End.ToString("F3", invariant) +
                                        "] | length [" +
                                        (gap.End - gap.Start).ToString(
                                            "F3", invariant) + "]");
                                }

                                List<(double Start, double End, string Type)>
                                    drivewayMerged =
                                    new List<(double Start, double End,
                                        string Type)>();
                                foreach ((double Start, double End, string Type)
                                    zone in zones)
                                {
                                    if (drivewayMerged.Count > 0 &&
                                        drivewayMerged[
                                            drivewayMerged.Count - 1].Type ==
                                            zone.Type)
                                    {
                                        int last = drivewayMerged.Count - 1;
                                        drivewayMerged[last] = (
                                            drivewayMerged[last].Start,
                                            zone.End, zone.Type);
                                    }
                                    else
                                        drivewayMerged.Add(zone);
                                }
                                zones = drivewayMerged;

                                int longGapCount = 0;
                                using (Transaction gapTr =
                                    db.TransactionManager.StartTransaction())
                                {
                                    Alignment gapAlignment =
                                        (Alignment)gapTr.GetObject(
                                            item.Id, OpenMode.ForRead);

                                    foreach ((double Start, double End,
                                        int EdgeCount) gap in gaps)
                                    {
                                        if (gap.EdgeCount != 0 ||
                                            gap.End - gap.Start < 20.0)
                                            continue;

                                        longGapCount++;
                                        double midpoint =
                                            (gap.Start + gap.End) / 2.0;
                                        double midpointX = 0;
                                        double midpointY = 0;
                                        gapAlignment.PointLocation(
                                            midpoint, 0,
                                            ref midpointX, ref midpointY);
                                        Point2d midpointPoint =
                                            new Point2d(midpointX, midpointY);
                                        log.WriteLine(
                                            item.Name + ": LONG GAP " +
                                            gap.Start.ToString("F3", invariant) +
                                            "–" +
                                            gap.End.ToString("F3", invariant) +
                                            " | length " +
                                            (gap.End - gap.Start).ToString(
                                                "F3", invariant));

                                        SurfTraceHatch nearestHatch = null;
                                        double nearestHatchDistance =
                                            double.PositiveInfinity;
                                        foreach (SurfTraceHatch hatch
                                            in sidewalkHatches)
                                        {
                                            double distance =
                                                SurfTraceBoundaryDistance(
                                                    hatch, midpointPoint);
                                            if (distance <
                                                nearestHatchDistance)
                                            {
                                                nearestHatchDistance = distance;
                                                nearestHatch = hatch;
                                            }
                                        }

                                        if (nearestHatch == null)
                                        {
                                            log.WriteLine(
                                                "  Nearest sidewalk hatch: none.");
                                        }
                                        else
                                        {
                                            bool midpointInIsland = false;
                                            foreach (Polyline island
                                                in nearestHatch.IslandLoops)
                                            {
                                                if (SurfTraceInsideLoop(
                                                    island, midpointPoint))
                                                {
                                                    midpointInIsland = true;
                                                    break;
                                                }
                                            }

                                            log.WriteLine(
                                                "  Nearest sidewalk hatch: " +
                                                nearestHatch.Handle +
                                                "; xref " + nearestHatch.Xref +
                                                "; midpoint-to-outer-boundary 2D distance " +
                                                nearestHatchDistance.ToString(
                                                    "F3", invariant) + " ft.");
                                            log.WriteLine(
                                                "  Has island loops: " +
                                                (nearestHatch.IslandLoops.Count > 0
                                                    ? "Yes" : "No") +
                                                "; midpoint inside an island: " +
                                                (midpointInIsland
                                                    ? "Yes" : "No") + ".");
                                        }

                                        double nearestLineDistance =
                                            double.PositiveInfinity;
                                        foreach ((Curve Geometry, string Type,
                                            string Xref) sidewalkLine in sidewalkLines)
                                        {
                                            try
                                            {
                                                Point3d closest =
                                                    sidewalkLine.Geometry
                                                        .GetClosestPointTo(
                                                            new Point3d(
                                                                midpointX,
                                                                midpointY, 0),
                                                            false);
                                                double dx =
                                                    midpointX - closest.X;
                                                double dy =
                                                    midpointY - closest.Y;
                                                nearestLineDistance = Math.Min(
                                                    nearestLineDistance,
                                                    Math.Sqrt(dx * dx +
                                                        dy * dy));
                                            }
                                            catch (Exception exception)
                                            {
                                                log.WriteLine(
                                                    "  Sidewalk diagnostic line distance failed: " +
                                                    exception.Message);
                                            }
                                        }

                                        log.WriteLine(
                                            "  Midpoint-to-nearest V-SDWLK linework 2D distance: " +
                                            (double.IsPositiveInfinity(
                                                nearestLineDistance)
                                                ? "none"
                                                : nearestLineDistance.ToString(
                                                    "F3", invariant) + " ft."));
                                    }

                                    gapTr.Commit();
                                }
                                ed.WriteMessage("\n" + item.Name +
                                    ": " + longGapCount +
                                    " long gaps (20 ft or longer, no pavement edge).");

                                foreach ((double Start, double End,
                                    int EdgeCount) gap in gaps)
                                {
                                    List<string> classifications =
                                        new List<string>();
                                    foreach ((double Start, double End,
                                        string Type) zone in zones)
                                    {
                                        double start = Math.Max(
                                            gap.Start, zone.Start);
                                        double end = Math.Min(
                                            gap.End, zone.End);
                                        if (end <= start + 1e-8)
                                            continue;

                                        classifications.Add(
                                            zone.Type + " " +
                                            start.ToString(
                                                "F3", invariant) +
                                            "–" +
                                            end.ToString(
                                                "F3", invariant));
                                    }

                                    log.WriteLine(
                                        item.Name + ": gap " +
                                        gap.Start.ToString(
                                            "F3", invariant) +
                                        "–" +
                                        gap.End.ToString(
                                            "F3", invariant) +
                                        "; " + gap.EdgeCount +
                                        " pavement edges; classification: " +
                                        string.Join(
                                            "; ", classifications));
                                }

                                double grass = 0;
                                double sidewalk = 0;
                                double pavement = 0;
                                report.AppendLine(
                                    "Start Station, End Station, Type, Length (ft)");

                                string safeName = item.Name;
                                foreach (char character in
                                    System.IO.Path.GetInvalidFileNameChars())
                                    safeName =
                                        safeName.Replace(character, '_');
                                string csvPath =
                                    System.IO.Path.Combine(
                                        quantitiesFolder,
                                        safeName + "_ZONES.csv");

                                using (System.IO.StreamWriter csv =
                                    new System.IO.StreamWriter(
                                        csvPath, false))
                                {
                                    csv.WriteLine(
                                        "Start Station,End Station,Type,Length");
                                    foreach ((double Start, double End,
                                        string Type) zone in zones)
                                    {
                                        double length =
                                            zone.End - zone.Start;
                                        if (zone.Type == "GRASS")
                                            grass += length;
                                        else if (zone.Type == "SIDEWALK")
                                            sidewalk += length;
                                        else
                                            pavement += length;

                                        string row =
                                            zone.Start.ToString(
                                                "F3", invariant) + "," +
                                            zone.End.ToString(
                                                "F3", invariant) + "," +
                                            zone.Type + "," +
                                            length.ToString(
                                                "F3", invariant);
                                        csv.WriteLine(row);
                                        report.AppendLine(row);
                                    }
                                }

                                log.WriteLine(item.Name +
                                    ": quantities saved to " + csvPath);
                                runGrass += grass;
                                runSidewalk += sidewalk;
                                runPavement += pavement;

                                report.AppendLine(
                                    "Totals (linear ft): GRASS " +
                                    grass.ToString("F3", invariant) +
                                    "; SIDEWALK " +
                                    sidewalk.ToString("F3", invariant) +
                                    "; PAVEMENT " +
                                    pavement.ToString("F3", invariant));

                                double drivewayLength = 0;
                                foreach ((double Start, double End)
                                    driveway in driveways)
                                    drivewayLength +=
                                        driveway.End - driveway.Start;
                                report.AppendLine(
                                    "Driveway (included in sidewalk): " +
                                    drivewayLength.ToString("F3", invariant) +
                                    " ft.");

                                projectRows.Add(new SurfTraceProjectRow
                                {
                                    Source = "Alignment",
                                    Name = item.Name,
                                    Total = lastStation - firstStation,
                                    Pavement = pavement,
                                    Sidewalk = sidewalk,
                                    Driveway = drivewayLength,
                                    Grass = grass
                                });

                                List<(double Start, double End, string Type)> surfaceGapIntervals =
                                    new List<(double Start, double End, string Type)>();
                                foreach (ObjectId viewId in viewIds)
                                {
                                    string viewDescription =
                                        viewId.ToString();
                                    try
                                    {
                                        int drawn = 0;
                                        ObjectIdCollection createdTraces =
                                            new ObjectIdCollection();
                                        using (Transaction tr =
                                            db.TransactionManager
                                                .StartTransaction())
                                        {
                                            ProfileView view =
                                                (ProfileView)tr.GetObject(
                                                    viewId,
                                                    OpenMode.ForRead);
                                            Profile eg =
                                                (Profile)tr.GetObject(
                                                    egId,
                                                    OpenMode.ForRead);

                                            viewDescription =
                                                view.Name + " (" +
                                                view.Handle.ToString() +
                                                ")";
                                            string viewHandle =
                                                view.Handle.ToString();

                                            BlockTable blocks =
                                                (BlockTable)tr.GetObject(
                                                    db.BlockTableId,
                                                    OpenMode.ForRead);
                                            BlockTableRecord modelSpace =
                                                (BlockTableRecord)tr.GetObject(
                                                    blocks[
                                                        BlockTableRecord
                                                            .ModelSpace],
                                                    OpenMode.ForRead);

                                            List<ObjectId> oldTraces =
                                                new List<ObjectId>();
                                            foreach (ObjectId entityId in
                                                modelSpace)
                                            {
                                                Polyline existing =
                                                    tr.GetObject(
                                                        entityId,
                                                        OpenMode.ForRead)
                                                        as Polyline;
                                                if (existing == null)
                                                    continue;

                                                using (ResultBuffer data =
                                                    existing
                                                        .GetXDataForApplication(
                                                            "KH_SURFTRACE"))
                                                {
                                                    if (data == null)
                                                        continue;
                                                    TypedValue[] values =
                                                        data.AsArray();
                                                    if (values.Length > 1 &&
                                                        values[1].TypeCode ==
                                                            1000 &&
                                                        string.Equals(
                                                            values[1].Value
                                                                as string,
                                                            viewHandle,
                                                            StringComparison
                                                                .OrdinalIgnoreCase))
                                                        oldTraces.Add(
                                                            entityId);
                                                }
                                            }

                                            RegAppTable applications =
                                                (RegAppTable)tr.GetObject(
                                                    db.RegAppTableId,
                                                    OpenMode.ForRead);
                                            if (!applications.Has(
                                                "KH_SURFTRACE"))
                                            {
                                                applications.UpgradeOpen();
                                                RegAppTableRecord
                                                    registration =
                                                    new RegAppTableRecord();
                                                registration.Name =
                                                    "KH_SURFTRACE";
                                                applications.Add(
                                                    registration);
                                                tr.AddNewlyCreatedDBObject(
                                                    registration, true);
                                            }

                                            foreach (ObjectId oldId in
                                                oldTraces)
                                            {
                                                Polyline oldTrace =
                                                    (Polyline)tr.GetObject(
                                                        oldId,
                                                        OpenMode.ForWrite);
                                                oldTrace.Erase();
                                            }

                                            modelSpace.UpgradeOpen();

                                            foreach ((double Start,
                                                double End,
                                                string Type) zone in zones)
                                            {
                                                if (zone.Type == "GRASS")
                                                    continue;

                                                double start = Math.Max(
                                                    zone.Start,
                                                    view.StationStart);
                                                double end = Math.Min(
                                                    zone.End,
                                                    view.StationEnd);
                                                if (end <= start + 1e-8)
                                                    continue;

                                                int stretchPieces = 0;
                                                try
                                                {
                                                    List<double> traceStations =
                                                        new List<double>();
                                                    traceStations.Add(start);
                                                    double wholeFoot =
                                                        Math.Floor(start) +
                                                        1.0;
                                                    while (wholeFoot <
                                                        end - 1e-8)
                                                    {
                                                        traceStations.Add(
                                                            wholeFoot);
                                                        wholeFoot += 1.0;
                                                    }
                                                    traceStations.Add(end);

                                                    List<double?> elevations =
                                                        new List<double?>();
                                                    bool[] groundWasValid =
                                                        new bool[traceStations.Count];
                                                    int validCount = 0;
                                                    for (int i = 0; i < traceStations.Count; i++)
                                                    {
                                                        double station = traceStations[i];
                                                        double elevation = double.NaN;
                                                        try
                                                        {
                                                            elevation = eg.ElevationAt(station);
                                                        }
                                                        catch (Exception)
                                                        {
                                                        }

                                                        if (double.IsNaN(elevation) ||
                                                            double.IsInfinity(elevation))
                                                        {
                                                            elevations.Add(null);
                                                            log.WriteLine(
                                                                item.Name + " / " +
                                                                viewDescription +
                                                                ": NO GROUND [" +
                                                                station.ToString(
                                                                    "F3", invariant) + "]");
                                                        }
                                                        else
                                                        {
                                                            elevations.Add(elevation);
                                                            groundWasValid[i] = true;
                                                            validCount++;
                                                        }
                                                    }

                                                    if (validCount == 0)
                                                    {
                                                        log.WriteLine(
                                                            item.Name + " / " +
                                                            viewDescription +
                                                            ": NO GROUND IN STRETCH [" +
                                                            start.ToString("F3", invariant) +
                                                            "]–[" +
                                                            end.ToString("F3", invariant) +
                                                            "]");
                                                    }
                                                    else
                                                    {
                                                        int index = 0;
                                                        while (index < elevations.Count)
                                                        {
                                                            if (elevations[index].HasValue)
                                                            {
                                                                index++;
                                                                continue;
                                                            }

                                                            int firstMissing = index;
                                                            while (index < elevations.Count &&
                                                                !elevations[index].HasValue)
                                                                index++;

                                                            int before = firstMissing - 1;
                                                            int after = index;
                                                            bool hasBefore = before >= 0;
                                                            bool hasAfter = after < elevations.Count;
                                                            double gapStartStation =
                                                                hasBefore
                                                                    ? traceStations[before]
                                                                    : traceStations[firstMissing];
                                                            double gapEndStation =
                                                                hasAfter
                                                                    ? traceStations[after]
                                                                    : traceStations[index - 1];
                                                            double fromElevation =
                                                                hasBefore
                                                                    ? elevations[before].Value
                                                                    : elevations[after].Value;
                                                            double toElevation =
                                                                hasAfter
                                                                    ? elevations[after].Value
                                                                    : elevations[before].Value;

                                                            for (int missing = firstMissing;
                                                                missing < index; missing++)
                                                            {
                                                                double fraction =
                                                                    hasBefore && hasAfter
                                                                        ? (traceStations[missing] -
                                                                           gapStartStation) /
                                                                          (gapEndStation -
                                                                           gapStartStation)
                                                                        : 0.0;
                                                                elevations[missing] =
                                                                    fromElevation +
                                                                    fraction *
                                                                    (toElevation -
                                                                     fromElevation);
                                                            }

                                                            double gapLength =
                                                                gapEndStation -
                                                                gapStartStation;
                                                            surfaceGapIntervals.Add((
                                                                gapStartStation,
                                                                gapEndStation,
                                                                zone.Type));
                                                            log.WriteLine(
                                                                item.Name + " / " +
                                                                viewDescription +
                                                                ": SURFACE GAP [" +
                                                                gapStartStation.ToString(
                                                                    "F3", invariant) +
                                                                "]–[" +
                                                                gapEndStation.ToString(
                                                                    "F3", invariant) +
                                                                "]");
                                                            log.WriteLine(
                                                                item.Name + " / " +
                                                                viewDescription +
                                                                ": BRIDGED GAP [" +
                                                                gapStartStation.ToString(
                                                                    "F3", invariant) +
                                                                "]–[" +
                                                                gapEndStation.ToString(
                                                                    "F3", invariant) +
                                                                "] | length [" +
                                                                gapLength.ToString(
                                                                    "F3", invariant) +
                                                                "] | elev [" +
                                                                fromElevation.ToString(
                                                                    "F3", invariant) +
                                                                "] → [" +
                                                                toElevation.ToString(
                                                                    "F3", invariant) +
                                                                "]" +
                                                                (gapLength > 25.0
                                                                    ? " | LONG BRIDGE"
                                                                    : ""));
                                                        }

                                                        List<Point2d> tracePoints =
                                                            new List<Point2d>();
                                                        bool conversionFailed = false;
                                                        for (int i = 0;
                                                            i < traceStations.Count; i++)
                                                        {
                                                            double station =
                                                                traceStations[i];
                                                            double elevation =
                                                                elevations[i].Value;
                                                            double x = 0;
                                                            double y = 0;
                                                            bool converted = false;

                                                            try
                                                            {
                                                                converted =
                                                                    view.FindXYAtStationAndElevation(
                                                                        station, elevation,
                                                                        ref x, ref y) &&
                                                                    !double.IsNaN(x) &&
                                                                    !double.IsInfinity(x) &&
                                                                    !double.IsNaN(y) &&
                                                                    !double.IsInfinity(y);
                                                            }
                                                            catch (Exception)
                                                            {
                                                                converted = false;
                                                            }

                                                            if (!converted &&
                                                                !groundWasValid[i])
                                                            {
                                                                double clamped =
                                                                    Math.Max(
                                                                        view.ElevationMin,
                                                                        Math.Min(
                                                                            view.ElevationMax,
                                                                            elevation));
                                                                if (clamped != elevation)
                                                                {
                                                                    x = 0;
                                                                    y = 0;
                                                                    try
                                                                    {
                                                                        converted =
                                                                            view.FindXYAtStationAndElevation(
                                                                                station,
                                                                                clamped,
                                                                                ref x,
                                                                                ref y) &&
                                                                            !double.IsNaN(x) &&
                                                                            !double.IsInfinity(x) &&
                                                                            !double.IsNaN(y) &&
                                                                            !double.IsInfinity(y);
                                                                    }
                                                                    catch (Exception)
                                                                    {
                                                                        converted = false;
                                                                    }
                                                                }
                                                            }

                                                            if (!converted)
                                                            {
                                                                log.WriteLine(
                                                                    item.Name + " / " +
                                                                    viewDescription +
                                                                    ": FindXY failed at [" +
                                                                    station.ToString(
                                                                        "F3", invariant) +
                                                                    "]; stretch not drawn.");
                                                                conversionFailed = true;
                                                                break;
                                                            }

                                                            tracePoints.Add(
                                                                new Point2d(x, y));
                                                        }

                                                        if (!conversionFailed &&
                                                            tracePoints.Count >= 2)
                                                        {
                                                            Polyline trace = new Polyline();
                                                            for (int i = 0;
                                                                i < tracePoints.Count; i++)
                                                                trace.AddVertexAt(
                                                                    i, tracePoints[i],
                                                                    0, 0, 0);

                                                            trace.Layer =
                                                                zone.Type == "SIDEWALK"
                                                                    ? SidewalkTraceLayer
                                                                    : PavementTraceLayer;
                                                            trace.ConstantWidth = TraceWidth;
                                                            trace.ColorIndex = 256;
                                                            trace.Linetype = "ByLayer";
                                                            trace.LineWeight =
                                                                LineWeight.ByLayer;
                                                            trace.XData =
                                                                new ResultBuffer(
                                                                    new TypedValue(
                                                                        1001,
                                                                        "KH_SURFTRACE"),
                                                                    new TypedValue(
                                                                        1000,
                                                                        viewHandle),
                                                                    new TypedValue(
                                                                        1000,
                                                                        zone.Type),
                                                                    new TypedValue(
                                                                        1040,
                                                                        start),
                                                                    new TypedValue(
                                                                        1040,
                                                                        end));

                                                            modelSpace.AppendEntity(trace);
                                                            tr.AddNewlyCreatedDBObject(
                                                                trace, true);
                                                            createdTraces.Add(trace.ObjectId);
                                                            drawn++;
                                                            stretchPieces++;
                                                        }
                                                    }
                                                }
                                                catch (Exception exception)
                                                {
                                                    log.WriteLine(
                                                        item.Name + " / " +
                                                        viewDescription +
                                                        " / stretch " +
                                                        zone.Start.ToString(
                                                            "F3",
                                                            invariant) +
                                                        "-" +
                                                        zone.End.ToString(
                                                            "F3",
                                                            invariant) +
                                                        ": " + exception);
                                                }

                                                log.WriteLine(
                                                    item.Name + " / " +
                                                    viewDescription +
                                                    " / stretch " +
                                                    zone.Start.ToString(
                                                        "F3", invariant) +
                                                    "–" +
                                                    zone.End.ToString(
                                                        "F3", invariant) +
                                                    ": " + stretchPieces +
                                                    " polyline pieces drawn.");
                                            }

                                            tr.Commit();
                                        }

                                        if (createdTraces.Count > 0)
                                        {
                                            try
                                            {
                                                using (Transaction orderTr =
                                                    db.TransactionManager
                                                        .StartTransaction())
                                                {
                                                    BlockTable orderBlocks =
                                                        (BlockTable)orderTr.GetObject(
                                                            db.BlockTableId,
                                                            OpenMode.ForRead);
                                                    BlockTableRecord orderModelSpace =
                                                        (BlockTableRecord)orderTr.GetObject(
                                                            orderBlocks[
                                                                BlockTableRecord.ModelSpace],
                                                            OpenMode.ForRead);
                                                    DrawOrderTable drawOrder =
                                                        (DrawOrderTable)orderTr.GetObject(
                                                            orderModelSpace.DrawOrderTableId,
                                                            OpenMode.ForWrite);
                                                    drawOrder.MoveToTop(createdTraces);
                                                    orderTr.Commit();
                                                }

                                                log.WriteLine(
                                                    item.Name + " / " +
                                                    viewDescription + ": " +
                                                    createdTraces.Count +
                                                    " polylines moved to the front.");
                                            }
                                            catch (Exception orderException)
                                            {
                                                log.WriteLine(
                                                    item.Name + " / " +
                                                    viewDescription +
                                                    ": 0 polylines moved to the front; " +
                                                    "MoveToTop failed: " +
                                                    orderException);
                                            }
                                        }
                                        else
                                        {
                                            log.WriteLine(
                                                item.Name + " / " +
                                                viewDescription +
                                                ": 0 polylines moved to the front.");
                                        }

                                        report.AppendLine(
                                            viewDescription + ": " +
                                            drawn +
                                            " polylines drawn.");
                                        log.WriteLine(
                                            item.Name + " / " +
                                            viewDescription + ": " +
                                            drawn +
                                            " polylines drawn.");
                                    }
                                    catch (Exception exception)
                                    {
                                        log.WriteLine(
                                            item.Name + " / " +
                                            viewDescription + ": " +
                                            exception);
                                        log.WriteLine(
                                            item.Name + " / " +
                                            viewDescription +
                                            ": 0 polylines moved to the front.");
                                        report.AppendLine(
                                            viewDescription +
                                            ": ERROR; no changes committed. " +
                                            exception.Message);
                                    }
                                }

                                double allSurfaceGaps = 0;
                                foreach (string gapType in
                                    new[] { "PAVEMENT", "SIDEWALK" })
                                {
                                    List<(double Start, double End)> typeGaps =
                                        new List<(double Start, double End)>();
                                    foreach ((double Start, double End, string Type)
                                        gap in surfaceGapIntervals)
                                        if (gap.Type == gapType)
                                            typeGaps.Add((gap.Start, gap.End));

                                    typeGaps.Sort((a, b) =>
                                        a.Start.CompareTo(b.Start));
                                    double typeLength = 0;
                                    double unionStart = 0;
                                    double unionEnd = 0;
                                    bool hasUnion = false;

                                    foreach ((double Start, double End) gap
                                        in typeGaps)
                                    {
                                        if (!hasUnion)
                                        {
                                            unionStart = gap.Start;
                                            unionEnd = gap.End;
                                            hasUnion = true;
                                        }
                                        else if (gap.Start <= unionEnd + 1e-8)
                                        {
                                            unionEnd = Math.Max(
                                                unionEnd, gap.End);
                                        }
                                        else
                                        {
                                            typeLength += unionEnd - unionStart;
                                            unionStart = gap.Start;
                                            unionEnd = gap.End;
                                        }
                                    }

                                    if (hasUnion)
                                        typeLength += unionEnd - unionStart;

                                    allSurfaceGaps += typeLength;
                                    string gapTotalLine =
                                        item.Name + ": surface gaps inside " +
                                        gapType + " stretches: " +
                                        typeLength.ToString(
                                            "F3", invariant) + " ft.";
                                    log.WriteLine(gapTotalLine);
                                    report.AppendLine(gapTotalLine);
                                }

                                log.WriteLine(
                                    item.Name +
                                    ": total surface gaps inside PAVEMENT and SIDEWALK stretches: " +
                                    allSurfaceGaps.ToString(
                                        "F3", invariant) + " ft.");
                            }
                            catch (Exception exception)
                            {
                                log.WriteLine(
                                    item.Name + ": " + exception);
                                report.AppendLine(
                                    item.Name + ": ERROR; " +
                                    exception.Message);
                            }
                        }

                        string projectCsv = SurfTraceWriteProjectQuantities(
                            quantitiesFolder, projectRows, log);
                        report.AppendLine(
                            "Project quantities: " + projectCsv);

                        report.AppendLine();
                        report.AppendLine(
                            "WHOLE RUN (linear ft): GRASS " +
                            runGrass.ToString("F3", invariant) +
                            "; SIDEWALK " +
                            runSidewalk.ToString("F3", invariant) +
                            "; PAVEMENT " +
                            runPavement.ToString("F3", invariant));
                        report.AppendLine("Log: " + logPath);
                        return report.ToString();
                    }
                    finally
                    {
                        foreach ((Curve Geometry, string Type, string Xref) source
                            in sourceCurves)
                            source.Geometry.Dispose();
                        foreach ((Curve Geometry, string Type, string Xref) linework
                            in sidewalkLines)
                            linework.Geometry.Dispose();
                        foreach (SurfTraceHatch hatch in sidewalkHatches)
                            foreach (Polyline boundary in hatch.Loops)
                                boundary.Dispose();
                        drawingPlane.Dispose();
                    }
                }
            }

            // ======================= RUN =======================
            // (Run prints the returned report on the command line)
            return SurfTraceRun();
        }
    }

    // ======================= HELPER CLASSES (from the script) =======================
    internal sealed class SurfTraceHatch
    {
        public string Handle;
        public string Xref;
        public int LoopCount;
        public List<Polyline> Loops = new List<Polyline>();
        public List<Polyline> OuterLoops = new List<Polyline>();
        public List<Polyline> IslandLoops = new List<Polyline>();
    }

    internal sealed class SurfTraceProjectRow
    {
        public string Source;
        public string Name;
        public double Total;
        public double Pavement;
        public double Sidewalk;
        public double Driveway;
        public double Grass;
    }

    internal sealed class SurfTracePipeRun
    {
        public Curve Geometry;
        public string Handle;
    }

    internal sealed class SurfTracePlanPick
    {
        public ObjectId Id;
        public Matrix3d Transform;
        public Point3d Start;
        public Point3d End;
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO EGSURFTRACE  (shown in the EGSURFTRACESETTINGS window)
    // =====================================================================
    public class EgSurfTraceSettings : KhaSettingsBase<EgSurfTraceSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "EGSURFTRACE";
        [JsonIgnore] public override string FileKey => "EgSurfTrace";
        [JsonIgnore] public override string WindowTitle => "EG Surface Trace Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 720;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "4. Folders and Logs" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = no questions: the Mode setting, Test Mode, all alignments, the default xrefs and priority xref, and in Plan mode all proposed pipe. Read mode still asks for the profile views."
                : null;

        // ---------- Source layers ----------
        [Category("1. Source Layers"), DisplayName("Pavement Source Prefix"), Description("Xref layers (name start) treated as pavement edges.")]
        public string PavementSourcePrefix { get; set; } = "V-EOP";

        [Category("1. Source Layers"), DisplayName("Sidewalk Source Prefix"), Description("Xref layers (name start) treated as sidewalk lines / hatches.")]
        public string SidewalkSourcePrefix { get; set; } = "V-SDWLK";

        [Category("1. Source Layers"), DisplayName("Proposed Gas Layer Prefix"), Description("Plan mode: proposed pipe layers (name start).")]
        public string ProposedGasLayerPrefix { get; set; } = "C-NGAS-PROP-FPU";

        [Category("1. Source Layers"), DisplayName("Default Xref Prefixes"), ListSetting(ItemName = "Xref Prefix"), Description("Xrefs selected by default at the xref prompt (name starts), comma separated.")]
        public string DefaultXrefPrefixes { get; set; } = "xSurvey,xExisting";

        [Category("1. Source Layers"), DisplayName("Priority Xref Prefix"), Description("Default priority xref where files overlap (name start).")]
        public string PriorityXrefPrefix { get; set; } = "xSurvey";

        // ---------- Traces ----------
        [Category("2. Traces"), DisplayName("Pavement Trace Layer"), Description("Layer for pavement traces in profile views. It must exist in the drawing.")]
        public string PavementTraceLayer { get; set; } = "C-PROF-PAVE";

        [Category("2. Traces"), DisplayName("Sidewalk Trace Layer"), Description("Layer for sidewalk traces in profile views. It must exist in the drawing.")]
        public string SidewalkTraceLayer { get; set; } = "V-SDWLK";

        [Category("2. Traces"), DisplayName("Manual Layer Suffix"), Description("Read mode also counts traces on <trace layer> + this.")]
        public string ManualLayerSuffix { get; set; } = "-MANUAL";

        double _traceWidth = 1.0;
        [Category("2. Traces"), DisplayName("Trace Width"), Description("Constant width of the drawn traces (drawing units).")]
        public double TraceWidth { get => _traceWidth; set => _traceWidth = Math.Max(0.0, value); }

        // ---------- Default answers ----------
        [Category("3. Default Answers"), DisplayName("Mode"), Description("Default answer at \"Choose mode\": Trace draws traces, Read measures existing traces, Plan classifies proposed pipe in plan.")]
        public EgSurfTraceMode DefaultMode { get; set; } = EgSurfTraceMode.Trace;

        [Category("3. Default Answers"), DisplayName("Test Mode"), Description("Trace mode: default answer to \"Test mode: process only the first alignment\". Checked = Yes.")]
        public bool DefaultTestMode { get; set; } = true;

        // ---------- Folders and logs ----------
        [Category("4. Folders and Logs"), DisplayName("References Folder Name"), FolderPath(NameOnly = true), Description("Project folder searched for above the drawing. Click Browse... to pick it; only the folder's name is stored.")]
        public string ReferencesFolderName { get; set; } = "References";

        [Category("4. Folders and Logs"), DisplayName("Quantities Folder Name"), FolderPath(NameOnly = true), Description("Subfolder of References that receives the CSVs. Click Browse... to pick it; only the folder's name is stored.")]
        public string QuantitiesFolderName { get; set; } = "Quantities";

        [Category("4. Folders and Logs"), DisplayName("Log File Name"), Description("Trace / Plan log, saved in the drawing's folder and overwritten each run.")]
        public string LogFileName { get; set; } = "SurfTrace_log.txt";

        [Category("4. Folders and Logs"), DisplayName("Read Log File Name"), Description("Read log, saved in the drawing's folder and overwritten each run.")]
        public string ReadLogFileName { get; set; } = "SurfTrace_Read_log.txt";

        // ---------- Help (EGSURFTRACE part - preset/export help is added by the menu) ----------
        const string Help =
            "EGSURFTRACE - Trace existing ground under pavement and sidewalk\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   EGSURFTRACE           - Run the command\r\n" +
            "   EGSURFTRACESETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Classifies the gas route as under pavement, sidewalk (driveways\r\n" +
            "   included) or grass from the V-EOP / V-SDWLK linework in the xrefs.\r\n" +
            "   Trace - draws traces in the profile views and exports CSVs.\r\n" +
            "   Read  - measures existing traces in selected profile views.\r\n" +
            "   Plan  - classifies proposed pipe in plan (no profile views).\r\n" +
            "   CSVs go to <References>\\Quantities.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Save the drawing and load the survey / existing xrefs.\r\n" +
            "   2. Choose mode (Enter = the Mode setting).\r\n" +
            "   3. Trace: Test mode? then select alignments (Enter = all).\r\n" +
            "      Read: select the profile views.\r\n" +
            "      Plan: pick pipe (Enter = all on C-NGAS-PROP-FPU*).\r\n" +
            "   4. Pick the xrefs (Enter = defaults) and the priority xref.\r\n" +
            "   5. Pick the References folder if it isn't found.\r\n" +
            "   6. Read the report on the command line. Esc cancels.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Trace mode needs the two trace layers to exist in the drawing.\r\n" +
            "   - Lengths assume drawing units are feet.\r\n";
    }

    public enum EgSurfTraceMode
    {
        Trace = 0,
        Read = 1,
        Plan = 2
    }
}
