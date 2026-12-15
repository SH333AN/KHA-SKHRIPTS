// AUTODIMENSION - Dimension from a picked point to the nearest labeled line in an xref
// C# (AutoCAD .NET) conversion of the "EOP Dimension" KHA script (EOPDIM, EOP Dimension_v8).
// Companion to AUTOLABEL / RWEOP. Pick where the dimension should start, then pick a second
// point past the line you want. The command finds the line crossed nearest to your second
// point among the layers in the Assign Labels table (Layer -> Label Text, same table as
// AUTOLABEL) and draws a dimension from your first point to that crossing, labeled with that
// layer's label text:  12' EOP,  25' C/L,  40' ROW.
//
// COMMANDS:
//   AUTODIMENSION          - run the command (layout tab or model space)
//   AUTODIMENSIONSETTINGS  - open the settings window (Setting | Value | Description)
//
//   Ask For Preset checked = the command line first asks for a saved preset name to run with
//   (Enter = Skip, use the current settings; ? = list presets). The preset is used for that run only.
//   Prompt User has no effect: there are no questions to ask (the old [Eop/Cl/Row/Nearest]
//   line-type prompt was removed - it always dimensions to the nearest labeled line).
//
// This one file holds the AUTODIMENSION command, the AUTODIMENSIONSETTINGS command and the
// options unique to AUTODIMENSION (AutoDimensionSettings class at the bottom). The settings
// window, presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\AutoDimensionSettings.json
//
// HOW TO USE:
//   1. Run from a layout tab (paper space) or from model space - both work.
//      In paper space the pick line must be inside the viewport that shows the road.
//   2. Pick the start point (e.g. the gas line / point you are measuring from).
//   3. Pick a second point just PAST the line you want to measure to. The dimension goes to the
//      labeled line crossed NEAREST TO YOUR SECOND POINT (the last crossing on the pick line).
//      Layers not in the Assign Labels table are ignored (the pick passes through them).
//   4. Repeat for the next dimension. Press Enter (or Esc) when finished.
//
// DIMENSION LINE POSITION:
//   Pick Dim Location = false : the dimension line is offset Dim Offset to the LEFT of your pick
//                               direction (negative Dim Offset = to the right; 0 = on the pick line).
//   Pick Dim Location = true  : after the two picks you click where the dimension line goes
//                               (Enter = use Dim Offset).
//
// DIMENSION DIRECTION (Perpendicular To Line):
//   false : the dimension runs ALONG the line you picked (start point to where the pick line crosses).
//   true  : the pick line is only used to choose WHICH line is hit. The dimension runs from the start
//           point PERPENDICULAR to that line (to the foot of the perpendicular from the start point,
//           measured against the line's direction at the crossing). On a curved line this is the
//           perpendicular to the tangent at the crossing.
//
// TEXT BEHAVIOR (Detach Text):
//   false : the dimension text follows the dimension line when you grip-edit it (current dim style behavior).
//   true  : the text is detached - dragging the text grip moves the text only, with no leader, so you do
//           not have to pick "Move Text Only" from the grip menu each time. (Sets DIMTMOVE = 2 on each
//           new dimension; other dimensions and the dim style are not changed.)
//
// AUTODETECT (Autodetect, default on):
//   Decided on each pick from the FIRST click. Snapped to an object (any object snap - Endpoint, Nearest,
//   Perpendicular... - to anything in the drawing or an xref): the dimension starts at that point.
//   Not snapped: it measures between two lines, exactly as Measure Two Lines = true. A typed coordinate
//   counts as not snapped. While Autodetect is on, the Measure Two Lines setting is not used.
//
// MEASURE TWO LINES (Measure Two Lines):
//   false : the dimension starts at the point you clicked.
//   true  : the dimension starts where the pick line crosses the FIRST labeled line and ends at the
//           labeled line crossed nearest to your second point - i.e. it measures from one line to
//           another. If the pick line crosses only one labeled line, nothing is placed.
//
// COMPLIANCE NOTES:
//   - Each Layer Labels row names the drawing its layer is read from: Current Drawing (linework drawn
//     in this drawing, also inside blocks) or one of the Xref Prefixes (loaded xrefs whose filename
//     starts with it, including nested blocks).
//   - MPolygon and proxy boundaries on table layers are read through Entity.Explode (same method as AUTOLABEL).
//   - In paper space the dimension measures model-space distance (DIMLFAC = 1 / viewport scale).

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using DbObject = Autodesk.AutoCAD.DatabaseServices.DBObject;

[assembly: CommandClass(typeof(KHARibbon.AutoDimensionCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (AUTODIMENSION)
    // =====================================================================
    public class AutoDimensionCommand
    {
        // Opens the universal settings window with the AUTODIMENSION options
        [CommandMethod("AUTODIMENSIONSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<AutoDimensionSettings>();

        [CommandMethod("AUTODIMENSION", CommandFlags.Modal)]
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
                result = "AUTODIMENSION error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with AUTODIMENSIONSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            AutoDimensionSettings S = AutoDimensionSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "AUTODIMENSION cancelled.";
            // Assign Labels table: lines on Layer, in Drawing (Current Drawing or an xref prefix), are
            // dimensioned to and get Text after the measurement ("" = number only). First matching row wins.
            var rules = AutoDimensionSettings.ParseLayerLabels(S.LayerLabels);
            string UnitSuffix   = S.UnitSuffix ?? "";   // added right after the number, e.g. 12'
            int    Precision    = S.Precision;          // decimal places (0 = whole numbers)
            const string CurrentDrawing = AutoDimensionSettings.CurrentDrawing;
            string DimLayer     = S.DimLayer ?? "";     // "" = current layer; otherwise the layer must already exist
            bool   AlignedDims  = S.AlignedDims;        // true = aligned dimension; false = rotated (linear) at the pick angle
            bool   ExtLines     = S.ExtLines;           // show extension lines
            double DimOffset    = S.DimOffset;          // dimension line offset from the pick line (paper units)
            bool   PerpendicularToLine = S.PerpendicularToLine;
            bool   DetachText      = S.DetachText;
            bool   MeasureTwoLinesSetting = S.MeasureTwoLines;
            bool   AutoDetect      = S.AutoDetect;      // true = snapped first click -> from that point; not snapped -> Measure Two Lines
            bool   PickDimLocation = S.PickDimLocation;
            string UnlayeredPolygonLabel = (S.UnlayeredPolygonLabel ?? "").Trim();   // blank = off
            // -----------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            // Paper space when on a layout and not inside a viewport; otherwise work directly in model space.
            bool paper = !db.TileMode && Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) == 1;

            if (rules.Count == 0)
                return "AUTODIMENSION: the Assign Labels table is empty. Add layers (and their label text) in AUTODIMENSIONSETTINGS.";
            string targetNames = string.Join(", ", rules.ConvertAll(r => r.Layer + " (" + r.Drawing + ")"));

            var wcsCurves = new List<Tuple<Curve, string>>();
            int placed = 0, missed = 0;
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);   // dimensions per label text
            string note = "";

            using (doc.LockDocument())
            {
                try
                {
                    Func<Point3d, Point3d> Flat = p => new Point3d(p.X, p.Y, 0);
                    Func<string, string, bool> OnLayer = (lay, want) =>
                        lay.Equals(want, StringComparison.OrdinalIgnoreCase) ||
                        lay.EndsWith("|" + want, StringComparison.OrdinalIgnoreCase);

                    // label text of a layer in a drawing (Assign Labels table, first matching row), or null.
                    // drawing = CurrentDrawing for linework drawn in this drawing, else the xref prefix it came from.
                    Func<string, string, string> KeyOf = (lay, drawing) =>
                    {
                        foreach (var r in rules)
                            if (r.Drawing.Equals(drawing, StringComparison.OrdinalIgnoreCase) && OnLayer(lay, r.Layer)) return r.Text;
                        return null;
                    };

                    // ======================= 1. COLLECT TARGET LINEWORK =======================
                    // Each row says which drawing its layer is read from: Current Drawing (linework drawn in
                    // this drawing, also inside blocks) or an xref prefix (loaded xrefs whose filename starts
                    // with it, including nested blocks/xrefs).
                    int xrefs = 0, polygonSources = 0;
                    bool readOwn = rules.Exists(r => r.Drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase));
                    var usedPrefixes = new List<string>();
                    foreach (var r in rules)
                        if (!r.Drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase) &&
                            !usedPrefixes.Exists(p => p.Equals(r.Drawing, StringComparison.OrdinalIgnoreCase)))
                            usedPrefixes.Add(r.Drawing);
                    var foundPrefixes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        Action<Hatch, Matrix3d, string, List<Tuple<Curve, string>>> ReadHatch = (h, xf, key, curves) =>
                        {
                            for (int i = 0; i < h.NumberOfLoops; i++)
                            {
                                Polyline boundary = new Polyline();
                                bool retained = false;
                                try
                                {
                                    var lp = h.GetLoopAt(i);
                                    boundary.Normal = h.Normal;
                                    boundary.Elevation = h.Elevation;
                                    if (lp.IsPolyline)
                                    {
                                        foreach (BulgeVertex bv in lp.Polyline)
                                            boundary.AddVertexAt(boundary.NumberOfVertices, bv.Vertex, bv.Bulge, 0, 0);
                                    }
                                    else
                                    {
                                        foreach (Curve2d c2 in lp.Curves)
                                            foreach (Point2d q in c2.GetSamplePoints(8))
                                                boundary.AddVertexAt(boundary.NumberOfVertices, q, 0, 0, 0);
                                    }
                                    if (boundary.NumberOfVertices < 2) continue;
                                    boundary.Closed = true;
                                    boundary.TransformBy(xf);
                                    curves.Add(Tuple.Create((Curve)boundary, key));
                                    retained = true;
                                }
                                catch { }
                                finally { if (!retained) boundary.Dispose(); }
                            }
                        };

                        Action<DbObject, Matrix3d, string, int, List<Tuple<Curve, string>>> ReadExplodedPart = null;
                        ReadExplodedPart = (part, xf, key, depth, curves) =>
                        {
                            bool retained = false;
                            try
                            {
                                Curve curve = part as Curve;
                                if (curve != null)
                                {
                                    curve.TransformBy(xf);
                                    curves.Add(Tuple.Create(curve, key));
                                    retained = true;
                                }
                                else if (part is Hatch)
                                {
                                    ReadHatch((Hatch)part, xf, key, curves);
                                }
                                else if (depth < 4)
                                {
                                    var child = part as DbEntity;
                                    if (child != null)
                                    {
                                        var more = new DBObjectCollection();
                                        try { child.Explode(more); } catch { }
                                        foreach (DbObject item in more)
                                            ReadExplodedPart(item, xf, key, depth + 1, curves);
                                    }
                                }
                            }
                            catch { }
                            finally { if (!retained) part.Dispose(); }
                        };

                        // drawing = CurrentDrawing while in this drawing; the matching xref prefix once inside an xref
                        Action<BlockTableRecord, Matrix3d, string, HashSet<ObjectId>, string> ScanBlock = null;
                        ScanBlock = (record, xf, inheritedLayer, active, drawing) =>
                        {
                            if (!active.Add(record.ObjectId)) return;
                            try
                            {
                                foreach (ObjectId eid in record)
                                {
                                    var ent = tr.GetObject(eid, OpenMode.ForRead) as DbEntity;
                                    if (ent == null) continue;
                                    string layer = ent.Layer.Equals("0", StringComparison.OrdinalIgnoreCase)
                                        ? inheritedLayer : ent.Layer;
                                    BlockReference nested = ent as BlockReference;
                                    if (nested != null)
                                    {
                                        var childRecord = (BlockTableRecord)tr.GetObject(nested.BlockTableRecord, OpenMode.ForRead);
                                        if (childRecord.IsFromExternalReference && childRecord.IsUnloaded) continue;
                                        string childDrawing = drawing;
                                        if (childRecord.IsFromExternalReference && drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase))
                                        {
                                            // an xref of this drawing: read it only if a row uses its prefix (longest match wins)
                                            string fname = System.IO.Path.GetFileName(childRecord.PathName ?? "");
                                            string match = null;
                                            foreach (string p in usedPrefixes)
                                                if (fname.StartsWith(p, StringComparison.OrdinalIgnoreCase) && (match == null || p.Length > match.Length))
                                                    match = p;
                                            if (match == null) continue;
                                            xrefs++;
                                            foundPrefixes.Add(match);
                                            childDrawing = match;
                                        }
                                        ScanBlock(childRecord, xf * nested.BlockTransform, layer, active, childDrawing);
                                        continue;
                                    }

                                    // this drawing's own linework is read only if a row uses Current Drawing
                                    if (!readOwn && drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase)) continue;
                                    string key = KeyOf(layer, drawing);

                                    if (ent is Hatch) continue;

                                    if (ent is Curve)
                                    {
                                        if (key == null) continue;
                                        try
                                        {
                                            Curve copy = ent.GetTransformedCopy(xf) as Curve;
                                            if (copy != null) wcsCurves.Add(Tuple.Create(copy, key));
                                        }
                                        catch { }
                                        continue;
                                    }

                                    // MPolygon / proxy / other non-curve objects
                                    if (key == null && UnlayeredPolygonLabel.Length == 0) continue;
                                    var parts = new DBObjectCollection();
                                    try { ent.Explode(parts); } catch { }
                                    var found = new List<Tuple<Curve, string>>();
                                    string boundaryKey = key ?? UnlayeredPolygonLabel;
                                    foreach (DbObject part in parts)
                                        ReadExplodedPart(part, xf, boundaryKey, 0, found);

                                    bool hasClosedBoundary = false;
                                    foreach (var item in found)
                                    {
                                        Polyline pl = item.Item1 as Polyline;
                                        if ((pl != null && pl.Closed) || item.Item1 is Circle) { hasClosedBoundary = true; break; }
                                    }
                                    if (found.Count > 0 && (key != null || hasClosedBoundary))
                                    {
                                        wcsCurves.AddRange(found);
                                        polygonSources++;
                                    }
                                    else foreach (var item in found) item.Item1.Dispose();
                                }
                            }
                            finally { active.Remove(record.ObjectId); }
                        };

                        // Model space of this drawing: its own linework, blocks, and the xrefs the rows use
                        var ms = (BlockTableRecord)tr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                        ScanBlock(ms, Matrix3d.Identity, "0", new HashSet<ObjectId>(), CurrentDrawing);
                        tr.Commit();
                    }

                    var missing = usedPrefixes.FindAll(p => !foundPrefixes.Contains(p));
                    string missingText = missing.Count == 0 ? ""
                        : " No loaded xref with a filename starting " + string.Join(" / ", missing.ConvertAll(p => "\"" + p + "\"")) + ".";
                    if (wcsCurves.Count == 0)
                        return "No linework found on the Assign Labels layers (" + targetNames + ")." + missingText;
                    note += missingText;
                    if (polygonSources > 0) note += " Polygon/proxy boundary sources read: " + polygonSources + ".";
                    if (presetUsed.Length > 0) note += " Preset \"" + presetUsed + "\".";

                    // ======================= 2. PICK AND DIMENSION =======================
                    var xyPlane = new Plane(Point3d.Origin, Vector3d.ZAxis);

                    while (true)
                    {
                        var ucs = ed.CurrentUserCoordinateSystem;

                        // --- 1st pick: start point (Enter or Esc = finish, keeps dims already placed) ---
                        var o1 = new PromptPointOptions("\nPick dimension start point <done>: ");
                        o1.AllowNone = true;

                        // Autodetect: watch the cursor during the first pick to see whether an object snap
                        // was active at the moment of the click (any snap, to any object).
                        bool lastSnapped = false;
                        Point3d lastPoint = Point3d.Origin;
                        PointMonitorEventHandler watch = (monSender, mon) =>
                        {
                            lastSnapped = (mon.Context.History & PointHistoryBits.ObjectSnapped) != 0;
                            lastPoint = mon.Context.ComputedPoint;
                        };
                        if (AutoDetect) ed.PointMonitor += watch;
                        PromptPointResult r1;
                        try { r1 = ed.GetPoint(o1); }
                        finally { if (AutoDetect) ed.PointMonitor -= watch; }
                        if (r1.Status != PromptStatus.OK) break;

                        // Snapped = the last cursor position was object-snapped AND it is the point that was picked
                        // (a typed coordinate does not count). ComputedPoint is WCS; r1.Value is UCS.
                        bool snapped = false;
                        if (AutoDetect && lastSnapped)
                        {
                            Point3d pickedWcs = r1.Value.TransformBy(ucs);
                            double tol = 1e-6 * Math.Max(1.0, Math.Abs(pickedWcs.X) + Math.Abs(pickedWcs.Y));
                            snapped = pickedWcs.DistanceTo(lastPoint) <= tol || r1.Value.DistanceTo(lastPoint) <= tol;
                        }
                        // This pick: Autodetect decides, otherwise the Measure Two Lines setting
                        bool MeasureTwoLines = AutoDetect ? !snapped : MeasureTwoLinesSetting;

                        var o2 = new PromptPointOptions("\nPick a point past the line to dimension to" +
                            (AutoDetect ? (snapped ? " (from the snapped point)" : " (not snapped: from the first line crossed)") : "") + ": ");
                        o2.UseBasePoint = true; o2.BasePoint = r1.Value; o2.UseDashedLine = true;
                        var r2 = ed.GetPoint(o2);
                        if (r2.Status != PromptStatus.OK) break;

                        Point3d p1 = Flat(r1.Value.TransformBy(ucs));
                        Point3d p2 = Flat(r2.Value.TransformBy(ucs));
                        if (p1.DistanceTo(p2) < 1e-8) continue;

                        using (var tr = db.TransactionManager.StartTransaction())
                        {
                            // --- paper space: find the viewport under the start point and its transforms ---
                            Matrix3d ms2ps = Matrix3d.Identity, ps2ms = Matrix3d.Identity;
                            double vpScale = 1.0;
                            if (paper)
                            {
                                Viewport vp = null;
                                var space = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead);
                                foreach (ObjectId id in space)
                                {
                                    var v = tr.GetObject(id, OpenMode.ForRead) as Viewport;
                                    if (v == null || v.Number == 1 || !v.On) continue;
                                    if (Math.Abs(p1.X - v.CenterPoint.X) <= v.Width / 2 &&
                                        Math.Abs(p1.Y - v.CenterPoint.Y) <= v.Height / 2)
                                        vp = v;
                                }
                                if (vp == null)
                                {
                                    ed.WriteMessage("\nNo active viewport under the start point - skipped.");
                                    tr.Commit();
                                    continue;
                                }
                                Matrix3d dcs2wcs =
                                    Matrix3d.Rotation(-vp.TwistAngle, vp.ViewDirection, vp.ViewTarget) *
                                    Matrix3d.Displacement(vp.ViewTarget - Point3d.Origin) *
                                    Matrix3d.PlaneToWorld(vp.ViewDirection);
                                Matrix3d dcs2ps =
                                    Matrix3d.Scaling(vp.CustomScale, new Point3d(vp.CenterPoint.X, vp.CenterPoint.Y, 0)) *
                                    Matrix3d.Displacement(new Vector3d(vp.CenterPoint.X - vp.ViewCenter.X,
                                                                       vp.CenterPoint.Y - vp.ViewCenter.Y, 0));
                                ms2ps = dcs2ps * dcs2wcs.Inverse();
                                ps2ms = ms2ps.Inverse();
                                vpScale = vp.CustomScale;
                            }

                            Point3d ms1 = Flat(p1.TransformBy(ps2ms));
                            Point3d ms2 = Flat(p2.TransformBy(ps2ms));
                            var u = (ms2 - ms1).GetNormal();

                            // --- nearest target crossing along the pick line ---
                            double best = double.MaxValue;
                            Point3d hit = Point3d.Origin;
                            string hitKey = null;
                            Curve hitCurve = null;
                            double firstAlong = 0.0;
                            Point3d firstHit = ms1;
                            bool twoLinesOk = true;
                            using (var cut = new Line(ms1, ms2))
                            {
                                // --- measure two lines: the first labeled line crossed becomes the start point ---
                                if (MeasureTwoLines)
                                {
                                    twoLinesOk = false;
                                    double firstBest = double.MaxValue;
                                    foreach (var t in wcsCurves)
                                    {
                                        var pc0 = new Point3dCollection();
                                        try { cut.IntersectWith(t.Item1, Intersect.OnBothOperands, xyPlane, pc0, IntPtr.Zero, IntPtr.Zero); }
                                        catch { continue; }
                                        foreach (Point3d p in pc0)
                                        {
                                            var f0 = Flat(p);
                                            double al = (f0 - ms1).DotProduct(u);
                                            if (al > 1e-6 && al < firstBest) { firstBest = al; firstHit = f0; twoLinesOk = true; }
                                        }
                                    }
                                    if (twoLinesOk) firstAlong = firstBest;
                                }

                                double minAlong = MeasureTwoLines ? firstAlong + 1e-6 : 1e-6;
                                foreach (var t in wcsCurves)
                                {
                                    if (!twoLinesOk) break;
                                    var pc = new Point3dCollection();
                                    try { cut.IntersectWith(t.Item1, Intersect.OnBothOperands, xyPlane, pc, IntPtr.Zero, IntPtr.Zero); }
                                    catch { continue; }
                                    foreach (Point3d p in pc)
                                    {
                                        var f = Flat(p);
                                        double along = (f - ms1).DotProduct(u);
                                        // nearest = the crossing closest to the 2nd point (furthest along the pick line)
                                        bool better = along > minAlong && (best == double.MaxValue || along > best);
                                        if (better) { best = along; hit = f; hitKey = t.Item2; hitCurve = t.Item1; }
                                    }
                                }
                            }

                            if (MeasureTwoLines && best != double.MaxValue)
                            {
                                // start the dimension on the first line crossed
                                ms1 = firstHit;
                                best -= firstAlong;
                            }

                            if (best == double.MaxValue)
                            {
                                if (MeasureTwoLines)
                                    ed.WriteMessage("\nMeasure two lines: the pick line must cross a first line and then another " +
                                        "line on the Assign Labels layers - pick further past the lines.");
                                else
                                    ed.WriteMessage("\nThe pick line did not cross a line on the Assign Labels layers (" + targetNames +
                                        ") - pick past the line.");
                                missed++;
                                tr.Commit();
                                continue;
                            }

                            // --- perpendicular mode: move the end point to the foot of the perpendicular on the hit line ---
                            double measured = best;
                            if (PerpendicularToLine && hitCurve != null)
                            {
                                try
                                {
                                    Vector3d tan = hitCurve.GetFirstDerivative(hitCurve.GetClosestPointTo(hit, false));
                                    tan = new Vector3d(tan.X, tan.Y, 0);
                                    if (tan.Length > 1e-9)
                                    {
                                        tan = tan.GetNormal();
                                        Vector3d toStart = ms1 - hit;
                                        Point3d foot = Flat(hit + tan * toStart.DotProduct(tan));
                                        if (foot.DistanceTo(ms1) > 1e-6) { hit = foot; measured = foot.DistanceTo(ms1); }
                                    }
                                }
                                catch { }
                            }

                            // --- dimension points in the space we draw in ---
                            Point3d a = Flat(ms1.TransformBy(ms2ps));        // start (paper or model space)
                            Point3d b = Flat(hit.TransformBy(ms2ps));        // crossing on the labeled line
                            string labelText = hitKey ?? "";                 // the layer's label text ("" = number only)
                            string dimText = "<>" + UnitSuffix + (labelText.Length > 0 ? " " + labelText : "");

                            Vector3d dir = (b - a).GetNormal();
                            Vector3d left = new Vector3d(-dir.Y, dir.X, 0);
                            double off = DimOffset;
                            if (!paper) off *= (db.Dimscale > 0 ? db.Dimscale : 1.0);
                            Point3d dimLinePt = new Point3d((a.X + b.X) / 2, (a.Y + b.Y) / 2, 0) + left * off;

                            if (PickDimLocation)
                            {
                                var o3 = new PromptPointOptions("\nPick dimension line location <offset " + DimOffset + ">: ");
                                o3.AllowNone = true;
                                o3.UseBasePoint = true;
                                o3.BasePoint = new Point3d((r1.Value.X + r2.Value.X) / 2, (r1.Value.Y + r2.Value.Y) / 2, r1.Value.Z);
                                var r3 = ed.GetPoint(o3);
                                if (r3.Status == PromptStatus.Cancel) { tr.Commit(); break; }
                                if (r3.Status == PromptStatus.OK) dimLinePt = Flat(r3.Value.TransformBy(ucs));
                            }

                            Dimension d;
                            if (AlignedDims)
                                d = new AlignedDimension(a, b, dimLinePt, dimText, db.Dimstyle);
                            else
                                d = new RotatedDimension(Math.Atan2(b.Y - a.Y, b.X - a.X), a, b, dimLinePt, dimText, db.Dimstyle);
                            d.SetDatabaseDefaults();
                            d.DimensionText = dimText;
                            if (paper) d.Dimlfac = 1.0 / vpScale;              // measure model-space distance
                            d.Dimdec = Precision;
                            d.Dimse1 = !ExtLines;
                            d.Dimse2 = !ExtLines;
                            d.Dimtih = false;
                            d.Dimtoh = false;
                            if (DetachText) d.Dimtmove = 2;                     // 2 = text moves freely, no leader (1 would add a leader)

                            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                            if (DimLayer != "" && lt.Has(DimLayer)) d.Layer = DimLayer;

                            var cs = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
                            cs.AppendEntity(d);
                            tr.AddNewlyCreatedDBObject(d, true);
                            tr.Commit();

                            placed++;
                            string countKey = labelText.Length > 0 ? labelText : "(number only)";
                            counts[countKey] = counts.TryGetValue(countKey, out int cn) ? cn + 1 : 1;
                            ed.WriteMessage("\nDimension " + placed + ": " + Math.Round(measured, Precision) + UnitSuffix +
                                            (labelText.Length > 0 ? " " + labelText : "") + ".");
                        }
                        ed.UpdateScreen();
                    }

                    if (DimLayer != "" && placed > 0)
                    {
                        using (var tr = db.TransactionManager.StartTransaction())
                        {
                            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                            if (!lt.Has(DimLayer)) note += " Layer \"" + DimLayer + "\" not found - dimensions placed on current layer.";
                            tr.Commit();
                        }
                    }

                    ed.Regen();
                    var countParts = new List<string>();
                    foreach (var kv in counts) countParts.Add(kv.Value + " " + kv.Key);
                    return "AUTODIMENSION: " + placed + " dimension(s) placed" + (paper ? " in paper space" : " in model space") +
                           (countParts.Count > 0 ? " - " + string.Join(", ", countParts) : "") + "." +
                           (missed > 0 ? " " + missed + " pick(s) did not cross a target line." : "") + note;
                }
                finally
                {
                    foreach (var t in wcsCurves) { try { t.Item1.Dispose(); } catch { } }
                }
            }
        }
    }

    // Old Default Line Type setting (no longer used - kept so settings saved earlier still load)
    public enum AutoDimensionLineType
    {
        Nearest = 0,
        Eop = 1,
        Cl = 2,
        Row = 3
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO AUTODIMENSION  (shown in the AUTODIMENSIONSETTINGS window)
    // =====================================================================
    public class AutoDimensionSettings : KhaSettingsBase<AutoDimensionSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "AUTODIMENSION";
        [JsonIgnore] public override string FileKey => "AutoDimension";
        [JsonIgnore] public override string WindowTitle => "Auto Dimension Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 640;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "2. Dimension Text" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "No effect for AUTODIMENSION: there are no questions to ask - it always dimensions to the nearest line on the Assign Labels layers."
                : null;

        // ---------- Layers ----------
        // Drawing column value for linework drawn in this drawing (the other choices are the Xref Prefixes)
        public const string CurrentDrawing = "Current Drawing";

        // Which layers are dimensioned to, the text after the measurement, and which drawing the layer
        // is in. Stored as "LAYER=TEXT|DRAWING; ..." (TEXT may be blank = number only; DRAWING = Current
        // Drawing or an xref prefix). Edited as a three-column table (Assign Labels button). Rows saved
        // before the Drawing column existed read the xref (as AUTODIMENSION did then), so they get the
        // first Xref Prefix. Settings saved before this table existed are carried over from the old
        // R/W, C/L, EOP layer/text and Dim To settings (see Legacy below).
        string _layerLabels;
        [Category("1. Layers"), DisplayName("Layer Labels"),
         Description("Which layers are dimensioned to, the text after the measurement (blank = number only), and which drawing the layer is in (Current Drawing or one of the Xref Prefixes). Click Assign Labels to add, change or remove rows (as many as you need). Xref layer names (xref|layer) are handled automatically."),
         ListSetting(ItemName = "Layer", SecondColumn = "Label Text", ThirdColumn = "Drawing",
                     ThirdColumnFirstChoice = CurrentDrawing, ThirdColumnChoicesFrom = nameof(XrefPrefix),
                     ButtonText = "Assign Labels")]
        public string LayerLabels
        {
            get => WithDrawing(_layerLabels ?? LegacyLayerLabels());
            set => _layerLabels = value;
        }

        // Rows with no |DRAWING (saved before the Drawing column) get the first Xref Prefix
        string WithDrawing(string text)
        {
            string first = CurrentDrawing;
            foreach (string p in (XrefPrefix ?? "").Split(','))
                if (p.Trim().Length > 0) { first = p.Trim(); break; }
            var parts = new List<string>();
            foreach (string entry in (text ?? "").Split(';'))
            {
                string e = entry.Trim();
                if (e.Length == 0) continue;
                int eq = e.IndexOf('=');
                if (eq < 0) e += "=";                                  // layer only = number only
                if (e.IndexOf('|', e.IndexOf('=')) < 0) e += "|" + first;
                parts.Add(e);
            }
            return string.Join("; ", parts);
        }

        [Category("1. Layers"), DisplayName("Dim Layer"), Description("Blank = current layer; otherwise the layer must already exist.")]
        public string DimLayer { get; set; } = "";

        // Xref filename prefixes offered in the Drawing column of Layer Labels (comma separated)
        [Category("1. Layers"), DisplayName("Xref Prefixes"), Description("Xref filename prefixes that can be chosen in the Drawing column of Layer Labels, e.g. xExisting_, xProp_. Click Edit list... to add or remove prefixes."),
         ListSetting(ItemName = "Prefix")]
        public string XrefPrefix { get; set; } = "xExisting_";

        // Closed MPolygon/proxy boundaries on layers NOT in the table get this label (blank = ignored).
        // Replaces the old "Unlayered Polygons As EOP" checkbox (checked carries over as the EOP text).
        string _unlayeredLabel;
        [Category("1. Layers"), DisplayName("Unlayered Polygon Label"), Description("Label text for closed MPolygon/proxy boundaries on layers that are not in Layer Labels (e.g. EOP, the AUTOLABEL behavior). Blank = those boundaries are ignored.")]
        public string UnlayeredPolygonLabel
        {
            get => _unlayeredLabel ?? (UnlayeredPolygonsAsEop ? EopText : "");
            set => _unlayeredLabel = value;
        }

        // ---------- Dimension text ----------
        [Category("2. Dimension Text"), DisplayName("Unit Suffix"), Description("Added right after the number, e.g. ' for 12'. Blank = none.")]
        public string UnitSuffix { get; set; } = "";

        int _precision = 0;
        [Category("2. Dimension Text"), DisplayName("Precision"), Description("Decimal places shown (0 = whole numbers, e.g. 12'). 0 to 8.")]
        public int Precision { get => _precision; set => _precision = Math.Clamp(value, 0, 8); }

        // ---------- Dimension ----------
        [Category("4. Dimension"), DisplayName("Aligned Dims"), Description("True = aligned dimension; false = rotated (linear) at the pick angle.")]
        public bool AlignedDims { get; set; } = false;

        [Category("4. Dimension"), DisplayName("Extension Lines"), Description("Show extension lines.")]
        public bool ExtLines { get; set; } = true;

        [Category("4. Dimension"), DisplayName("Dim Offset"), Description("Dimension line offset to the LEFT of the pick direction, in paper units (model space uses Dim Offset x DIMSCALE). Negative = to the right; 0 = on the pick line.")]
        public double DimOffset { get; set; } = 0.10;

        [Category("4. Dimension"), DisplayName("Perpendicular To Line"), Description("False = dimension along the pick line. True = dimension runs perpendicular to the line that was hit (the tangent at the crossing on curves).")]
        public bool PerpendicularToLine { get; set; } = true;

        [Category("4. Dimension"), DisplayName("Detach Text"), Description("True = text moves on its own (grip drag = Move Text Only, sets DIMTMOVE = 2 on new dims). False = text moves with the dim line.")]
        public bool DetachText { get; set; } = true;

        // ---------- Behavior ----------
        [Category("5. Behavior"), DisplayName("Autodetect"), Description("True = decided on each pick: if the first click is snapped to an object (any object snap), the dimension starts at that point; if it is not snapped, it measures between two lines (as Measure Two Lines). False = use Measure Two Lines.")]
        public bool AutoDetect { get; set; } = true;

        [Category("5. Behavior"), DisplayName("Measure Two Lines"), Description("True = the dimension starts at the FIRST line the pick line crosses (instead of your start point) and ends at the target line.")]
        [EnabledWhen(nameof(AutoDetect), false)]
        public bool MeasureTwoLines { get; set; } = false;

        [Category("5. Behavior"), DisplayName("Pick Dim Location"), Description("True = click where the dimension line goes after each pick (Enter = use Dim Offset).")]
        public bool PickDimLocation { get; set; } = false;

        // ---------- Legacy (not shown) ----------
        // The settings before the Assign Labels table. Kept only so settings and presets saved
        // earlier still load: their values build the first Layer Labels table.
        public string RowLayer { get; set; } = "C-PROP-LINE";
        public string ClLayer { get; set; } = "CL";
        public string EopLayer { get; set; } = "V-ROAD-CURB";
        public string RowText { get; set; } = "ROW";
        public string ClText { get; set; } = "C/L";
        public string EopText { get; set; } = "EOP";
        public bool DimToRow { get; set; } = true;
        public bool DimToCl { get; set; } = true;
        public bool DimToEop { get; set; } = true;
        public bool UnlayeredPolygonsAsEop { get; set; } = true;
        public AutoDimensionLineType DefaultLineType { get; set; } = AutoDimensionLineType.Nearest;

        // First Layer Labels table from the old settings: the line types the old setup dimensioned
        // to in Nearest mode (Dim To on), or only the Default Line Type if it was fixed with no prompt.
        string LegacyLayerLabels()
        {
            bool row = DimToRow, cl = DimToCl, eop = DimToEop;
            if (!PromptUser && DefaultLineType != AutoDimensionLineType.Nearest)
            {
                row = DefaultLineType == AutoDimensionLineType.Row;
                cl  = DefaultLineType == AutoDimensionLineType.Cl;
                eop = DefaultLineType == AutoDimensionLineType.Eop;
            }
            if (!row && !cl && !eop) row = cl = eop = true;
            var parts = new List<string>();
            void Add(string layers, string text)
            {
                foreach (string l in (layers ?? "").Split(','))
                    if (l.Trim().Length > 0) parts.Add(l.Trim() + "=" + (text ?? "").Trim());
            }
            if (row) Add(RowLayer, RowText);
            if (cl)  Add(ClLayer, ClText);
            if (eop) Add(EopLayer, EopText);
            return string.Join("; ", parts);
        }

        // "LAYER=TEXT|DRAWING; ..." -> rows. TEXT may be blank (number only); rows with no layer are
        // skipped; no DRAWING = Current Drawing.
        public static List<(string Layer, string Text, string Drawing)> ParseLayerLabels(string text)
        {
            var rows = new List<(string Layer, string Text, string Drawing)>();
            foreach (string entry in (text ?? "").Split(';'))
            {
                string e = entry.Trim();
                if (e.Length == 0) continue;
                int eq = e.IndexOf('=');
                string layer = (eq < 0 ? e : e.Substring(0, eq)).Trim();
                string rest = eq < 0 ? "" : e.Substring(eq + 1);
                int bar = rest.LastIndexOf('|');
                string label = (bar < 0 ? rest : rest.Substring(0, bar)).Trim();
                string drawing = bar < 0 ? "" : rest.Substring(bar + 1).Trim();
                if (drawing.Length == 0) drawing = CurrentDrawing;
                if (layer.Length > 0) rows.Add((layer, label, drawing));
            }
            return rows;
        }

        // ---------- Help (AUTODIMENSION part - preset/export help is added by the menu) ----------
        const string Help =
            "AUTODIMENSION - Dimension from a picked point to the nearest labeled line\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   AUTODIMENSION           - Run the command\r\n" +
            "   AUTODIMENSIONSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "BEFORE YOU START:\r\n" +
            "   - For rows whose Drawing is an xref prefix, that xref must be attached\r\n" +
            "     and loaded in Model Space.\r\n" +
            "   - Works from a layout tab (paper space) or model space. In paper space the\r\n" +
            "     pick line must be inside the viewport that shows the road.\r\n" +
            "\r\n" +
            "LAYER LABELS (Assign Labels button):\r\n" +
            "   Each row is a layer to dimension to, the text added after the\r\n" +
            "   measurement, and the Drawing the layer is in: Current Drawing\r\n" +
            "   (linework drawn in this drawing) or one of the Xref Prefixes (e.g.\r\n" +
            "   xExisting_ = loaded xrefs whose filename starts with it).\r\n" +
            "   Example: C-PROP-LINE = ROW in xExisting_, V-ROAD-CURB = EOP in Current\r\n" +
            "   Drawing. Leave Label Text blank for the number only. Click Add (or type\r\n" +
            "   in the blank row) for more rows. Layers not in the table are ignored.\r\n" +
            "   Add or remove prefixes with Edit list... next to Xref Prefixes.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Type AUTODIMENSION and press Enter.\r\n" +
            "   2. Pick the start point (e.g. the gas line / point you are measuring from).\r\n" +
            "   3. Pick a second point just PAST the line you want to measure to. The\r\n" +
            "      dimension goes to the labeled line crossed nearest to that point.\r\n" +
            "   4. Repeat for the next dimension. Press Enter (or Esc) when finished.\r\n" +
            "\r\n" +
            "   The dimension is labeled with the line's label text:  12' EOP,  25' C/L.\r\n" +
            "   A summary of what was placed prints to the command line.\r\n" +
            "\r\n" +
            "OPTIONS:\r\n" +
            "   - Perpendicular To Line: the dimension is squared to the line that was hit.\r\n" +
            "   - Autodetect (on by default): snap the first click to an object to measure\r\n" +
            "     from that point; click without snapping to measure between two lines\r\n" +
            "     (from the first labeled line crossed). Measure Two Lines is then unused.\r\n" +
            "   - Measure Two Lines: measures from the first labeled line crossed to the\r\n" +
            "     labeled line nearest your second point.\r\n" +
            "   - Pick Dim Location: click where each dimension line goes.\r\n" +
            "   - Detach Text: dragging the text grip moves the text only.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - In paper space the dimension measures model-space distance.\r\n" +
            "   - Dim Layer must already exist; otherwise dims go on the current layer.\r\n" +
            "   - MPolygon and proxy boundaries on the table layers are read too. Fill in\r\n" +
            "     Unlayered Polygon Label (e.g. EOP) to also use closed boundaries on other\r\n" +
            "     layers.\r\n" +
            "   - Use UNDO if you don't like the result.\r\n";
    }
}
