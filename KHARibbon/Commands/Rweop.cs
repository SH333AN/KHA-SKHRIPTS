// RWEOP - AutoDimensioner: auto-dimension R/W, C/L and EOP in paper space
// C# (AutoCAD .NET) conversion of the "AutoDimensioner (RWEOP)" KHA script.
//
// COMMANDS:
//   RWEOP          - run the dimensioner (from a layout tab)
//   RWEOPSETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask Perpendicular / Aligned / Extension
//   Lines each run; unchecked = use the settings with no prompts.
//
//   Ask For Preset (in Prompt Defaults) checked = the command line first asks for a saved
//   preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//   The preset is used for that run only.
//
// This one file holds the RWEOP command, the RWEOPSETTINGS command and the options unique
// to RWEOP (RweopSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\RweopSettings.json
//
// WHAT IT DIMENSIONS:
//   - R/W  - overall right-of-way width (outermost RowLayer crossings).
//   - C/L  - chain from each R/W line to the centerline(s) on ClLayer.
//   - EOP  - edge-of-pavement widths. EOP lines on EopLayer are paired using the
//            pavement hatch on HatchLayer (MPolygon/proxy boundaries are exploded).
//
// HOW TO USE (SeparateLines = false):
//   1. Run from a layout tab (paper space).
//   2. Pick a point just OUTSIDE the first R/W line.
//   3. Pick a point OUTSIDE the opposite R/W line.
//   4-6. Pick R/W, C/L, EOP row locations (Enter = default placement).
//
// HOW TO USE (SeparateLines = true):
//   Draw a separate 2-point line for R/W, C/L and EOP (Enter at first point = skip).
//
// COMPLIANCE NOTES:
//   - MPolygon and proxy boundaries are read through Entity.Explode, including
//     entities inside nested xref blocks. A proxy that cannot be exploded cannot
//     supply boundaries.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using DbObject = Autodesk.AutoCAD.DatabaseServices.DBObject;

[assembly: CommandClass(typeof(KHARibbon.RweopCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (RWEOP)
    // =====================================================================
    public class RweopCommand
    {
        // Opens the universal settings window with the RWEOP options
        [CommandMethod("RWEOPSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<RweopSettings>();

        [CommandMethod("RWEOP", CommandFlags.Modal)]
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
                result = "RWEOP error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with RWEOPSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            RweopSettings S = RweopSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "RWEOP cancelled.";
            string RowLayer   = S.RowLayer;
            string ClLayer    = S.ClLayer;
            string EopLayer   = S.EopLayer;
            string HatchLayer = S.HatchLayer;
            string DimLayer   = S.DimLayer ?? "";
            string XrefPrefix = S.XrefPrefix ?? "";
            string UnitSuffix = S.UnitSuffix ?? "";
            int    Precision  = S.Precision;
            bool   PerpendicularDims = S.PerpendicularDims;
            bool   AlignedDims       = S.AlignedDims;
            bool   ExtLines          = S.ExtLines;
            bool   SeparateLines     = S.SeparateLines;
            bool   PromptUser        = S.PromptUser;
            // --------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (db.TileMode)
                return "Run RWEOP from a layout tab (paper space).";
            if (Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) != 1)
                ed.SwitchToPaperSpace();

            // ---- Optional settings prompts (Prompt User) ----
            if (PromptUser)
            {
                Func<string, bool, bool?> AskBool = (question, current) =>
                {
                    var ko = new PromptKeywordOptions("\n" + question + " [Yes/No] <" + (current ? "Yes" : "No") + ">: ");
                    ko.Keywords.Add("Yes");
                    ko.Keywords.Add("No");
                    ko.AllowNone = true;
                    var kr = ed.GetKeywords(ko);
                    if (kr.Status == PromptStatus.None) return current;
                    if (kr.Status != PromptStatus.OK) return null;
                    if (string.IsNullOrEmpty(kr.StringResult)) return current;
                    return kr.StringResult == "Yes";
                };
                bool? v;
                v = AskBool("Square dims PERPENDICULAR to the existing line? (No = in-line with pick line)", PerpendicularDims);
                if (v == null) return "RWEOP cancelled.";
                PerpendicularDims = v.Value;
                v = AskBool("Create ALIGNED dimensions? (No = rotated)", AlignedDims);
                if (v == null) return "RWEOP cancelled.";
                AlignedDims = v.Value;
                v = AskBool("Turn EXTENSION LINES on?", ExtLines);
                if (v == null) return "RWEOP cancelled.";
                ExtLines = v.Value;
            }
            else
            {
                ed.WriteMessage("\nPrompt User is off - running with current settings: " +
                    (PerpendicularDims ? "perpendicular" : "in-line") + ", " +
                    (AlignedDims ? "aligned" : "rotated") + ", extension lines " +
                    (ExtLines ? "on" : "off") + ".");
            }

            var wcsCurves = new List<Tuple<Curve, string>>();
            var hatchPolys = new List<List<List<Point2d>>>();

            using (doc.LockDocument())
            {
                try
                {
                    var ucs = ed.CurrentUserCoordinateSystem;
                    Point3d p1 = Point3d.Origin, p2 = Point3d.Origin;

                    if (!SeparateLines)
                    {
                        var r1 = ed.GetPoint(new PromptPointOptions("\nPick point just OUTSIDE the first R/W line: "));
                        if (r1.Status != PromptStatus.OK) return "RWEOP cancelled.";
                        var o2 = new PromptPointOptions("\nPick point OUTSIDE the opposite R/W line: ");
                        o2.UseBasePoint = true; o2.BasePoint = r1.Value; o2.UseDashedLine = true;
                        var r2 = ed.GetPoint(o2);
                        if (r2.Status != PromptStatus.OK) return "RWEOP cancelled.";
                        p1 = r1.Value.TransformBy(ucs);
                        p2 = r2.Value.TransformBy(ucs);
                        p1 = new Point3d(p1.X, p1.Y, 0); p2 = new Point3d(p2.X, p2.Y, 0);
                    }

                    Func<string, Point3d?> GetRow = msg =>
                    {
                        var o = new PromptPointOptions(msg); o.AllowNone = true;
                        var r = ed.GetPoint(o);
                        if (r.Status == PromptStatus.OK)
                        {
                            var w = r.Value.TransformBy(ucs);
                            return new Point3d(w.X, w.Y, 0);
                        }
                        if (r.Status == PromptStatus.None) return null;
                        throw new OperationCanceledException();
                    };

                    Func<string, Point3d[]> GetLine = name =>
                    {
                        var oa = new PromptPointOptions("\n" + name + " LINE - pick first point or press Enter to skip " + name + " dims: ");
                        oa.AllowNone = true;
                        var ra = ed.GetPoint(oa);
                        if (ra.Status == PromptStatus.None) return null;
                        if (ra.Status != PromptStatus.OK) throw new OperationCanceledException();
                        var ob = new PromptPointOptions("\n" + name + " LINE - pick second point: ");
                        ob.UseBasePoint = true; ob.BasePoint = ra.Value; ob.UseDashedLine = true;
                        var rb = ed.GetPoint(ob);
                        if (rb.Status != PromptStatus.OK) throw new OperationCanceledException();
                        var wa = ra.Value.TransformBy(ucs); var wb = rb.Value.TransformBy(ucs);
                        return new[] { new Point3d(wa.X, wa.Y, 0), new Point3d(wb.X, wb.Y, 0) };
                    };

                    Point3d? rowRW = null, rowCL = null, rowEOP = null;
                    Point3d[] lineRW = null, lineCL = null, lineEOP = null;
                    try
                    {
                        if (SeparateLines)
                        {
                            lineRW  = GetLine("R/W");
                            lineCL  = GetLine("C/L");
                            lineEOP = GetLine("EOP");
                        }
                        else
                        {
                            rowRW  = GetRow("\nPick R/W dimension row location <on pick line>: ");
                            rowCL  = GetRow("\nPick C/L dimension row location <auto>: ");
                            rowEOP = GetRow("\nPick EOP dimension row location <auto>: ");
                        }
                    }
                    catch (OperationCanceledException) { return "RWEOP cancelled."; }

                    if (SeparateLines)
                    {
                        var baseLine = lineRW ?? lineCL ?? lineEOP;
                        if (baseLine == null) return "RWEOP: all lines skipped - nothing to dimension.";
                        p1 = baseLine[0]; p2 = baseLine[1];
                    }
                    bool skipRW = SeparateLines && lineRW == null;

                    Matrix3d ms2ps, ps2ms;
                    double vpScale;
                    int created = 0;
                    string msg2 = "";

                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        // ---- Find the viewport under the picks ----
                        Point3d mid = new Point3d((p1.X + p2.X) / 2, (p1.Y + p2.Y) / 2, 0);
                        Viewport vp = null;
                        var space = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead);
                        foreach (ObjectId id in space)
                        {
                            var v = tr.GetObject(id, OpenMode.ForRead) as Viewport;
                            if (v == null || v.Number == 1 || !v.On) continue;
                            if (Math.Abs(mid.X - v.CenterPoint.X) <= v.Width / 2 &&
                                Math.Abs(mid.Y - v.CenterPoint.Y) <= v.Height / 2)
                                vp = v;
                        }
                        if (vp == null) return "No active viewport found under the picked points.";
                        if (vp.ViewDirection.GetNormal().GetAngleTo(Vector3d.ZAxis) > 1e-6)
                            msg2 += " Warning: viewport is not a plan view.";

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

                        Func<Point3d, Point3d> Flat = p => new Point3d(p.X, p.Y, 0);
                        Point3d ms1 = Flat(p1.TransformBy(ps2ms));
                        Point3d ms2 = Flat(p2.TransformBy(ps2ms));

                        Func<string, string, bool> OnLayer = (lay, want) =>
                            !string.IsNullOrEmpty(want) &&
                            (lay.Equals(want, StringComparison.OrdinalIgnoreCase) ||
                             lay.EndsWith("|" + want, StringComparison.OrdinalIgnoreCase));
                        Func<string, string> KeyOf = lay =>
                            OnLayer(lay, RowLayer) ? "RW" : OnLayer(lay, ClLayer) ? "CL" :
                            OnLayer(lay, EopLayer) ? "EOP" : null;

                        int xrefs = 0, polygonSources = 0, polygonEdges = 0, unreadable = 0;

                        // ---- Read hatch loops ----
                        Action<Hatch, Matrix3d, string, List<Tuple<Curve, string>>, bool> ReadHatch =
                            (h, xf, key, curves, addBoundaries) =>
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
                                    if (boundary.NumberOfVertices > 2)
                                    {
                                        var pts = new List<Point2d>();
                                        for (int j = 0; j < boundary.NumberOfVertices; j++)
                                        {
                                            Point3d q = boundary.GetPoint3dAt(j);
                                            pts.Add(new Point2d(q.X, q.Y));
                                        }
                                        hatchPolys.Add(new List<List<Point2d>> { pts });
                                    }
                                    if (addBoundaries)
                                    {
                                        curves.Add(Tuple.Create((Curve)boundary, key));
                                        retained = true;
                                    }
                                }
                                catch { }
                                finally
                                {
                                    if (!retained) boundary.Dispose();
                                }
                            }
                        };

                        // ---- Read exploded MPolygon / proxy parts ----
                        Action<DbObject, Matrix3d, string, int, List<Tuple<Curve, string>>> ReadExplodedPart = null;
                        ReadExplodedPart = (part, xf, key, depth, curves) =>
                        {
                            bool retained = false;
                            try
                            {
                                if (part is Curve curve)
                                {
                                    curve.TransformBy(xf);
                                    curves.Add(Tuple.Create(curve, key));
                                    retained = true;
                                }
                                else if (part is Hatch ph)
                                {
                                    ReadHatch(ph, xf, key, curves, true);
                                }
                                else if (depth < 4 && part is DbEntity child)
                                {
                                    var more = new DBObjectCollection();
                                    try { child.Explode(more); } catch { }
                                    foreach (DbObject item in more)
                                        ReadExplodedPart(item, xf, key, depth + 1, curves);
                                }
                            }
                            catch { }
                            finally
                            {
                                if (!retained) part.Dispose();
                            }
                        };

                        // ---- Scan xref blocks (recursive) ----
                        Action<BlockTableRecord, Matrix3d, string, HashSet<ObjectId>> ScanBlock = null;
                        ScanBlock = (record, xf, inheritedLayer, active) =>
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
                                    string key = KeyOf(layer);

                                    if (ent is BlockReference nested)
                                    {
                                        var childRecord = (BlockTableRecord)tr.GetObject(nested.BlockTableRecord, OpenMode.ForRead);
                                        if (childRecord.IsFromExternalReference && childRecord.IsUnloaded) continue;
                                        ScanBlock(childRecord, xf * nested.BlockTransform, layer, active);
                                        continue;
                                    }

                                    if (ent is Hatch hatch)
                                    {
                                        if (HatchLayer == "*" || OnLayer(layer, HatchLayer))
                                            ReadHatch(hatch, xf, key, wcsCurves, false);
                                        continue;
                                    }

                                    if (ent is Curve)
                                    {
                                        if (key == null) continue;
                                        try
                                        {
                                            if (ent.GetTransformedCopy(xf) is Curve copy)
                                                wcsCurves.Add(Tuple.Create(copy, key));
                                        }
                                        catch { }
                                        continue;
                                    }

                                    var parts = new DBObjectCollection();
                                    try { ent.Explode(parts); } catch { }
                                    var found = new List<Tuple<Curve, string>>();
                                    string boundaryKey = key ?? "EOP";
                                    foreach (DbObject part in parts)
                                        ReadExplodedPart(part, xf, boundaryKey, 0, found);

                                    bool hasClosedBoundary = found.Any(item =>
                                        (item.Item1 is Polyline pl && pl.Closed) || item.Item1 is Circle);

                                    if (found.Count > 0 && (key != null || hasClosedBoundary))
                                    {
                                        wcsCurves.AddRange(found);
                                        polygonSources++;
                                        polygonEdges += found.Count;
                                    }
                                    else
                                    {
                                        foreach (var item in found) item.Item1.Dispose();
                                        if (key != null && found.Count == 0) unreadable++;
                                    }
                                }
                            }
                            finally { active.Remove(record.ObjectId); }
                        };

                        var msRec = (BlockTableRecord)tr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                        foreach (ObjectId id in msRec)
                        {
                            var br = tr.GetObject(id, OpenMode.ForRead) as BlockReference;
                            if (br == null) continue;
                            var btr = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                            if (!btr.IsFromExternalReference || btr.IsUnloaded) continue;
                            string fname = Path.GetFileName(btr.PathName ?? "");
                            if (!fname.StartsWith(XrefPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                            xrefs++;
                            ScanBlock(btr, br.BlockTransform, br.Layer, new HashSet<ObjectId>());
                        }

                        if (xrefs == 0)
                            return "No loaded xref with a filename starting \"" + XrefPrefix + "\" found in Model Space.";
                        if (polygonSources > 0)
                            msg2 += " Exploded polygon/proxy boundary sources: " + polygonSources +
                                    "; boundary curves: " + polygonEdges + ".";
                        if (unreadable > 0)
                            msg2 += " Non-curve objects on target layers yielding no readable boundaries: " + unreadable + ".";

                        // ---- Intersections along a cut line ----
                        var xyPlane = new Plane(Point3d.Origin, Vector3d.ZAxis);
                        Func<string, Point3d, Point3d, List<Tuple<Point3d, Curve>>> Hits = (key, a, b) =>
                        {
                            var u = (b - a).GetNormal();
                            var raw = new List<Tuple<double, Point3d, Curve>>();
                            using (var cut = new Line(a, b))
                            {
                                foreach (var t in wcsCurves)
                                {
                                    if (key != null && t.Item2 != key) continue;
                                    var pc = new Point3dCollection();
                                    try { cut.IntersectWith(t.Item1, Intersect.OnBothOperands, xyPlane, pc, IntPtr.Zero, IntPtr.Zero); }
                                    catch { continue; }
                                    foreach (Point3d p in pc)
                                    {
                                        var f = Flat(p);
                                        raw.Add(Tuple.Create((f - a).DotProduct(u), f, t.Item1));
                                    }
                                }
                            }
                            raw.Sort((x, y) => x.Item1.CompareTo(y.Item1));
                            var res = new List<Tuple<Point3d, Curve>>();
                            double prev = double.MinValue;
                            foreach (var r in raw)
                                if (r.Item1 - prev > 0.01) { res.Add(Tuple.Create(r.Item2, r.Item3)); prev = r.Item1; }
                            return res;
                        };

                        // ---- Square the line perpendicular to the first object crossed ----
                        Func<Point3d, Point3d, Point3d> Square = (a, b) =>
                        {
                            var all = Hits(null, a, b);
                            if (!PerpendicularDims || all.Count == 0) return b;
                            try
                            {
                                var c = all[0].Item2;
                                var cp = c.GetClosestPointTo(all[0].Item1, Vector3d.ZAxis, false);
                                var tan = c.GetFirstDerivative(cp);
                                tan = new Vector3d(tan.X, tan.Y, 0);
                                if (tan.Length > 1e-12)
                                {
                                    tan = tan.GetNormal();
                                    var perp = new Vector3d(-tan.Y, tan.X, 0);
                                    var u0 = (b - a).GetNormal();
                                    if (perp.DotProduct(u0) < 0) perp = -perp;
                                    return a + perp * (b - a).DotProduct(perp);
                                }
                            }
                            catch { }
                            return b;
                        };

                        ms2 = Square(ms1, ms2);

                        Point3d clA = ms1, clB = ms2, eA = ms1, eB = ms2;
                        if (SeparateLines)
                        {
                            if (lineCL != null)
                            {
                                clA = Flat(lineCL[0].TransformBy(ps2ms));
                                clB = Square(clA, Flat(lineCL[1].TransformBy(ps2ms)));
                            }
                            if (lineEOP != null)
                            {
                                eA = Flat(lineEOP[0].TransformBy(ps2ms));
                                eB = Square(eA, Flat(lineEOP[1].TransformBy(ps2ms)));
                            }
                        }

                        var empty = new List<Tuple<Point3d, Curve>>();
                        var rw   = skipRW ? empty : Hits("RW", ms1, ms2);
                        var rwCL = SeparateLines ? Hits("RW", clA, clB) : rw;
                        var cl   = (SeparateLines && lineCL == null) ? empty : Hits("CL", clA, clB);
                        var curb = (SeparateLines && lineEOP == null) ? empty : Hits("EOP", eA, eB);

                        // ---- Point-in-pavement test ----
                        Func<Point3d, bool> InPave = pt =>
                        {
                            foreach (var loops in hatchPolys)
                            {
                                int n = 0;
                                foreach (var lp in loops)
                                    for (int i = 0, j = lp.Count - 1; i < lp.Count; j = i++)
                                    {
                                        var a = lp[i]; var b = lp[j];
                                        if ((a.Y > pt.Y) != (b.Y > pt.Y) &&
                                            pt.X < a.X + (b.X - a.X) * (pt.Y - a.Y) / (b.Y - a.Y))
                                            n++;
                                    }
                                if ((n & 1) == 1) return true;
                            }
                            return false;
                        };

                        var pairs = new List<Tuple<Point3d, Point3d>>();
                        if (curb.Count >= 2 && hatchPolys.Count > 0)
                        {
                            int i = 0;
                            while (i < curb.Count - 1)
                            {
                                var a = curb[i].Item1; var b = curb[i + 1].Item1;
                                if (InPave(new Point3d((a.X + b.X) / 2, (a.Y + b.Y) / 2, 0)))
                                { pairs.Add(Tuple.Create(a, b)); i += 2; }
                                else i++;
                            }
                        }
                        if (pairs.Count == 0 && curb.Count >= 2)
                        {
                            msg2 += " No pavement boundary found between curb lines - EOP lines paired in order.";
                            for (int i = 0; i + 1 < curb.Count; i += 2)
                                pairs.Add(Tuple.Create(curb[i].Item1, curb[i + 1].Item1));
                        }

                        // ---- Row locations ----
                        Point3d ps1 = Flat(ms1.TransformBy(ms2ps));
                        Point3d ps2 = Flat(ms2.TransformBy(ms2ps));
                        var pu = (ps2 - ps1).GetNormal();
                        var pn = new Vector3d(-pu.Y, pu.X, 0);
                        double off = 3.0 * db.Dimtxt;
                        Point3d rRW = rowRW ?? p1;
                        double sgn = (p1 - rRW).DotProduct(pn) > 0 ? 1.0 : -1.0;
                        Point3d rCL  = rowCL  ?? rRW + pn * (sgn * off);
                        Point3d rEOP = rowEOP ?? rCL + pn * (sgn * off);
                        if (SeparateLines)
                        {
                            rRW  = Flat(ms1.TransformBy(ms2ps));
                            rCL  = Flat(clA.TransformBy(ms2ps));
                            rEOP = Flat(eA.TransformBy(ms2ps));
                        }

                        // ---- Create dimensions ----
                        var ps = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
                        var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);

                        Action<Point3d, Point3d, Point3d, string> AddDim = (ma, mb, row, lbl) =>
                        {
                            Point3d a = Flat(ma.TransformBy(ms2ps));
                            Point3d b = Flat(mb.TransformBy(ms2ps));
                            if (a.DistanceTo(b) < 1e-8) return;
                            string txt = "<>" + UnitSuffix + (lbl == "" ? "" : " " + lbl);
                            Dimension d;
                            if (AlignedDims)
                                d = new AlignedDimension(a, b, row, txt, db.Dimstyle);
                            else
                                d = new RotatedDimension(Math.Atan2(b.Y - a.Y, b.X - a.X), a, b, row, txt, db.Dimstyle);
                            d.SetDatabaseDefaults();
                            d.DimensionText = txt;
                            d.Dimlfac = 1.0 / vpScale;
                            d.Dimdec = Precision;
                            d.Dimse1 = !ExtLines;
                            d.Dimse2 = !ExtLines;
                            d.Dimtih = false;
                            d.Dimtoh = false;
                            double textAngle = Math.Atan2(b.Y - a.Y, b.X - a.X);
                            if (textAngle > Math.PI / 2) textAngle -= Math.PI;
                            else if (textAngle < -Math.PI / 2) textAngle += Math.PI;
                            d.TextRotation = textAngle;
                            if (DimLayer != "" && lt.Has(DimLayer)) d.Layer = DimLayer;
                            ps.AppendEntity(d);
                            tr.AddNewlyCreatedDBObject(d, true);
                            created++;
                        };

                        // R/W
                        if (skipRW) msg2 += " R/W dims skipped.";
                        else if (rw.Count >= 2)
                            AddDim(rw[0].Item1, rw[rw.Count - 1].Item1, rRW, "R/W");
                        else msg2 += " Fewer than 2 " + RowLayer + " crossings on the R/W line - no R/W dims.";

                        // C/L
                        bool skipCL = SeparateLines && lineCL == null;
                        if (skipCL) msg2 += " C/L dims skipped.";
                        else if (rwCL.Count < 2)
                            msg2 += " Fewer than 2 " + RowLayer + " crossings on the " + (SeparateLines ? "C/L line" : "pick line") + " - no C/L dims.";
                        else if (cl.Count > 0)
                        {
                            var chain = new List<Point3d> { rwCL[0].Item1 };
                            foreach (var c in cl) chain.Add(c.Item1);
                            chain.Add(rwCL[rwCL.Count - 1].Item1);
                            for (int i = 0; i < chain.Count - 1; i++)
                                AddDim(chain[i], chain[i + 1], rCL, "C/L");
                        }
                        else msg2 += " No " + ClLayer + " lines crossed - no C/L dims.";

                        // EOP
                        foreach (var pr in pairs) AddDim(pr.Item1, pr.Item2, rEOP, "EOP");
                        if (SeparateLines && lineEOP == null) msg2 += " EOP dims skipped.";
                        else if (pairs.Count == 0) msg2 += " Fewer than 2 " + EopLayer + " crossings - no EOP dims.";

                        tr.Commit();
                    }

                    ed.Regen();
                    return "RWEOP: " + created + " " + (AlignedDims ? "aligned" : "rotated") + " dimension(s) created" +
                           (PerpendicularDims ? " (perpendicular)." : " (in-line with picked line).") +
                           (presetUsed.Length > 0 ? " Preset \"" + presetUsed + "\"." : "") + msg2;
                }
                finally
                {
                    foreach (var t in wcsCurves) { try { t.Item1.Dispose(); } catch { } }
                }
            }
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO RWEOP  (shown in the RWEOPSETTINGS window)
    // =====================================================================
    public class RweopSettings : KhaSettingsBase<RweopSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "RWEOP";
        [JsonIgnore] public override string FileKey => "Rweop";
        [JsonIgnore] public override string WindowTitle => "Auto Dimension Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 600;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask Perpendicular / Aligned / Extension Lines each run (Enter keeps the value below). Unchecked = run with these settings, no prompts."
                : null;

        // Old RWEOP default was Prompt User off - keep it.
        public RweopSettings() { PromptUser = false; }

        // Older RWEOP files saved Prompt User as "PromptSettings". This reads that value so
        // existing settings and presets carry over. It is never written back or shown.
        [JsonPropertyName("PromptSettings")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? LegacyPromptSettings
        {
            get => null;
            set { if (value.HasValue) PromptUser = value.Value; }
        }

        // ---------- Layers ----------
        [Category("1. Layers"), DisplayName("R/W Layer"), Description("Layer of right-of-way lines (R/W dims span the outermost crossings).")]
        public string RowLayer { get; set; } = "C-PROP-LINE";

        [Category("1. Layers"), DisplayName("C/L Layer"), Description("Layer of centerlines (used for the C/L dimension chain).")]
        public string ClLayer { get; set; } = "CL";

        [Category("1. Layers"), DisplayName("EOP Layer"), Description("Layer of edge of pavement / curb lines.")]
        public string EopLayer { get; set; } = "V-ROAD-CURB";

        [Category("1. Layers"), DisplayName("Hatch Layer"), Description("Layer of the pavement hatch used to pair EOP lines. \"*\" = any layer.")]
        public string HatchLayer { get; set; } = "*";

        [Category("1. Layers"), DisplayName("Dim Layer"), Description("Blank = current layer; otherwise the layer must already exist.")]
        public string DimLayer { get; set; } = "";

        [Category("1. Layers"), DisplayName("Xref Prefix"), Description("Prefix of xrefs to search.")]
        public string XrefPrefix { get; set; } = "xExisting_";

        // ---------- Dimension text ----------
        [Category("2. Dimension Text"), DisplayName("Unit Suffix"), Description("Text added after the measurement (e.g. ' for 50'). Blank = none.")]
        public string UnitSuffix { get; set; } = "";

        int _precision = 0;
        [Category("2. Dimension Text"), DisplayName("Precision"), Description("Decimal places shown (0 to 8).")]
        public int Precision { get => _precision; set => _precision = Math.Clamp(value, 0, 8); }

        // ---------- Behavior ----------
        [Category("3. Behavior"), DisplayName("Separate Lines"), Description("True = draw a separate line for R/W, C/L and EOP dims; false = one pick line + row locations.")]
        public bool SeparateLines { get; set; } = true;

        // ---------- Prompt Defaults (shown with the shared Prompt User / Ask For Preset) ----------
        [Category(PromptCategory), DisplayName("Perpendicular Dims"), Description("Default answer: True = square dims perpendicular to the R/W line; false = in-line with the pick line.")]
        public bool PerpendicularDims { get; set; } = true;

        [Category(PromptCategory), DisplayName("Aligned Dims"), Description("Default answer: True = aligned dimensions; false = rotated (linear) dimensions.")]
        public bool AlignedDims { get; set; } = false;

        [Category(PromptCategory), DisplayName("Extension Lines"), Description("Default answer: show extension lines on the dimensions.")]
        public bool ExtLines { get; set; } = false;

        // ---------- Help (RWEOP part - preset/export help is added by the menu) ----------
        const string Help =
            "RWEOP - AutoDimensioner: auto-dimension R/W, C/L and EOP in paper space\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   RWEOP           - Run the dimensioner\r\n" +
            "   RWEOPSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DIMENSIONS:\r\n" +
            "   - R/W  - overall right-of-way width (outermost R/W Layer crossings).\r\n" +
            "   - C/L  - chain from each R/W line to the centerline(s) on the C/L Layer.\r\n" +
            "   - EOP  - edge-of-pavement widths. EOP lines are paired using the pavement\r\n" +
            "            hatch on the Hatch Layer.\r\n" +
            "\r\n" +
            "BEFORE YOU START:\r\n" +
            "   - The base xref (filename starting with the Xref Prefix setting) must be\r\n" +
            "     attached and loaded in Model Space.\r\n" +
            "   - Switch to a layout tab. Your picks must be over an active viewport.\r\n" +
            "\r\n" +
            "HOW TO USE (Separate Lines = true):\r\n" +
            "   1. Type RWEOP and press Enter.\r\n" +
            "   2. Draw a 2-point line across the road for each dimension type:\r\n" +
            "      R/W line, then C/L line, then EOP line.\r\n" +
            "   3. Press Enter at the first point of any line to skip that type.\r\n" +
            "\r\n" +
            "HOW TO USE (Separate Lines = false):\r\n" +
            "   1. Type RWEOP and press Enter.\r\n" +
            "   2. Pick a point just OUTSIDE the first R/W line.\r\n" +
            "   3. Pick a point OUTSIDE the opposite R/W line.\r\n" +
            "   4. Pick the R/W, C/L and EOP dimension row locations\r\n" +
            "      (press Enter for the default placement).\r\n" +
            "\r\n" +
            "PROMPT USER:\r\n" +
            "   - Checked: before picking, you are asked Yes/No for Perpendicular,\r\n" +
            "     Aligned and Extension Lines (Enter keeps the Prompt Defaults value).\r\n" +
            "   - Unchecked: no questions - the command goes straight to picking and\r\n" +
            "     uses the Prompt Defaults values.\r\n" +
            "\r\n" +
            "   A summary of what was created (and anything skipped) prints to the\r\n" +
            "   command line.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Perpendicular Dims squares the dimension line to the first object it\r\n" +
            "     crosses, so you don't need to pick exactly square.\r\n" +
            "   - Dimensions use the current dimstyle and are scaled to the viewport,\r\n" +
            "     so they read in model-space units.\r\n" +
            "   - Dim Layer must already exist; otherwise dims go on the current layer.\r\n" +
            "   - Hatch Layer \"*\" uses hatches on any layer to pair EOP lines. If no\r\n" +
            "     pavement hatch is found, EOP lines are paired in order.\r\n" +
            "   - MPolygon and proxy boundaries on the target layers are read too.\r\n" +
            "   - Use UNDO if you don't like the result.\r\n";
    }
}
