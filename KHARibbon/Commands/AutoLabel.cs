// AUTOLABEL - Paper-space line labels (C/L, ROW, EOP or any layer you list)
// C# (AutoCAD .NET) conversion of "TECO Auto Label V5" KHA script.
// Target: Civil 3D / AutoCAD 2026 (.NET 8). References: AcCoreMgd.dll, AcDbMgd.dll, AcMgd.dll (Copy Local = False)
//
// Companion to RWEOP. Instead of dimensioning, it places a rotated MText label in paper space
// wherever your picked "label line" crosses a target line. The label is centered on the line,
// runs parallel to it (reading direction follows the pick direction of the label line), and has
// a background mask so the line breaks behind it.
//
// HOW TO USE:
//   1. NETLOAD the DLL, switch to a layout tab, type AUTOLABEL.
//      If Prompt User is checked in AUTOLABELSETTINGS, answer Flip Bias / Use Mask / All Caps
//      (Enter keeps the setting). Unchecked = skips straight to picking.
//   2. Pick two points across the road. Every line crossed that is on a layer in the Layer Labels
//      table (AUTOLABELSETTINGS) gets that layer's label text (default: C-PROP-LINE = ROW, CL = C/L,
//      V-ROAD-CURB = EOP). Add as many layer / label rows as you need.
//   3. Repeat for another label line. Press Enter when finished.
//
// COMPLIANCE NOTES:
//   - Each Layer Labels row names the drawing its layer is read from: Current Drawing (linework drawn
//     in this drawing, also inside blocks) or one of the Xref Prefixes (loaded xrefs whose filename
//     starts with it, including nested blocks).
//   - MPolygon and proxy boundaries on target layers are read through Entity.Explode (same method as RWEOP).
//
//   Ask For Preset on (AUTOLABELSETTINGS): the command line first asks for a saved preset name to
//   run with (Enter = Skip, use the current settings; ? = list presets). Used for that run only.
//
// This one file holds the AUTOLABEL command, the AUTOLABELSETTINGS command and the options unique
// to AUTOLABEL (AutoLabelSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.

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

[assembly: CommandClass(typeof(KHARibbon.AutoLabelCommand))]

namespace KHARibbon
{
    public class AutoLabelCommand
    {
        // --------------- SETTINGS (edit with AUTOLABELSETTINGS) ---------------
        // Set at the start of each run by ForRun (current settings, or the preset picked
        // with Ask For Preset - this run only, nothing is saved).
        static AutoLabelSettings S = AutoLabelSettings.Current;
        static string presetUsed = "";
        // Layer Labels table for this run: lines on Layer, in Drawing (Current Drawing or an xref prefix),
        // get Text (first matching row wins)
        static List<(string Layer, string Text, string Drawing)> Rules = new List<(string Layer, string Text, string Drawing)>();
        static string RuleLayers => string.Join(", ", Rules.ConvertAll(r => r.Layer + " (" + r.Drawing + ")"));
        static string LabelLayer => S.LabelLayer;
        const string CurrentDrawing = AutoLabelSettings.CurrentDrawing;
        static double TextHeight => S.TextHeight;
        static string FontName => S.FontName;
        // Per-run values: start from the settings, may be changed by the Prompt User questions.
        static bool AllCaps, FlipBias, UseMask;
        static double MaskScale => S.MaskScale;
        static string UnlayeredPolygonLabel => (S.UnlayeredPolygonLabel ?? "").Trim();   // blank = off
        // --------------------------------------------------------------------



        // Opens the universal settings window with the AUTOLABEL options
        [CommandMethod("AUTOLABELSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<AutoLabelSettings>();

        [CommandMethod("AUTOLABEL")]
        public void AutoLabel()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            S = AutoLabelSettings.ForRun(doc.Editor, out presetUsed, out bool cancelled);
            if (cancelled) { doc.Editor.WriteMessage("\nAUTOLABEL canceled.\n"); return; }
            AllCaps = S.AllCaps;
            FlipBias = S.FlipBias;
            UseMask = S.UseMask;
            Rules = AutoLabelSettings.ParseLayerLabels(S.LayerLabels);
            if (Rules.Count == 0)
            {
                doc.Editor.WriteMessage("\nAUTOLABEL: the Layer Labels table is empty. Add layers and their label text in AUTOLABELSETTINGS.\n");
                return;
            }

            if (S.PromptUser)
            {
                bool? v;
                if ((v = AskYesNo(doc.Editor, "Flip Bias (reverse label reading direction)?", FlipBias)) == null) { doc.Editor.WriteMessage("\nAUTOLABEL canceled.\n"); return; }
                FlipBias = v.Value;
                if ((v = AskYesNo(doc.Editor, "Use background mask?", UseMask)) == null) { doc.Editor.WriteMessage("\nAUTOLABEL canceled.\n"); return; }
                UseMask = v.Value;
                if ((v = AskYesNo(doc.Editor, "All caps?", AllCaps)) == null) { doc.Editor.WriteMessage("\nAUTOLABEL canceled.\n"); return; }
                AllCaps = v.Value;
            }

            string result = Run(doc);
            if (!string.IsNullOrEmpty(result))
                doc.Editor.WriteMessage("\n" + result + "\n");
        }

        // Yes/No keyword prompt. Enter keeps the current value; Esc returns null (cancel).
        private static bool? AskYesNo(Editor ed, string question, bool current)
        {
            var opt = new PromptKeywordOptions("\n" + question + " [Yes/No] <" + (current ? "Yes" : "No") + ">: ");
            opt.Keywords.Add("Yes");
            opt.Keywords.Add("No");
            opt.AllowNone = true;
            PromptResult r = ed.GetKeywords(opt);
            if (r.Status == PromptStatus.None) return current;
            if (r.Status != PromptStatus.OK) return null;
            return r.StringResult == "Yes";
        }

        private static Point3d Flat(Point3d p) => new Point3d(p.X, p.Y, 0);

        private static bool OnLayer(string lay, string want) =>
            lay.Equals(want, StringComparison.OrdinalIgnoreCase) ||
            lay.EndsWith("|" + want, StringComparison.OrdinalIgnoreCase);

        // Label text for a layer in a drawing (first matching row of the Layer Labels table), or null.
        // drawing = CurrentDrawing for linework drawn in this drawing, else the xref prefix it was read from.
        private static string KeyOf(string lay, string drawing)
        {
            foreach (var r in Rules)
                if (r.Drawing.Equals(drawing, StringComparison.OrdinalIgnoreCase) && OnLayer(lay, r.Layer)) return r.Text;
            return null;
        }

        private string Run(Document doc)
        {
            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (db.TileMode)
                return "Run AUTOLABEL from a layout tab (paper space).";
            if (Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) != 1)
                ed.SwitchToPaperSpace();

            var wcsCurves = new List<Tuple<Curve, string>>();
            int placed = 0, passes = 0;
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);   // labels placed per label text
            string note = "";

            using (doc.LockDocument())
            {
                try
                {
                    // ======================= 1. COLLECT LINEWORK =======================
                    // Each Layer Labels row says which drawing its layer is read from: Current Drawing
                    // (linework drawn in this drawing, also inside blocks) or an xref prefix (loaded xrefs
                    // whose filename starts with it, including nested blocks/xrefs).
                    int xrefs = 0, polygonSources = 0, unreadable = 0;
                    bool readOwn = Rules.Exists(r => r.Drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase));
                    var usedPrefixes = new List<string>();
                    foreach (var r in Rules)
                        if (!r.Drawing.Equals(CurrentDrawing, StringComparison.OrdinalIgnoreCase) &&
                            !usedPrefixes.Exists(p => p.Equals(r.Drawing, StringComparison.OrdinalIgnoreCase)))
                            usedPrefixes.Add(r.Drawing);
                    var foundPrefixes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                    using (Transaction tr = db.TransactionManager.StartTransaction())
                    {
                        void ReadHatch(Hatch h, Matrix3d xf, string key, List<Tuple<Curve, string>> curves)
                        {
                            for (int i = 0; i < h.NumberOfLoops; i++)
                            {
                                Polyline boundary = new Polyline();
                                bool retained = false;
                                try
                                {
                                    HatchLoop lp = h.GetLoopAt(i);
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
                        }

                        void ReadExplodedPart(DBObject part, Matrix3d xf, string key, int depth,
                                              List<Tuple<Curve, string>> curves)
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
                                else if (part is Hatch hatch)
                                {
                                    ReadHatch(hatch, xf, key, curves);
                                }
                                else if (depth < 4 && part is Entity child)
                                {
                                    var more = new DBObjectCollection();
                                    try { child.Explode(more); } catch { }
                                    foreach (DBObject item in more)
                                        ReadExplodedPart(item, xf, key, depth + 1, curves);
                                }
                            }
                            catch { }
                            finally { if (!retained) part.Dispose(); }
                        }

                        // drawing = CurrentDrawing while in this drawing; the matching xref prefix once inside an xref
                        void ScanBlock(BlockTableRecord record, Matrix3d xf, string inheritedLayer, HashSet<ObjectId> active, string drawing)
                        {
                            if (!active.Add(record.ObjectId)) return;
                            try
                            {
                                foreach (ObjectId eid in record)
                                {
                                    var ent = tr.GetObject(eid, OpenMode.ForRead) as Entity;
                                    if (ent == null) continue;

                                    string layer = ent.Layer.Equals("0", StringComparison.OrdinalIgnoreCase)
                                        ? inheritedLayer : ent.Layer;
                                    if (ent is BlockReference nested)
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

                                    if (ent is Hatch) continue;   // hatches are not labeled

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

                                    // MPolygon / proxy / other non-curve objects
                                    if (key == null && UnlayeredPolygonLabel.Length == 0) continue;

                                    var parts = new DBObjectCollection();
                                    try { ent.Explode(parts); } catch { }

                                    var found = new List<Tuple<Curve, string>>();
                                    string boundaryKey = key ?? UnlayeredPolygonLabel;
                                    foreach (DBObject part in parts)
                                        ReadExplodedPart(part, xf, boundaryKey, 0, found);

                                    bool hasClosedBoundary = false;
                                    foreach (var item in found)
                                    {
                                        if ((item.Item1 is Polyline pl && pl.Closed) || item.Item1 is Circle)
                                        { hasClosedBoundary = true; break; }
                                    }

                                    if (found.Count > 0 && (key != null || hasClosedBoundary))
                                    {
                                        wcsCurves.AddRange(found);
                                        polygonSources++;
                                    }
                                    else
                                    {
                                        foreach (var item in found) item.Item1.Dispose();
                                        if (key != null && found.Count == 0) unreadable++;
                                    }
                                }
                            }
                            finally { active.Remove(record.ObjectId); }
                        }

                        // Model space of this drawing: its own linework, blocks, and the xrefs the rows use
                        var ms = (BlockTableRecord)tr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                        ScanBlock(ms, Matrix3d.Identity, "0", new HashSet<ObjectId>(), CurrentDrawing);
                        tr.Commit();
                    }

                    var missing = usedPrefixes.FindAll(p => !foundPrefixes.Contains(p));
                    string missingText = missing.Count == 0 ? ""
                        : " No loaded xref with a filename starting " + string.Join(" / ", missing.ConvertAll(p => "\"" + p + "\"")) + ".";
                    if (wcsCurves.Count == 0)
                        return "No linework found on the Layer Labels layers (" + RuleLayers + ")." + missingText;
                    note += missingText;
                    if (polygonSources > 0) note += " Polygon/proxy boundary sources read: " + polygonSources + ".";
                    if (unreadable > 0)     note += " Unreadable non-curve objects on target layers: " + unreadable + ".";

                    // ======================= 2. PICK LABEL LINES AND PLACE LABELS =======================
                    var xyPlane = new Plane(Point3d.Origin, Vector3d.ZAxis);
                    double txtH = TextHeight > 0 ? TextHeight : db.Dimtxt;
                    if (txtH <= 0) txtH = 0.08;

                    while (true)
                    {
                        Matrix3d ucs = ed.CurrentUserCoordinateSystem;

                        var o1 = new PromptPointOptions("\nPick first point of label line <done>: ");
                        o1.AllowNone = true;
                        PromptPointResult r1 = ed.GetPoint(o1);
                        if (r1.Status != PromptStatus.OK) break;   // Enter or Esc = finish (keeps labels already placed)

                        var o2 = new PromptPointOptions("\nPick second point of label line (cross the lines to label): ");
                        o2.UseBasePoint = true; o2.BasePoint = r1.Value; o2.UseDashedLine = true;
                        PromptPointResult r2 = ed.GetPoint(o2);
                        if (r2.Status != PromptStatus.OK) break;

                        Point3d p1 = Flat(r1.Value.TransformBy(ucs));
                        Point3d p2 = Flat(r2.Value.TransformBy(ucs));
                        if (p1.DistanceTo(p2) < 1e-8) continue;

                        using (Transaction tr = db.TransactionManager.StartTransaction())
                        {
                            // --- viewport under the label line ---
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
                            if (vp == null)
                            {
                                ed.WriteMessage("\nNo active viewport under that label line - skipped.");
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
                            Matrix3d ms2ps = dcs2ps * dcs2wcs.Inverse();
                            Matrix3d ps2ms = ms2ps.Inverse();

                            Point3d ms1 = Flat(p1.TransformBy(ps2ms));
                            Point3d ms2 = Flat(p2.TransformBy(ps2ms));
                            Vector3d u = (ms2 - ms1).GetNormal();

                            // --- crossings, sorted along the label line ---
                            var raw = new List<Tuple<double, Point3d, Curve, string>>();
                            using (var cut = new Line(ms1, ms2))
                            {
                                foreach (var t in wcsCurves)
                                {
                                    var pc = new Point3dCollection();
                                    try { cut.IntersectWith(t.Item1, Intersect.OnBothOperands, xyPlane, pc, IntPtr.Zero, IntPtr.Zero); }
                                    catch { continue; }
                                    foreach (Point3d p in pc)
                                    {
                                        Point3d f = Flat(p);
                                        raw.Add(Tuple.Create((f - ms1).DotProduct(u), f, t.Item1, t.Item2));
                                    }
                                }
                            }
                            raw.Sort((x, y) => x.Item1.CompareTo(y.Item1));

                            // --- remove duplicates (overlapping lines of the same type) ---
                            var hits = new List<Tuple<double, Point3d, Curve, string>>();
                            foreach (var r in raw)
                            {
                                bool dup = false;
                                foreach (var k in hits)
                                    if (k.Item4 == r.Item4 && Math.Abs(k.Item1 - r.Item1) < 0.05) { dup = true; break; }
                                if (!dup) hits.Add(r);
                            }

                            if (hits.Count == 0)
                            {
                                ed.WriteMessage("\nLabel line did not cross any line on the Layer Labels layers (" + RuleLayers + ").");
                                tr.Commit();
                                continue;
                            }

                            var ps = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
                            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);

                            foreach (var h in hits)
                            {
                                Point3d msPt = h.Item2;
                                Curve c = h.Item3;

                                // direction of the labeled line at the crossing
                                Vector3d tan = new Vector3d(-u.Y, u.X, 0);   // fallback: perpendicular to label line
                                try
                                {
                                    Point3d cp = c.GetClosestPointTo(msPt, Vector3d.ZAxis, false);
                                    Vector3d d = c.GetFirstDerivative(cp);
                                    d = new Vector3d(d.X, d.Y, 0);
                                    if (d.Length > 1e-12) tan = d.GetNormal();
                                }
                                catch { }

                                Point3d psPt = Flat(msPt.TransformBy(ms2ps));
                                Vector3d psTan = tan.TransformBy(ms2ps);

                                // Orientation follows the pick direction of the label line:
                                // the text reads toward the right-hand side of the label line.
                                //   Picked left -> right : labels read top-to-bottom
                                //   Picked right -> left : labels read bottom-to-top
                                Vector3d pickDir = (p2 - p1).GetNormal();
                                Vector3d readDir = new Vector3d(pickDir.Y, -pickDir.X, 0);
                                if (FlipBias) readDir = readDir.Negate();
                                if (psTan.DotProduct(readDir) < 0) psTan = psTan.Negate();

                                double ang = Math.Atan2(psTan.Y, psTan.X);
                                if (ang < 0) ang += 2 * Math.PI;

                                string txt = h.Item4;                      // the layer's label text

                                var mt = new MText();
                                mt.SetDatabaseDefaults();
                                mt.Location = psPt;
                                mt.Attachment = AttachmentPoint.MiddleCenter;
                                mt.TextStyleId = db.Textstyle;
                                mt.TextHeight = txtH;
                                mt.Rotation = ang;
                                if (AllCaps) txt = txt.ToUpperInvariant();
                                // inline MText font override - forces the font without changing the drawing's text styles
                                mt.Contents = "{\\f" + FontName + "|b0|i0|c0|p34;" + txt + "}";
                                if (LabelLayer != "" && lt.Has(LabelLayer)) mt.Layer = LabelLayer;

                                ps.AppendEntity(mt);
                                tr.AddNewlyCreatedDBObject(mt, true);

                                if (UseMask)
                                {
                                    mt.BackgroundFill = true;
                                    mt.UseBackgroundColor = true;
                                    mt.BackgroundScaleFactor = MaskScale;
                                }

                                placed++;
                                counts[h.Item4] = counts.TryGetValue(h.Item4, out int n) ? n + 1 : 1;
                            }

                            tr.Commit();
                            passes++;
                        }
                        ed.UpdateScreen();
                    }

                    if (LabelLayer != "" && placed > 0)
                    {
                        using (Transaction tr = db.TransactionManager.StartTransaction())
                        {
                            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                            if (!lt.Has(LabelLayer)) note += " Layer \"" + LabelLayer + "\" not found - labels placed on current layer.";
                            tr.Commit();
                        }
                    }

                    ed.Regen();
                    var parts2 = new List<string>();
                    foreach (var kv in counts) parts2.Add(kv.Value + " " + kv.Key);
                    return "AUTOLABEL: " + placed + " label(s) placed in " + passes + " pass(es)" +
                           (parts2.Count > 0 ? " - " + string.Join(", ", parts2) : "") + "." +
                           (presetUsed.Length > 0 ? " Preset \"" + presetUsed + "\"." : "") + note;
                }
                finally
                {
                    foreach (var t in wcsCurves) { try { t.Item1.Dispose(); } catch { } }
                }
            }
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO AUTOLABEL  (shown in the AUTOLABELSETTINGS window)
    // =====================================================================
    public class AutoLabelSettings : KhaSettingsBase<AutoLabelSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "AUTOLABEL";
        [JsonIgnore] public override string FileKey => "AutoLabel";
        // Settings and presets saved under the command's earlier name are copied over the first time
        [JsonIgnore] public override string PreviousFileKey => "RwLabel";
        [JsonIgnore] public override string WindowTitle => "Auto Label Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 600;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask Flip Bias, Use Mask and All Caps at the start of each run (Enter keeps the setting). Unchecked = go straight to picking label lines using these settings."
                : null;

        // Old AUTOLABEL default was Prompt User off - keep it.
        public AutoLabelSettings() { PromptUser = false; }

        // ---------- Layers ----------
        // Drawing column value for linework drawn in this drawing (the other choices are the Xref Prefixes)
        public const string CurrentDrawing = "Current Drawing";

        // Which layers get labeled, the label text, and which drawing the layer is in.
        // Stored as "LAYER=TEXT|DRAWING; ..." (DRAWING = Current Drawing or an xref prefix).
        // Edited as a three-column table (Assign Labels button). Rows saved before the Drawing column
        // existed read the xref (as AUTOLABEL did then), so they get the first Xref Prefix.
        // Settings saved before this table existed are carried over from the old R/W, C/L and EOP
        // layer/text settings (see Legacy below).
        string _layerLabels;
        [Category("1. Layers"), DisplayName("Layer Labels"),
         Description("Which layers get labeled, the label text, and which drawing the layer is in (Current Drawing or one of the Xref Prefixes). Click Assign Labels to add, change or remove rows (as many as you need). Xref layer names (xref|layer) are handled automatically."),
         ListSetting(ItemName = "Layer", SecondColumn = "Label Text", ThirdColumn = "Drawing",
                     ThirdColumnFirstChoice = CurrentDrawing, ThirdColumnChoicesFrom = nameof(XrefPrefix),
                     ButtonText = "Assign Labels")]
        public string LayerLabels
        {
            get => WithDrawing(_layerLabels ?? (RowLayer + "=" + RowText + "; " + ClLayer + "=" + ClText + "; " + EopLayer + "=" + EopText));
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
                parts.Add(eq >= 0 && e.IndexOf('|', eq) < 0 ? e + "|" + first : e);
            }
            return string.Join("; ", parts);
        }

        [Category("1. Layers"), DisplayName("Label Layer"), Description("Blank = current layer; otherwise the layer must already exist.")]
        public string LabelLayer { get; set; } = "TEXT";

        // Xref filename prefixes offered in the Drawing column of Layer Labels (comma separated)
        [Category("1. Layers"), DisplayName("Xref Prefixes"), Description("Xref filename prefixes that can be chosen in the Drawing column of Layer Labels, e.g. xExisting_, xProp_. Click Edit list... to add or remove prefixes."),
         ListSetting(ItemName = "Prefix")]
        public string XrefPrefix { get; set; } = "xExisting_";

        // Closed MPolygon/proxy boundaries on layers NOT in the table get this label (blank = ignored).
        // Replaces the old "Unlayered Polygons As EOP" checkbox (checked carries over as the EOP text).
        string _unlayeredLabel;
        [Category("1. Layers"), DisplayName("Unlayered Polygon Label"), Description("Label text for closed MPolygon/proxy boundaries on layers that are not in Layer Labels (e.g. EOP, the RWEOP behavior). Blank = those boundaries are not labeled.")]
        public string UnlayeredPolygonLabel
        {
            get => _unlayeredLabel ?? (UnlayeredPolygonsAsEop ? EopText : "");
            set => _unlayeredLabel = value;
        }

        // ---------- Legacy (not shown) ----------
        // The settings before the Layer Labels table. Kept only so settings and presets saved
        // earlier still load: their values build the first Layer Labels table.
        public string RowLayer { get; set; } = "C-PROP-LINE";
        public string ClLayer { get; set; } = "CL";
        public string EopLayer { get; set; } = "V-ROAD-CURB";
        public string RowText { get; set; } = "ROW";
        public string ClText { get; set; } = "C/L";
        public string EopText { get; set; } = "EOP";
        public bool UnlayeredPolygonsAsEop { get; set; } = false;

        // "LAYER=TEXT|DRAWING; ..." -> rows. Rows with no layer or no label text are skipped;
        // no DRAWING = Current Drawing.
        public static List<(string Layer, string Text, string Drawing)> ParseLayerLabels(string text)
        {
            var rows = new List<(string Layer, string Text, string Drawing)>();
            foreach (string entry in (text ?? "").Split(';'))
            {
                int eq = entry.IndexOf('=');
                if (eq <= 0) continue;
                string layer = entry.Substring(0, eq).Trim();
                string rest = entry.Substring(eq + 1);
                int bar = rest.LastIndexOf('|');
                string label = (bar < 0 ? rest : rest.Substring(0, bar)).Trim();
                string drawing = bar < 0 ? "" : rest.Substring(bar + 1).Trim();
                if (drawing.Length == 0) drawing = CurrentDrawing;
                if (layer.Length > 0 && label.Length > 0) rows.Add((layer, label, drawing));
            }
            return rows;
        }

        // ---------- Format ----------
        double _height = 0.08;
        [Category("3. Format"), DisplayName("Text Height"), Description("Paper-space text height.")]
        public double TextHeight { get => _height; set => _height = Math.Max(0.001, value); }

        [Category("3. Format"), DisplayName("Font Name"), Description("Font applied to the label text.")]
        public string FontName { get; set; } = "Arial";

        [Category("3. Format"), DisplayName("All Caps"), Description("Force labels to upper case.")]
        public bool AllCaps { get; set; } = true;

        [Category("3. Format"), DisplayName("Flip Bias"), Description("True = reverse the pick-direction orientation rule.")]
        public bool FlipBias { get; set; } = true;

        [Category("3. Format"), DisplayName("Use Mask"), Description("Background mask behind the label.")]
        public bool UseMask { get; set; } = true;

        double _mask = 1.25;
        [Category("3. Format"), DisplayName("Mask Scale"), Description("Mask border offset factor (1.0 to 5.0).")]
        public double MaskScale { get => _mask; set => _mask = Math.Clamp(value, 1.0, 5.0); }

        // ---------- Help (AUTOLABEL part - preset/export help is added by the menu) ----------
        const string Help =
            "AUTO LABEL - Paper-space line labels (C/L, ROW, EOP or any layer you list)\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   AUTOLABEL           - Run the labeler\r\n" +
            "   AUTOLABELSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Places a rotated MText label in paper space wherever your picked label line\r\n" +
            "   crosses a line on one of the layers in the Layer Labels table. The label is\r\n" +
            "   that layer's label text. Each label is centered on the line, runs parallel\r\n" +
            "   to it, and has a background mask so the line breaks behind it.\r\n" +
            "\r\n" +
            "LAYER LABELS TABLE:\r\n" +
            "   Click Assign Labels next to Layer Labels. Each row is a layer, the text\r\n" +
            "   its lines are labeled with, and the Drawing the layer is in:\r\n" +
            "   Current Drawing (linework drawn in this drawing) or one of the Xref\r\n" +
            "   Prefixes (e.g. xExisting_ = loaded xrefs whose filename starts with it).\r\n" +
            "   Example: C-PROP-LINE = ROW in xExisting_, V-ROAD-CURB = EOP in Current\r\n" +
            "   Drawing. Click Add (or type in the blank row) for more rows. Several\r\n" +
            "   layers can use the same label text. Add or remove prefixes with Edit\r\n" +
            "   list... next to Xref Prefixes.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. For rows whose Drawing is an xref prefix, make sure that xref is\r\n" +
            "      attached and loaded in Model Space.\r\n" +
            "   2. Switch to a layout tab. The label line must be over an active viewport.\r\n" +
            "   3. Type AUTOLABEL and press Enter.\r\n" +
            "   4. If Prompt User is checked, answer Yes/No for Flip Bias, Use Mask and\r\n" +
            "      All Caps (press Enter to keep the setting shown). These answers apply\r\n" +
            "      to this run only. If Prompt User is unchecked, this step is skipped.\r\n" +
            "   5. Pick the first point of the label line.\r\n" +
            "   6. Pick the second point across the road. Every line crossed that is on\r\n" +
            "      a Layer Labels layer gets a label.\r\n" +
            "   7. Repeat for more label lines. Press Enter (or Esc) when finished.\r\n" +
            "      Labels already placed are kept.\r\n" +
            "\r\n" +
            "LABEL ORIENTATION:\r\n" +
            "   Reading direction follows the pick direction of the label line:\r\n" +
            "   - Picked left to right  -> labels read one way\r\n" +
            "   - Picked right to left  -> labels read the opposite way\r\n" +
            "   If labels come out backwards, pick in the other direction or toggle Flip Bias.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Lines are found by layer and drawing (the Layer Labels table). Xref\r\n" +
            "     layer names (xref|layer) are handled automatically.\r\n" +
            "   - MPolygon and proxy boundaries on those layers are labeled too. Fill in\r\n" +
            "     Unlayered Polygon Label (e.g. EOP) to also label closed boundaries on\r\n" +
            "     other layers with that text.\r\n" +
            "   - Label Layer must already exist; otherwise labels go on the current layer.\r\n" +
            "   - Text Height is in paper-space units (e.g. 0.08).\r\n" +
            "   - The label line picks are always required - they decide where labels go.\r\n" +
            "     Prompt User only controls the Yes/No option questions.\r\n";
    }
}
