// RWLABEL - Paper-space line labels (C/L, ROW, EOP)
// C# (AutoCAD .NET) conversion of "TECO Auto Label V5" KHA script.
// Target: Civil 3D / AutoCAD 2026 (.NET 8). References: AcCoreMgd.dll, AcDbMgd.dll, AcMgd.dll (Copy Local = False)
//
// Companion to RWEOP. Instead of dimensioning, it places a rotated MText label in paper space
// wherever your picked "label line" crosses a target line. The label is centered on the line,
// runs parallel to it (reading direction follows the pick direction of the label line), and has
// a background mask so the line breaks behind it.
//
// HOW TO USE:
//   1. NETLOAD the DLL, switch to a layout tab, type RWLABEL.
//      If Prompt User is checked in RWLABELSETTINGS, answer Flip Bias / Use Mask / All Caps
//      (Enter keeps the setting). Unchecked = skips straight to picking.
//   2. Pick two points across the road. Every CL / C-PROP-LINE / V-ROAD-CURB line crossed gets a label.
//   3. Repeat for another label line. Press Enter when finished.
//
// COMPLIANCE NOTES:
//   - Reads linework from loaded xrefs whose filename starts with XrefPrefix, including nested blocks.
//   - MPolygon and proxy boundaries on target layers are read through Entity.Explode (same method as RWEOP).
//
//   Ask For Preset on (RWLABELSETTINGS): the command line first asks for a saved preset name to
//   run with (Enter = Skip, use the current settings; ? = list presets). Used for that run only.
//
// This one file holds the RWLABEL command, the RWLABELSETTINGS command and the options unique
// to RWLABEL (RwLabelSettings class at the bottom). The settings window, Prompt Defaults,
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

[assembly: CommandClass(typeof(KHARibbon.RwLabelCommand))]

namespace KHARibbon
{
    public class RwLabelCommand
    {
        // --------------- SETTINGS (edit with RWLABELSETTINGS) ---------------
        // Set at the start of each run by ForRun (current settings, or the preset picked
        // with Ask For Preset - this run only, nothing is saved).
        static RwLabelSettings S = RwLabelSettings.Current;
        static string presetUsed = "";
        static string RowLayer => S.RowLayer;
        static string ClLayer => S.ClLayer;
        static string EopLayer => S.EopLayer;
        static string RowText => S.RowText;
        static string ClText => S.ClText;
        static string EopText => S.EopText;
        static string LabelLayer => S.LabelLayer;
        static string XrefPrefix => S.XrefPrefix;
        static double TextHeight => S.TextHeight;
        static string FontName => S.FontName;
        // Per-run values: start from the settings, may be changed by the Prompt User questions.
        static bool AllCaps, FlipBias, UseMask;
        static double MaskScale => S.MaskScale;
        static bool UnlayeredPolygonsAsEop => S.UnlayeredPolygonsAsEop;
        // --------------------------------------------------------------------



        // Opens the universal settings window with the RWLABEL options
        [CommandMethod("RWLABELSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<RwLabelSettings>();

        [CommandMethod("RWLABEL")]
        public void RwLabel()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            S = RwLabelSettings.ForRun(doc.Editor, out presetUsed, out bool cancelled);
            if (cancelled) { doc.Editor.WriteMessage("\nRWLABEL canceled.\n"); return; }
            AllCaps = S.AllCaps;
            FlipBias = S.FlipBias;
            UseMask = S.UseMask;

            if (S.PromptUser)
            {
                bool? v;
                if ((v = AskYesNo(doc.Editor, "Flip Bias (reverse label reading direction)?", FlipBias)) == null) { doc.Editor.WriteMessage("\nRWLABEL canceled.\n"); return; }
                FlipBias = v.Value;
                if ((v = AskYesNo(doc.Editor, "Use background mask?", UseMask)) == null) { doc.Editor.WriteMessage("\nRWLABEL canceled.\n"); return; }
                UseMask = v.Value;
                if ((v = AskYesNo(doc.Editor, "All caps?", AllCaps)) == null) { doc.Editor.WriteMessage("\nRWLABEL canceled.\n"); return; }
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

        private static string KeyOf(string lay) =>
            OnLayer(lay, RowLayer) ? "RW" : OnLayer(lay, ClLayer) ? "CL" :
            OnLayer(lay, EopLayer) ? "EOP" : null;

        private string Run(Document doc)
        {
            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (db.TileMode)
                return "Run RWLABEL from a layout tab (paper space).";
            if (Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) != 1)
                ed.SwitchToPaperSpace();

            var wcsCurves = new List<Tuple<Curve, string>>();
            int placed = 0, rowCount = 0, clCount = 0, eopCount = 0, passes = 0;
            string note = "";

            using (doc.LockDocument())
            {
                try
                {
                    // ======================= 1. COLLECT LINEWORK FROM XREFS =======================
                    int xrefs = 0, polygonSources = 0, unreadable = 0;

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

                        void ScanBlock(BlockTableRecord record, Matrix3d xf, string inheritedLayer, HashSet<ObjectId> active)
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
                                    string key = KeyOf(layer);

                                    if (ent is BlockReference nested)
                                    {
                                        var childRecord = (BlockTableRecord)tr.GetObject(nested.BlockTableRecord, OpenMode.ForRead);
                                        if (childRecord.IsFromExternalReference && childRecord.IsUnloaded) continue;
                                        ScanBlock(childRecord, xf * nested.BlockTransform, layer, active);
                                        continue;
                                    }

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
                                    if (key == null && !UnlayeredPolygonsAsEop) continue;

                                    var parts = new DBObjectCollection();
                                    try { ent.Explode(parts); } catch { }

                                    var found = new List<Tuple<Curve, string>>();
                                    string boundaryKey = key ?? "EOP";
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

                        var ms = (BlockTableRecord)tr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                        foreach (ObjectId id in ms)
                        {
                            var br = tr.GetObject(id, OpenMode.ForRead) as BlockReference;
                            if (br == null) continue;
                            var btr = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                            if (!btr.IsFromExternalReference || btr.IsUnloaded) continue;
                            string fname = System.IO.Path.GetFileName(btr.PathName ?? "");
                            if (!fname.StartsWith(XrefPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                            xrefs++;
                            ScanBlock(btr, br.BlockTransform, br.Layer, new HashSet<ObjectId>());
                        }
                        tr.Commit();
                    }

                    if (xrefs == 0)
                        return "No loaded xref with a filename starting \"" + XrefPrefix + "\" found in Model Space.";
                    if (wcsCurves.Count == 0)
                        return "No linework found on " + ClLayer + ", " + RowLayer + " or " + EopLayer + " in the xrefs.";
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
                                ed.WriteMessage("\nLabel line did not cross any " + ClLayer + ", " + RowLayer + " or " + EopLayer + " lines.");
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

                                string txt = h.Item4 == "RW" ? RowText : h.Item4 == "CL" ? ClText : EopText;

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
                                if (h.Item4 == "RW") rowCount++;
                                else if (h.Item4 == "CL") clCount++;
                                else eopCount++;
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
                    return "RWLABEL: " + placed + " label(s) placed in " + passes + " pass(es) - " +
                           rowCount + " " + RowText + ", " + clCount + " " + ClText + ", " + eopCount + " " + EopText + "." +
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
    //  OPTIONS UNIQUE TO RWLABEL  (shown in the RWLABELSETTINGS window)
    // =====================================================================
    public class RwLabelSettings : KhaSettingsBase<RwLabelSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "RWLABEL";
        [JsonIgnore] public override string FileKey => "RwLabel";
        [JsonIgnore] public override string WindowTitle => "R/W Label Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 600;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask Flip Bias, Use Mask and All Caps at the start of each run (Enter keeps the setting). Unchecked = go straight to picking label lines using these settings."
                : null;

        // Old RWLABEL default was Prompt User off - keep it.
        public RwLabelSettings() { PromptUser = false; }

        // ---------- Layers ----------
        [Category("1. Layers"), DisplayName("R/W Layer"), Description("Layer of right-of-way lines.")]
        public string RowLayer { get; set; } = "C-PROP-LINE";

        [Category("1. Layers"), DisplayName("C/L Layer"), Description("Layer of centerlines.")]
        public string ClLayer { get; set; } = "CL";

        [Category("1. Layers"), DisplayName("EOP Layer"), Description("Layer of edge of pavement.")]
        public string EopLayer { get; set; } = "V-ROAD-CURB";

        [Category("1. Layers"), DisplayName("Label Layer"), Description("Blank = current layer; otherwise the layer must already exist.")]
        public string LabelLayer { get; set; } = "TEXT";

        [Category("1. Layers"), DisplayName("Xref Prefix"), Description("Prefix of xrefs to search.")]
        public string XrefPrefix { get; set; } = "xExisting_";

        [Category("1. Layers"), DisplayName("Unlayered Polygons As EOP"), Description("True = closed MPolygon/proxy boundaries on other layers count as EOP (RWEOP behavior).")]
        public bool UnlayeredPolygonsAsEop { get; set; } = false;

        // ---------- Label text ----------
        [Category("2. Label Text"), DisplayName("R/W Text"), Description("Label text for right-of-way lines.")]
        public string RowText { get; set; } = "ROW";

        [Category("2. Label Text"), DisplayName("C/L Text"), Description("Change to \"CL\" if you prefer no slash.")]
        public string ClText { get; set; } = "C/L";

        [Category("2. Label Text"), DisplayName("EOP Text"), Description("Label text for edge of pavement.")]
        public string EopText { get; set; } = "EOP";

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

        // ---------- Help (RWLABEL part - preset/export help is added by the menu) ----------
        const string Help =
            "R/W LABEL - Paper-space line labels (C/L, ROW, EOP)\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   RWLABEL           - Run the labeler\r\n" +
            "   RWLABELSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Places a rotated MText label in paper space wherever your picked label line\r\n" +
            "   crosses a R/W, C/L or EOP line. Each label is centered on the line, runs\r\n" +
            "   parallel to it, and has a background mask so the line breaks behind it.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Make sure the base xref (filename starting with the Xref Prefix setting)\r\n" +
            "      is attached and loaded in Model Space.\r\n" +
            "   2. Switch to a layout tab. The label line must be over an active viewport.\r\n" +
            "   3. Type RWLABEL and press Enter.\r\n" +
            "   4. If Prompt User is checked, answer Yes/No for Flip Bias, Use Mask and\r\n" +
            "      All Caps (press Enter to keep the setting shown). These answers apply\r\n" +
            "      to this run only. If Prompt User is unchecked, this step is skipped.\r\n" +
            "   5. Pick the first point of the label line.\r\n" +
            "   6. Pick the second point across the road. Every R/W, C/L and EOP line\r\n" +
            "      crossed gets a label.\r\n" +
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
            "   - Lines are found by layer (R/W Layer, C/L Layer, EOP Layer). Xref layer\r\n" +
            "     prefixes (xref|layer) are handled automatically.\r\n" +
            "   - MPolygon and proxy boundaries on the target layers are labeled too.\r\n" +
            "     Turn on Unlayered Polygons As EOP to treat closed boundaries on other\r\n" +
            "     layers as EOP.\r\n" +
            "   - Label Layer must already exist; otherwise labels go on the current layer.\r\n" +
            "   - Text Height is in paper-space units (e.g. 0.08).\r\n" +
            "   - The label line picks are always required - they decide where labels go.\r\n" +
            "     Prompt User only controls the Yes/No option questions.\r\n";
    }
}
