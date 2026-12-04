// KEYVP - Key Sheet Viewport Outlines
// C# (AutoCAD .NET) conversion of the TECO KEY SHEET VIEWPORT OUTLINES (KEYVP) v7 KHA script.
//
// WHAT IT DOES (in this order):
//   STEP 1 - Makes EVERY layout whose name contains Plan Layout Filter current, one at a
//            time, and traces the outline of its plan viewport into Model Space
//            coordinates (handles scale, twist and clipped viewports).
//   STEP 2 - Keep Model Outlines on: draws the traced outlines in Model Space on Model Layer.
//   STEP 3 - Makes the Key Sheet current and projects the outlines back into Paper Space
//            through its viewport, with the sheet number label in the corner of each box.
//   STEP 4 - Draw order: Key Sheet outlines in FRONT of the labels.
//   STEP 5 - Sets the outline global width and moves the outlines to Outline Layer.
//
//   Each plan layout is made current before it is read because AutoCAD only reports
//   reliable viewport data (on/off, viewport number) for the CURRENT layout.
//
// HOW TO USE:
//   Run KEYVP from any tab. It finishes on the Key Sheet. Use UNDO if you don't like it.
//   Prompt User on (KEYVPSETTINGS): asks Yes/No for Largest Only, Keep Model Outlines,
//   Clear Existing and Add Labels (Enter keeps the setting).
//
//   Ask For Preset on (KEYVPSETTINGS): the command line first asks for a saved preset
//   name to run with (Enter = Skip, use the current settings; ? = list presets).
//   The preset is used for that run only.
//
// This one file holds the KEYVP command, the KEYVPSETTINGS command and the options
// unique to KEYVP (KeyVpSettings class at the bottom). The settings window, Prompt
// Defaults, presets and Excel export/import come from KhaSettingsMenu.cs and
// KhaSettingsBase.cs.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using AcColor = Autodesk.AutoCAD.Colors.Color;
using AcColorMethod = Autodesk.AutoCAD.Colors.ColorMethod;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using DbMText = Autodesk.AutoCAD.DatabaseServices.MText;
using DbLayout = Autodesk.AutoCAD.DatabaseServices.Layout;

[assembly: CommandClass(typeof(KHARibbon.KeyVpCommand))]

namespace KHARibbon
{
    public class KeyVpCommand
    {
        const string ScriptName = "KEYVP";
        const string AppName = "KEYVP";      // xdata tag on everything KEYVP creates

        // Opens the universal settings window with the KEYVP options
        [CommandMethod("KEYVPSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<KeyVpSettings>();

        [CommandMethod("KEYVP", CommandFlags.Modal)]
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
            // ---------------- SETTINGS (edit with KEYVPSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            KeyVpSettings S = KeyVpSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " cancelled.";
            string PlanLayoutFilter  = S.PlanLayoutFilter ?? "";
            string KeyLayoutName     = S.KeyLayoutName ?? "";
            string ViewportLayer     = (S.ViewportLayer ?? "").Trim();
            bool   LargestOnly       = S.LargestOnly;
            bool   PlanViewOnly      = S.PlanViewOnly;
            string ModelLayer        = (S.ModelLayer ?? "").Trim();
            string KeyLayer          = (S.KeyLayer ?? "").Trim();
            string OutlineLayer      = (S.OutlineLayer ?? "").Trim();
            double OutlineWidth      = S.OutlineWidth;
            string TextLayer         = (S.TextLayer ?? "").Trim();
            string TextStyleName     = (S.TextStyleName ?? "").Trim();
            short  LayerColor        = S.LayerColor;
            double LineweightMM      = S.LineweightMM;
            bool   KeepModelOutlines = S.KeepModelOutlines;
            bool   FreezeModelLayer  = S.FreezeModelLayer;
            bool   ClearExisting     = S.ClearExisting;
            bool   AddLabels         = S.AddLabels;
            bool   LabelNumberOnly   = S.LabelNumberOnly;
            KeyVpCorner LabelCorner  = S.LabelCorner;
            double TextHeight        = S.TextHeight;
            double TextInset         = S.TextInset;
            bool   BackgroundMask    = S.BackgroundMask;
            double MaskScale         = S.MaskScale;
            int    ArcSegments       = S.ArcSegments;
            bool   PromptUser        = S.PromptUser;
            // ----------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;
            var IC = StringComparison.OrdinalIgnoreCase;

            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";
            if (PlanLayoutFilter.Trim().Length == 0) return ScriptName + ": Plan Layout Filter is blank (KEYVPSETTINGS).";
            if (KeyLayoutName.Trim().Length == 0) return ScriptName + ": Key Layout Name is blank (KEYVPSETTINGS).";
            if (KeyLayer.Length == 0) return ScriptName + ": Key Layer is blank (KEYVPSETTINGS).";
            if (KeepModelOutlines && ModelLayer.Length == 0) return ScriptName + ": Model Layer is blank (KEYVPSETTINGS).";

            // ---- Optional settings prompts ----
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
                v = AskBool("Trace only the LARGEST viewport on each plan sheet?", LargestOnly);
                if (v == null) return ScriptName + " cancelled.";
                LargestOnly = v.Value;
                v = AskBool("Keep the outlines in MODEL SPACE?", KeepModelOutlines);
                if (v == null) return ScriptName + " cancelled.";
                KeepModelOutlines = v.Value;
                v = AskBool("Erase outlines from a previous KEYVP run?", ClearExisting);
                if (v == null) return ScriptName + " cancelled.";
                ClearExisting = v.Value;
                v = AskBool("Add sheet number LABELS?", AddLabels);
                if (v == null) return ScriptName + " cancelled.";
                AddLabels = v.Value;
            }

            // ---- Shared helpers ----
            Func<Point3d, Point3d> Flat = p => new Point3d(p.X, p.Y, 0);

            Func<Viewport, Matrix3d> Ms2Ps = vp =>
            {
                Matrix3d dcs2wcs =
                    Matrix3d.Rotation(-vp.TwistAngle, vp.ViewDirection, vp.ViewTarget) *
                    Matrix3d.Displacement(vp.ViewTarget - Point3d.Origin) *
                    Matrix3d.PlaneToWorld(vp.ViewDirection);
                Matrix3d dcs2ps =
                    Matrix3d.Scaling(vp.CustomScale, new Point3d(vp.CenterPoint.X, vp.CenterPoint.Y, 0)) *
                    Matrix3d.Displacement(new Vector3d(vp.CenterPoint.X - vp.ViewCenter.X,
                                                       vp.CenterPoint.Y - vp.ViewCenter.Y, 0));
                return dcs2ps * dcs2wcs.Inverse();
            };

            Func<Curve, List<Point3d>> SampleCurve = c =>
            {
                var pts = new List<Point3d>();
                int segN = Math.Max(2, ArcSegments);
                try
                {
                    if (c is Polyline pl)
                    {
                        int n = pl.NumberOfVertices;
                        int segs = pl.Closed ? n : n - 1;
                        for (int i = 0; i < n; i++)
                        {
                            pts.Add(pl.GetPoint3dAt(i));
                            if (i < segs && Math.Abs(pl.GetBulgeAt(i)) > 1e-9)
                                for (int k = 1; k < segN; k++)
                                    pts.Add(pl.GetPointAtParameter(i + (double)k / segN));
                        }
                    }
                    else
                    {
                        double s = c.StartParam, e = c.EndParam;
                        int n = segN * 4;
                        for (int k = 0; k < n; k++) pts.Add(c.GetPointAtParameter(s + (e - s) * k / n));
                    }
                }
                catch { pts.Clear(); }
                return pts;
            };

            // Returns the real (non-overall) viewports on a layout
            Func<Transaction, ObjectId, List<Viewport>> GetVps = (tr, layoutId) =>
            {
                var lo = (DbLayout)tr.GetObject(layoutId, OpenMode.ForRead);
                ObjectId overallId = ObjectId.Null;
                try
                {
                    var vpIds = lo.GetViewports();
                    if (vpIds != null && vpIds.Count > 0) overallId = vpIds[0];
                }
                catch { }

                var list = new List<Viewport>();
                var rec = (BlockTableRecord)tr.GetObject(lo.BlockTableRecordId, OpenMode.ForRead);
                foreach (ObjectId id in rec)
                {
                    if (id == overallId) continue;
                    var vv = tr.GetObject(id, OpenMode.ForRead) as Viewport;
                    if (vv == null || vv.IsErased) continue;
                    if (vv.Number == 1) continue;
                    list.Add(vv);
                }
                return list;
            };

            Func<List<Viewport>, Viewport> Largest = l =>
            {
                Viewport best = null; double a = -1;
                foreach (var x in l) { double ar = x.Width * x.Height; if (ar > a) { a = ar; best = x; } }
                return best;
            };

            // ---- Collect plan layouts and the key layout ----
            var plans = new List<(int Tab, string Name, ObjectId Id)>();
            var allLayoutIds = new List<ObjectId>();
            string keyName = "";
            ObjectId keyLayoutId = ObjectId.Null;
            int keyTab = int.MaxValue;

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var layouts = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                foreach (DBDictionaryEntry de in layouts)
                {
                    var lo = (DbLayout)tr.GetObject(de.Value, OpenMode.ForRead);
                    if (lo.ModelType) continue;
                    allLayoutIds.Add(lo.ObjectId);
                    if (lo.LayoutName.IndexOf(KeyLayoutName, IC) >= 0)
                    {
                        if (lo.TabOrder < keyTab) { keyTab = lo.TabOrder; keyLayoutId = lo.ObjectId; keyName = lo.LayoutName; }
                    }
                    else if (lo.LayoutName.IndexOf(PlanLayoutFilter, IC) >= 0)
                        plans.Add((lo.TabOrder, lo.LayoutName, lo.ObjectId));
                }
                tr.Commit();
            }

            if (keyLayoutId.IsNull) return ScriptName + ": no layout with \"" + KeyLayoutName + "\" in its name.";
            if (plans.Count == 0) return ScriptName + ": no layouts with \"" + PlanLayoutFilter + "\" in their name.";
            plans.Sort((a, b) => a.Tab.CompareTo(b.Tab));

            LayoutManager lm = LayoutManager.Current;

            // ================= STEP 1 - trace every plan sheet into Model Space coordinates =================
            var traced = new List<(string Label, List<Point3d> Pts)>();
            string msg2 = "";
            int sheets = 0;

            using (doc.LockDocument())
            {
                foreach (var plan in plans)
                {
                    try { lm.CurrentLayout = plan.Name; }
                    catch { msg2 += " Could not open \"" + plan.Name + "\"."; continue; }

                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var vps = GetVps(tr, plan.Id);
                        vps.RemoveAll(x =>
                            !(ViewportLayer.Length == 0 || x.Layer.Equals(ViewportLayer, IC)) ||
                            x.CustomScale <= 0 ||
                            (PlanViewOnly && x.ViewDirection.GetNormal().GetAngleTo(Vector3d.ZAxis) > 1e-6));

                        if (vps.Count == 0) { msg2 += " No usable viewport on \"" + plan.Name + "\"."; tr.Commit(); continue; }
                        if (LargestOnly) vps = new List<Viewport> { Largest(vps) };
                        sheets++;

                        Match m = Regex.Match(plan.Name, @"\d+");
                        string label = (LabelNumberOnly && m.Success) ? m.Value : plan.Name;

                        foreach (var vp in vps)
                        {
                            // Paper Space outline of the viewport
                            var psPts = new List<Point3d>();
                            if (vp.NonRectClipOn && !vp.NonRectClipEntityId.IsNull)
                            {
                                if (tr.GetObject(vp.NonRectClipEntityId, OpenMode.ForRead) is Curve clip)
                                    psPts = SampleCurve(clip);
                            }
                            if (psPts.Count < 3)
                            {
                                psPts.Clear();
                                double cx = vp.CenterPoint.X, cy = vp.CenterPoint.Y, hw = vp.Width / 2, hh = vp.Height / 2;
                                psPts.Add(new Point3d(cx - hw, cy - hh, 0));
                                psPts.Add(new Point3d(cx + hw, cy - hh, 0));
                                psPts.Add(new Point3d(cx + hw, cy + hh, 0));
                                psPts.Add(new Point3d(cx - hw, cy + hh, 0));
                            }
                            if (psPts.Count > 3 && psPts[0].DistanceTo(psPts[psPts.Count - 1]) < 1e-8)
                                psPts.RemoveAt(psPts.Count - 1);

                            // Paper Space -> Model Space
                            Matrix3d ps2ms = Ms2Ps(vp).Inverse();
                            var msPts = new List<Point3d>();
                            foreach (var p in psPts) msPts.Add(Flat(p.TransformBy(ps2ms)));
                            traced.Add((label, msPts));
                        }
                        tr.Commit();
                    }
                }
            }

            if (traced.Count == 0) return ScriptName + ": no plan viewports could be traced." + msg2;

            // ================= STEP 2 + 3 - draw in Model Space, then project onto the Key Sheet =================
            int msCount = 0, psCount = 0, labelCount = 0, cleared = 0, outside = 0, frozen = 0;

            using (doc.LockDocument())
            {
                lm.CurrentLayout = keyName;

                using (var tr = db.TransactionManager.StartTransaction())
                {
                    Viewport keyVp = Largest(GetVps(tr, keyLayoutId));
                    if (keyVp == null) return ScriptName + ": no viewport found on layout \"" + keyName + "\".";
                    if (keyVp.ViewDirection.GetNormal().GetAngleTo(Vector3d.ZAxis) > 1e-6)
                        msg2 += " Warning: key sheet viewport is not a plan view.";
                    Matrix3d keyMs2Ps = Ms2Ps(keyVp);

                    var keyLo = (DbLayout)tr.GetObject(keyLayoutId, OpenMode.ForRead);
                    ObjectId keyBtrId = keyLo.BlockTableRecordId;

                    // ---- Layers ----
                    int[] lwVals = { 0, 5, 9, 13, 15, 18, 20, 25, 30, 35, 40, 50, 53, 60, 70, 80, 90, 100, 106, 120, 140, 158, 200, 211 };
                    LineWeight lw = LineWeight.ByLineWeightDefault;
                    if (LineweightMM >= 0)
                    {
                        int want = (int)Math.Round(LineweightMM * 100), bestV = 0;
                        foreach (int x in lwVals) if (Math.Abs(x - want) < Math.Abs(bestV - want)) bestV = x;
                        lw = (LineWeight)bestV;
                    }

                    var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                    Func<string, ObjectId> EnsureLayer = name =>
                    {
                        if (lt.Has(name)) return lt[name];
                        SymbolUtilityServices.ValidateSymbolName(name, false);
                        if (!lt.IsWriteEnabled) lt.UpgradeOpen();
                        var ltr = new LayerTableRecord
                        {
                            Name = name,
                            Color = AcColor.FromColorIndex(AcColorMethod.ByAci, LayerColor),
                            LineWeight = lw
                        };
                        ObjectId nid = lt.Add(ltr);
                        tr.AddNewlyCreatedDBObject(ltr, true);
                        return nid;
                    };

                    ObjectId msLayerId = ObjectId.Null;
                    try
                    {
                        if (KeepModelOutlines) msLayerId = EnsureLayer(ModelLayer);
                        EnsureLayer(KeyLayer);
                        if (TextLayer.Length > 0) EnsureLayer(TextLayer);
                    }
                    catch { return ScriptName + ": one of the layer names in KEYVPSETTINGS is not valid."; }
                    string txtLayer = TextLayer.Length > 0 ? TextLayer : KeyLayer;

                    // ---- Text style for the labels ----
                    ObjectId txtStyleId = db.Textstyle;
                    if (TextStyleName.Length > 0)
                    {
                        var tst = (TextStyleTable)tr.GetObject(db.TextStyleTableId, OpenMode.ForRead);
                        if (tst.Has(TextStyleName)) txtStyleId = tst[TextStyleName];
                        else msg2 += " Text style \"" + TextStyleName + "\" not found - current text style used.";
                    }

                    double maskScale = Math.Min(5.0, Math.Max(1.0, MaskScale));
                    // Border the background mask adds on EACH side = (MaskScale - 1) x TextHeight.
                    double maskPad = BackgroundMask ? (maskScale - 1.0) * TextHeight : 0.0;

                    // ---- RegApp + tagging ----
                    var rat = (RegAppTable)tr.GetObject(db.RegAppTableId, OpenMode.ForRead);
                    if (!rat.Has(AppName))
                    {
                        rat.UpgradeOpen();
                        var ra = new RegAppTableRecord { Name = AppName };
                        rat.Add(ra);
                        tr.AddNewlyCreatedDBObject(ra, true);
                    }

                    Action<DbEntity, string> Tag = (e, lbl) =>
                    {
                        e.XData = new ResultBuffer(
                            new TypedValue((int)DxfCode.ExtendedDataRegAppName, AppName),
                            new TypedValue((int)DxfCode.ExtendedDataAsciiString, lbl));
                    };

                    Func<ObjectId, int> ClearTagged = btrId =>
                    {
                        var ids = new List<ObjectId>();
                        var rec = (BlockTableRecord)tr.GetObject(btrId, OpenMode.ForRead);
                        foreach (ObjectId id in rec)
                        {
                            if (!(tr.GetObject(id, OpenMode.ForRead) is DbEntity e)) continue;
                            ResultBuffer rb = e.GetXDataForApplication(AppName);
                            if (rb != null) { rb.Dispose(); ids.Add(id); }
                        }
                        foreach (ObjectId id in ids)
                        {
                            try { tr.GetObject(id, OpenMode.ForWrite, false, true).Erase(); }
                            catch { }
                        }
                        return ids.Count;
                    };

                    ObjectId msBtrId = SymbolUtilityServices.GetBlockModelSpaceId(db);
                    if (ClearExisting)
                        cleared = ClearTagged(keyBtrId) + ClearTagged(msBtrId);

                    var msRec = (BlockTableRecord)tr.GetObject(msBtrId, OpenMode.ForWrite);
                    var keyRec = (BlockTableRecord)tr.GetObject(keyBtrId, OpenMode.ForWrite);
                    var outlineIds = new ObjectIdCollection();     // key sheet outlines, for STEP 4 draw order

                    Func<List<Point3d>, string, Polyline> MakePoly = (pts, layer) =>
                    {
                        var pl = new Polyline();
                        pl.SetDatabaseDefaults();
                        for (int i = 0; i < pts.Count; i++)
                            pl.AddVertexAt(i, new Point2d(pts[i].X, pts[i].Y), 0, 0, 0);
                        pl.Closed = true;
                        pl.Layer = layer;
                        pl.ColorIndex = 256;
                        pl.Linetype = "ByLayer";
                        pl.LineWeight = LineWeight.ByLayer;
                        return pl;
                    };

                    // ---- STEP 2: all outlines into Model Space ----
                    if (KeepModelOutlines)
                    {
                        foreach (var t in traced)
                        {
                            var mpl = MakePoly(t.Pts, ModelLayer);
                            msRec.AppendEntity(mpl);
                            tr.AddNewlyCreatedDBObject(mpl, true);
                            Tag(mpl, t.Label);
                            msCount++;
                        }
                    }

                    // ---- STEP 3: all outlines into Paper Space through the Key Sheet viewport ----
                    double kMinX = keyVp.CenterPoint.X - keyVp.Width / 2, kMaxX = keyVp.CenterPoint.X + keyVp.Width / 2;
                    double kMinY = keyVp.CenterPoint.Y - keyVp.Height / 2, kMaxY = keyVp.CenterPoint.Y + keyVp.Height / 2;

                    double sx = (LabelCorner == KeyVpCorner.BottomRight || LabelCorner == KeyVpCorner.TopRight) ? 1 : -1;
                    double sy = (LabelCorner == KeyVpCorner.TopRight || LabelCorner == KeyVpCorner.TopLeft) ? 1 : -1;

                    foreach (var t in traced)
                    {
                        var keyPts = new List<Point3d>();
                        bool isOut = false;
                        foreach (var p in t.Pts)
                        {
                            var k = Flat(p.TransformBy(keyMs2Ps));
                            if (k.X < kMinX || k.X > kMaxX || k.Y < kMinY || k.Y > kMaxY) isOut = true;
                            keyPts.Add(k);
                        }
                        if (isOut) outside++;

                        var kpl = MakePoly(keyPts, KeyLayer);
                        keyRec.AppendEntity(kpl);
                        tr.AddNewlyCreatedDBObject(kpl, true);
                        outlineIds.Add(kpl.ObjectId);
                        Tag(kpl, t.Label);
                        psCount++;

                        if (AddLabels && t.Label != "")
                        {
                            Point3d corner = keyPts[0];
                            double bestS = double.MinValue;
                            foreach (var p in keyPts)
                            {
                                double s = sx * p.X + sy * p.Y;
                                if (s > bestS) { bestS = s; corner = p; }
                            }

                            var txt = new DbMText();
                            txt.SetDatabaseDefaults();
                            txt.Layer = txtLayer;
                            txt.ColorIndex = 256;                                   // ByLayer
                            txt.TextStyleId = txtStyleId;
                            try { txt.Annotative = AnnotativeStates.False; } catch { }
                            txt.Attachment = AttachmentPoint.MiddleCenter;
                            txt.TextHeight = TextHeight;
                            txt.Rotation = 0;
                            txt.Width = 0;                                          // Defined width 0
                            txt.LineSpacingStyle = LineSpacingStyle.AtLeast;
                            txt.LineSpaceDistance = TextHeight * 5.0 / 3.0;
                            txt.LineSpacingFactor = 1.0;
                            txt.Contents = t.Label;
                            txt.Location = new Point3d(corner.X, corner.Y, 0);      // temporary, moved below
                            keyRec.AppendEntity(txt);
                            tr.AddNewlyCreatedDBObject(txt, true);

                            if (BackgroundMask)
                            {
                                txt.BackgroundFill = true;
                                txt.UseBackgroundColor = true;
                                txt.BackgroundScaleFactor = maskScale;
                            }

                            // Middle-center point offset in from the corner by half the text size + mask border + inset
                            double halfW = TextHeight * 0.35 * Math.Max(1, t.Label.Length);
                            double halfH = TextHeight / 2.0;
                            try
                            {
                                if (txt.ActualWidth > 0) halfW = txt.ActualWidth / 2.0;
                                if (txt.ActualHeight > 0) halfH = txt.ActualHeight / 2.0;
                            }
                            catch { }
                            double offX = halfW + maskPad + TextInset;
                            double offY = halfH + maskPad + TextInset;
                            txt.Location = new Point3d(corner.X - sx * offX, corner.Y - sy * offY, 0);

                            Tag(txt, t.Label);
                            labelCount++;
                        }
                    }

                    // ---- VP-freeze the Model Space outline layer in every layout viewport ----
                    if (KeepModelOutlines && FreezeModelLayer && msCount > 0 && !msLayerId.IsNull)
                    {
                        var frz = new List<ObjectId> { msLayerId };
                        foreach (var layId in allLayoutIds)
                        {
                            var lo = (DbLayout)tr.GetObject(layId, OpenMode.ForRead);
                            var rec = (BlockTableRecord)tr.GetObject(lo.BlockTableRecordId, OpenMode.ForRead);
                            foreach (ObjectId id in rec)
                            {
                                if (!(tr.GetObject(id, OpenMode.ForRead) is Viewport vp)) continue;
                                try
                                {
                                    vp.UpgradeOpen();
                                    vp.FreezeLayersInViewport(frz.GetEnumerator());
                                    frozen++;
                                }
                                catch { }
                            }
                        }
                    }

                    // ---- STEP 4: bring the key sheet outlines in front of the labels ----
                    if (outlineIds.Count > 0)
                    {
                        try
                        {
                            var dot = (DrawOrderTable)tr.GetObject(keyRec.DrawOrderTableId, OpenMode.ForWrite);
                            dot.MoveToTop(outlineIds);
                        }
                        catch { msg2 += " Could not set draw order of the outlines."; }
                    }

                    // ---- STEP 5: set global width and move the key sheet outlines to Outline Layer ----
                    if (outlineIds.Count > 0)
                    {
                        try
                        {
                            if (OutlineLayer.Length > 0) EnsureLayer(OutlineLayer);
                            foreach (ObjectId oid in outlineIds)
                            {
                                var opl = (Polyline)tr.GetObject(oid, OpenMode.ForWrite);
                                if (OutlineWidth >= 0) opl.ConstantWidth = OutlineWidth;
                                if (OutlineLayer.Length > 0) opl.Layer = OutlineLayer;
                            }
                        }
                        catch (System.Exception ex) { msg2 += " Could not update outline width/layer: " + ex.Message; }
                    }

                    if (outside > 0)
                        msg2 += " " + outside + " outline(s) extend past the key sheet viewport - adjust its view/scale and re-run.";

                    tr.Commit();
                }
            }

            ed.SwitchToPaperSpace();
            ed.Regen();

            return ScriptName + ": " + sheets + " of " + plans.Count + " plan sheet(s) traced - " + psCount +
                   " key sheet outline(s), " + labelCount + " label(s), " + msCount + " model space outline(s)" +
                   (cleared > 0 ? ", " + cleared + " old object(s) erased" : "") +
                   (frozen > 0 ? ", " + ModelLayer + " VP-frozen in " + frozen + " viewport(s)." : ".") +
                   (presetUsed.Length > 0 ? " Preset \"" + presetUsed + "\"." : "") + msg2;
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO KEYVP  (shown in the KEYVPSETTINGS window)
    // =====================================================================
    public class KeyVpSettings : KhaSettingsBase<KeyVpSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "KEYVP";
        [JsonIgnore] public override string FileKey => "KeyVp";
        [JsonIgnore] public override string WindowTitle => "Key Sheet Outline Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowWidth => 960;
        [JsonIgnore] public override int WindowHeight => 680;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask Yes/No for Largest Only, Keep Model Outlines, Clear Existing and Add Labels each run (Enter keeps these settings). Unchecked = no prompts."
                : null;

        // Old KEYVP default was Prompt User off - keep it.
        public KeyVpSettings() { PromptUser = false; }

        // ---------- Layouts ----------
        [Category("1. Layouts"), DisplayName("Plan Layout Filter"), Description("Layouts whose name contains this text are traced (e.g. \"5 - Plan Sheet\"). Not case-sensitive.")]
        public string PlanLayoutFilter { get; set; } = "Plan Sheet";

        [Category("1. Layouts"), DisplayName("Key Layout Name"), Description("Layout whose name contains this text receives the outlines (first one in tab order).")]
        public string KeyLayoutName { get; set; } = "Key Sheet";

        // ---------- Viewports ----------
        [Category("2. Viewports"), DisplayName("Viewport Layer"), Description("Only trace plan viewports on this layer. Blank = any layer.")]
        public string ViewportLayer { get; set; } = "";

        [Category("2. Viewports"), DisplayName("Largest Only"), Description("True = only the LARGEST viewport on each plan sheet (skips profile/inset viewports). False = every viewport gets an outline.")]
        public bool LargestOnly { get; set; } = true;

        [Category("2. Viewports"), DisplayName("Plan View Only"), Description("True = skip viewports that are not looking straight down (3D/profile views).")]
        public bool PlanViewOnly { get; set; } = true;

        int _arc = 16;
        [Category("2. Viewports"), DisplayName("Arc Segments"), Description("Segments used to trace arcs on clipped (non-rectangular) viewports (2 to 256).")]
        public int ArcSegments { get => _arc; set => _arc = Math.Clamp(value, 2, 256); }

        // ---------- Outlines ----------
        [Category("3. Outlines"), DisplayName("Key Layer"), Description("Layer the Key Sheet outlines are first drawn on (created if missing).")]
        public string KeyLayer { get; set; } = "KEY-VP-OUTLINE";

        [Category("3. Outlines"), DisplayName("Outline Layer"), Description("Final layer for the Key Sheet outlines (created if missing). Blank = leave them on Key Layer.")]
        public string OutlineLayer { get; set; } = "C-ANNO";

        [Category("3. Outlines"), DisplayName("Outline Width"), Description("Global width of the Key Sheet outlines. Negative = leave as is.")]
        public double OutlineWidth { get; set; } = 0.05;

        short _color = 7;
        [Category("3. Outlines"), DisplayName("New Layer Color"), Description("ACI color (1-255) used when a new layer is created (7 = white/black).")]
        public short LayerColor { get => _color; set => _color = (short)Math.Clamp((int)value, 1, 255); }

        [Category("3. Outlines"), DisplayName("New Layer Lineweight (mm)"), Description("Lineweight in mm used when a new layer is created (rounded to the nearest standard value). -1 = Default.")]
        public double LineweightMM { get; set; } = 0.50;

        [Category("3. Outlines"), DisplayName("Clear Existing"), Description("True = erase outlines/labels from a previous KEYVP run first (only objects created by KEYVP are touched).")]
        public bool ClearExisting { get; set; } = true;

        // ---------- Model Space ----------
        [Category("4. Model Space"), DisplayName("Keep Model Outlines"), Description("True = also leave the outlines in Model Space. False = Key Sheet only.")]
        public bool KeepModelOutlines { get; set; } = false;

        [Category("4. Model Space"), DisplayName("Model Layer"), Description("Layer for the Model Space outlines (created if missing).")]
        public string ModelLayer { get; set; } = "KEY-VP-OUTLINE-MS";

        [Category("4. Model Space"), DisplayName("Freeze Model Layer"), Description("True = VP-freeze Model Layer in every layout viewport so the Model Space outlines don't double up on the key sheet or show on the plan sheets.")]
        public bool FreezeModelLayer { get; set; } = true;

        // ---------- Labels ----------
        [Category("5. Labels"), DisplayName("Add Labels"), Description("True = add a sheet number label in each box. False = outlines only.")]
        public bool AddLabels { get; set; } = true;

        [Category("5. Labels"), DisplayName("Label Number Only"), Description("True = first number in the layout name (\"5\"). False = full layout name.")]
        public bool LabelNumberOnly { get; set; } = true;

        [Category("5. Labels"), DisplayName("Label Corner"), Description("Corner of each box the label sits in.")]
        public KeyVpCorner LabelCorner { get; set; } = KeyVpCorner.BottomRight;

        [Category("5. Labels"), DisplayName("Text Layer"), Description("Layer for the labels (created if missing). Blank = same as Key Layer.")]
        public string TextLayer { get; set; } = "C-ANNO-IDEN";

        [Category("5. Labels"), DisplayName("Text Style"), Description("Text style for the labels. Blank or missing = current text style.")]
        public string TextStyleName { get; set; } = "KHA-ARIAL";

        double _height = 0.15;
        [Category("5. Labels"), DisplayName("Text Height"), Description("Paper Space text height of the labels.")]
        public double TextHeight { get => _height; set => _height = Math.Max(0.001, value); }

        [Category("5. Labels"), DisplayName("Text Inset"), Description("Extra Paper Space gap between the label's background mask and the box corner.")]
        public double TextInset { get; set; } = 0.0;

        [Category("5. Labels"), DisplayName("Background Mask"), Description("True = background mask on (uses the drawing background color).")]
        public bool BackgroundMask { get; set; } = true;

        double _mask = 1.5;
        [Category("5. Labels"), DisplayName("Mask Scale"), Description("Background mask border offset factor (1.0 to 5.0, AutoCAD default 1.5).")]
        public double MaskScale { get => _mask; set => _mask = Math.Clamp(value, 1.0, 5.0); }

        // ---------- Help (KEYVP part - preset/export help is added by the menu) ----------
        const string Help =
            "KEYVP - Key Sheet Viewport Outlines\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   KEYVP           - Draw the plan-sheet outlines on the Key Sheet\r\n" +
            "   KEYVPSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES (in this order):\r\n" +
            "   1. Opens every layout whose name contains Plan Layout Filter (e.g.\r\n" +
            "      \"5 - Plan Sheet\") one at a time and traces the outline of its plan\r\n" +
            "      viewport into Model Space coordinates (handles scale, twist and\r\n" +
            "      clipped viewports).\r\n" +
            "   2. Keep Model Outlines on: draws the outlines in Model Space on\r\n" +
            "      Model Layer.\r\n" +
            "   3. Opens the layout whose name contains Key Layout Name and projects\r\n" +
            "      the outlines into Paper Space through its viewport, with the sheet\r\n" +
            "      number label in the corner of each box.\r\n" +
            "   4. Moves the outlines in front of the labels so the label masks don't\r\n" +
            "      hide the linework.\r\n" +
            "   5. Sets the outline width to Outline Width and moves them to Outline\r\n" +
            "      Layer.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Set up the Key Sheet viewport so it shows the whole project.\r\n" +
            "   2. Type KEYVP and press Enter (from any tab).\r\n" +
            "   3. If Prompt User is on, answer the Yes/No prompts (Enter = setting).\r\n" +
            "   4. The command finishes on the Key Sheet with a summary on the command\r\n" +
            "      line. Use UNDO if you don't like the result.\r\n" +
            "\r\n" +
            "LABELS:\r\n" +
            "   MText - Text Layer, Color ByLayer, Text Style, not annotative, Middle\r\n" +
            "   center, Text Height, rotation 0, background mask (Mask Scale), placed\r\n" +
            "   in the Label Corner of each box so the mask edge sits on the corner.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Re-run any time sheets change. With Clear Existing on, only objects a\r\n" +
            "     previous KEYVP run created are erased (they carry KEYVP xdata).\r\n" +
            "   - Largest Only skips profile and inset viewports on the plan sheets.\r\n" +
            "   - If the summary says outlines extend past the Key Sheet viewport,\r\n" +
            "     adjust its view or scale and run again.\r\n" +
            "   - New Layer Color and Lineweight are only used when KEYVP creates a\r\n" +
            "     layer; existing layers are not changed.\r\n";
    }

    public enum KeyVpCorner
    {
        BottomRight = 0,
        BottomLeft = 1,
        TopRight = 2,
        TopLeft = 3
    }
}
