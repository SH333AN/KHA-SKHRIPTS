// TEXTFLIP - Fix upside-down / wrong-way text in paper space
// C# (AutoCAD .NET) conversion of the TEXTFLIP KHA script.
//
// READING RULE:
//   - Text must read left to right (no upside-down text).
//   - Vertical text reads the way Vertical Text Reads is set (TEXTFLIPSETTINGS):
//       Top To Bottom (default) - flips 90 deg up to (but not including) 270 deg.
//       Bottom To Top           - flips above 90 deg up to and including 270 deg.
//   - Text on Exclude Layers is never auto-corrected (auto / whole page).
//     Manual mode ignores the list and flips everything selected.
//
// HOW TO USE:
//   1. Run from a layout tab.
//   2. MANUAL MODE - select objects (or pre-select): EVERY text item is flipped 180 deg.
//   3. AUTO MODE   - press Enter ONCE, then select: only wrong-way text is flipped.
//      WHOLE PAGE  - press Enter TWICE: checks the whole layout, flips only wrong-way text.
//   4. Use UNDO if you don't like the result.
//   Prompt User off (TEXTFLIPSETTINGS): no prompts - runs WHOLE PAGE auto-correct
//   (pre-selected objects are still flipped in manual mode).
//   Ask For Preset on (TEXTFLIPSETTINGS): the command line first asks for a saved preset
//   name to run with (Enter = Skip, use the current settings; ? = list presets).
//   The preset is used for that run only.
//
// This one file holds the TEXTFLIP command, the TEXTFLIPSETTINGS command and the
// options unique to TEXTFLIP (TextFlipSettings class at the bottom). The settings window,
// Prompt Defaults, presets and Excel export/import come from KhaSettingsMenu.cs and
// KhaSettingsBase.cs.

#nullable disable

using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using System.ComponentModel;
using System.Linq;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using DbMText = Autodesk.AutoCAD.DatabaseServices.MText;
using DbObject = Autodesk.AutoCAD.DatabaseServices.DBObject;

[assembly: CommandClass(typeof(KHARibbon.TextFlipCommand))]

namespace KHARibbon
{
    public class TextFlipCommand
    {
        // Opens the universal settings window with the TEXTFLIP options
        [CommandMethod("TEXTFLIPSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<TextFlipSettings>();

        [CommandMethod("TEXTFLIP", CommandFlags.Modal | CommandFlags.UsePickSet)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            string result;
            try { result = Execute(doc); }
            catch (System.Exception ex) { result = "TEXTFLIP error: " + ex.Message; }
            if (!string.IsNullOrEmpty(result)) doc.Editor.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with TEXTFLIPSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            TextFlipSettings S = TextFlipSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "TEXTFLIP cancelled.";

            bool   AllLayouts        = S.AllLayouts;
            bool   IncludeDimensions = S.IncludeDimensions;
            bool   IncludeMLeaders   = S.IncludeMLeaders;
            bool   IncludeAttributes = S.IncludeAttributes;
            bool   SkipLockedLayers  = S.SkipLockedLayers;
            double ToleranceDeg      = S.ToleranceDeg;
            bool   JustifyMLeaders   = S.JustifyMLeaders;
            bool   PromptUser        = S.PromptUser;
            bool   TopToBottom       = S.VerticalDirection == VerticalReadDirection.TopToBottom;
            string ExcludeLayers     = S.ExcludeLayers ?? "";
            // ------------------------------------------------------------------------

            var db = doc.Database;
            var ed = doc.Editor;

            if (db.TileMode)
                return "Run TEXTFLIP from a layout tab (paper space).";
            if (Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) != 1)
                ed.SwitchToPaperSpace();

            double TwoPi = 2 * Math.PI;
            double tol = ToleranceDeg * Math.PI / 180.0;

            Func<double, double> Norm = a => { a = a % TwoPi; if (a < 0) a += TwoPi; return a; };
            Func<double, bool> NeedsFlip = a =>
            {
                a = Norm(a);
                if (TopToBottom)
                    // keep 270 (reads down); flip 90 (reads up) and upside-down text
                    return a >= Math.PI / 2 - tol && a < 1.5 * Math.PI - tol;
                // Bottom to top: keep 90 (reads up); flip 270 (reads down) and upside-down text
                return a > Math.PI / 2 + tol && a <= 1.5 * Math.PI + tol;
            };
            Func<double, double, double> AngDiff = (a, b) =>
            {
                double d = Math.Abs(Norm(a) - Norm(b));
                return d > Math.PI ? TwoPi - d : d;
            };

            string autoScope = "";
            int checkedCount = 0, txtFixed = 0, mtFixed = 0, dimFixed = 0, mlFixed = 0, attFixed = 0, mlJustified = 0;
            int lockedSkipped = 0, mirroredSkipped = 0, failed = 0, excludedSkipped = 0;

            // ---- Exclude Layers: comma list with * and ? wildcards (not case-sensitive) ----
            var excludePatterns = new List<Regex>();
            foreach (string raw in ExcludeLayers.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string pat = raw.Trim();
                if (pat.Length == 0) continue;
                excludePatterns.Add(new Regex("^" + Regex.Escape(pat).Replace("\\*", ".*").Replace("\\?", ".") + "$",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant));
            }
            Func<string, bool> IsExcluded = layer =>
            {
                if (excludePatterns.Count == 0 || string.IsNullOrEmpty(layer)) return false;
                foreach (var rx in excludePatterns)
                    if (rx.IsMatch(layer)) return true;
                return false;
            };

            // ---- reads the angle the dimension text is actually drawn at ----
            Func<Dimension, double?> DimTextAngle = d =>
            {
                var parts = new DBObjectCollection();
                try { d.Explode(parts); } catch { return null; }
                double? r = null;
                foreach (DbObject o in parts)
                {
                    if (r == null)
                    {
                        if (o is DbMText m) r = Math.Atan2(m.Direction.Y, m.Direction.X);
                        else if (o is DBText t) r = t.Rotation;
                    }
                    o.Dispose();
                }
                return r;
            };

            // ---- spin an entity 180 deg about the center of its text box ----
            Action<DbEntity, Point3d> Spin = (ent, fallback) =>
            {
                Point3d c = fallback;
                try
                {
                    var ext = ent.GeometricExtents;
                    c = new Point3d((ext.MinPoint.X + ext.MaxPoint.X) / 2, (ext.MinPoint.Y + ext.MaxPoint.Y) / 2, fallback.Z);
                }
                catch { }
                ent.TransformBy(Matrix3d.Rotation(Math.PI, Vector3d.ZAxis, c));
            };

            // ---- MText attachment helpers (used by MLeader justification) ----
            Func<AttachmentPoint, double> HorizFrac = ap =>
            {
                switch (ap)
                {
                    case AttachmentPoint.TopCenter: case AttachmentPoint.MiddleCenter:
                    case AttachmentPoint.BottomCenter: case AttachmentPoint.BaseCenter: return 0.5;
                    case AttachmentPoint.TopRight: case AttachmentPoint.MiddleRight:
                    case AttachmentPoint.BottomRight: case AttachmentPoint.BaseRight: return 1.0;
                    default: return 0.0;
                }
            };
            Func<AttachmentPoint, double> VertFrac = ap =>
            {
                switch (ap)
                {
                    case AttachmentPoint.MiddleLeft: case AttachmentPoint.MiddleCenter: case AttachmentPoint.MiddleRight: return 0.5;
                    case AttachmentPoint.BottomLeft: case AttachmentPoint.BottomCenter: case AttachmentPoint.BottomRight:
                    case AttachmentPoint.BaseLeft: case AttachmentPoint.BaseCenter: case AttachmentPoint.BaseRight: return 1.0;
                    default: return 0.0;
                }
            };
            Func<AttachmentPoint, bool, AttachmentPoint> SetHoriz = (ap, left) =>
            {
                switch (ap)
                {
                    case AttachmentPoint.MiddleLeft: case AttachmentPoint.MiddleCenter: case AttachmentPoint.MiddleRight:
                        return left ? AttachmentPoint.MiddleLeft : AttachmentPoint.MiddleRight;
                    case AttachmentPoint.BottomLeft: case AttachmentPoint.BottomCenter: case AttachmentPoint.BottomRight:
                        return left ? AttachmentPoint.BottomLeft : AttachmentPoint.BottomRight;
                    case AttachmentPoint.BaseLeft: case AttachmentPoint.BaseCenter: case AttachmentPoint.BaseRight:
                        return left ? AttachmentPoint.BaseLeft : AttachmentPoint.BaseRight;
                    default:
                        return left ? AttachmentPoint.TopLeft : AttachmentPoint.TopRight;
                }
            };
            // removes inline paragraph alignment codes (\pql; \pqr; \pqc; \pxqr; etc.)
            Func<string, string> StripParaAlign = s =>
            {
                if (string.IsNullOrEmpty(s)) return s;
                return Regex.Replace(s, @"\\p([^;]*);", mm =>
                {
                    string inner = mm.Groups[1].Value;
                    string cleaned = Regex.Replace(inner, @",?q[lcrjd]", "");
                    cleaned = cleaned.TrimStart(',');
                    if (cleaned == inner) return mm.Value;
                    if (cleaned == "" || cleaned == "x") return "";
                    return "\\p" + cleaned + ";";
                });
            };

            using (doc.LockDocument())
            using (var tr = db.TransactionManager.StartTransaction())
            {
                // ======================= 1. GATHER OBJECTS =======================
                var ids = new List<ObjectId>();
                bool manual = false;

                var implied = ed.SelectImplied();
                if (implied.Status == PromptStatus.OK && implied.Value != null && implied.Value.Count > 0)
                {
                    ids.AddRange(implied.Value.GetObjectIds());
                    manual = true;
                }

                if (!manual && !PromptUser)
                {
                    // Prompt User off: no selection prompts - go straight to whole-page auto-correct.
                    autoScope = "page";
                    ed.WriteMessage("\nPrompt User is off - running WHOLE PAGE auto-correct" +
                        (AllLayouts ? " on all layouts." : " on the current layout."));
                }
                else if (!manual)
                {
                    var pso = new PromptSelectionOptions
                    { MessageForAdding = "\nSelect text to FLIP ALL (ignores reading rule) <Enter = auto-correct>: " };
                    var sel = ed.GetSelection(pso);
                    if (sel.Status == PromptStatus.Cancel) return "TEXTFLIP cancelled.";
                    if (sel.Status == PromptStatus.OK && sel.Value.Count > 0)
                    {
                        ids.AddRange(sel.Value.GetObjectIds());
                        manual = true;
                    }
                    else
                    {
                        var pso2 = new PromptSelectionOptions
                        { MessageForAdding = "\nSelect text to AUTO-CORRECT (wrong-way only) <Enter = whole page>: " };
                        var sel2 = ed.GetSelection(pso2);
                        if (sel2.Status == PromptStatus.Cancel) return "TEXTFLIP cancelled.";
                        if (sel2.Status == PromptStatus.OK && sel2.Value.Count > 0)
                        {
                            ids.AddRange(sel2.Value.GetObjectIds());
                            autoScope = "selection";
                        }
                        else autoScope = "page";
                    }
                }

                if (autoScope == "page")
                {
                    var spaces = new List<ObjectId>();
                    if (AllLayouts)
                    {
                        var layouts = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                        foreach (DBDictionaryEntry de in layouts)
                        {
                            var lo = (Layout)tr.GetObject(de.Value, OpenMode.ForRead);
                            if (!lo.ModelType) spaces.Add(lo.BlockTableRecordId);
                        }
                    }
                    else spaces.Add(db.CurrentSpaceId);

                    foreach (var sid in spaces)
                    {
                        var btr = (BlockTableRecord)tr.GetObject(sid, OpenMode.ForRead);
                        foreach (ObjectId id in btr) ids.Add(id);
                    }
                }

                var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                Func<string, bool> IsLocked = name =>
                {
                    if (!lt.Has(name)) return false;
                    var ltr = (LayerTableRecord)tr.GetObject(lt[name], OpenMode.ForRead);
                    return ltr.IsLocked;
                };

                // ---- single-line text and attributes ----
                Func<DBText, bool> FixDBText = t =>
                {
                    if (t.Normal.Z < 0.999 || t.IsMirroredInX || t.IsMirroredInY) { mirroredSkipped++; return false; }
                    if (!NeedsFlip(t.Rotation)) return false;
                    Spin(t, t.Position);
                    return true;
                };

                // ---- justify MLeader text toward its leader ----
                Func<ObjectId, MLeader, bool> JustifyML = (lid, l) =>
                {
                    if (!IncludeMLeaders || !JustifyMLeaders) return false;
                    if (l.ContentType != ContentType.MTextContent) return false;
                    try { if (l.TextAttachmentDirection == TextAttachmentDirection.AttachmentVertical) return false; } catch { }

                    var m = l.MText;
                    if (m == null) return false;
                    try
                    {
                        Vector3d dir = m.Direction;
                        if (dir.Length < 1e-9) dir = Vector3d.XAxis;
                        dir = dir.GetNormal();
                        Vector3d up = Vector3d.ZAxis.CrossProduct(dir).GetNormal();
                        double w = m.ActualWidth, h = m.ActualHeight;

                        Point3d c = m.Location
                                    + dir * ((0.5 - HorizFrac(m.Attachment)) * w)
                                    + up * ((VertFrac(m.Attachment) - 0.5) * h);

                        int leftCount = 0, rightCount = 0;
                        foreach (object li in l.GetLeaderIndexes())
                        {
                            foreach (object lli in l.GetLeaderLineIndexes((int)li))
                            {
                                Point3d p;
                                try { p = l.GetLastVertex((int)lli); } catch { continue; }
                                double s = (p - c).DotProduct(dir);
                                if (s < -1e-6) leftCount++;
                                else if (s > 1e-6) rightCount++;
                            }
                        }

                        if ((leftCount == 0) == (rightCount == 0)) return false;
                        bool left = leftCount > 0;

                        var wantAlign = left ? TextAlignmentType.LeftAlignment : TextAlignmentType.RightAlignment;
                        var wantAp = SetHoriz(m.Attachment, left);
                        string newContents = StripParaAlign(m.Contents);

                        bool alignOk = false;
                        try { alignOk = l.TextAlignmentType == wantAlign; } catch { }
                        if (alignOk && m.Attachment == wantAp && newContents == m.Contents) return false;

                        tr.GetObject(lid, OpenMode.ForWrite, false, true);
                        try { l.TextAlignmentType = wantAlign; } catch { }

                        if (m.Attachment != wantAp)
                        {
                            Point3d loc = m.Location + dir * ((HorizFrac(wantAp) - HorizFrac(m.Attachment)) * w);
                            m.Attachment = wantAp;
                            m.Location = loc;
                        }
                        if (newContents != m.Contents) m.Contents = newContents;
                        l.MText = m;
                        return true;
                    }
                    finally { m.Dispose(); }
                };

                // ======================= MANUAL MODE: FLIP EVERYTHING SELECTED =======================
                if (manual)
                {
                    int mFlipped = 0, mLocked = 0, mFailed = 0, mOther = 0, mJustified = 0;

                    foreach (var id in ids)
                    {
                        if (id.IsErased) continue;
                        var ent = tr.GetObject(id, OpenMode.ForRead) as DbEntity;
                        if (ent == null || ent is Viewport) { mOther++; continue; }
                        if (SkipLockedLayers && IsLocked(ent.Layer) && !(ent is BlockReference)) { mLocked++; continue; }

                        try
                        {
                            if (ent is DBText)
                            {
                                var t0 = (DBText)tr.GetObject(id, OpenMode.ForWrite, false, true);
                                Spin(t0, t0.Position);
                                mFlipped++;
                            }
                            else if (ent is DbMText)
                            {
                                var m0 = (DbMText)tr.GetObject(id, OpenMode.ForWrite, false, true);
                                Spin(m0, m0.Location);
                                mFlipped++;
                            }
                            else if (ent is Dimension)
                            {
                                var d0 = (Dimension)tr.GetObject(id, OpenMode.ForWrite, false, true);
                                double? cur = DimTextAngle(d0);
                                if (cur == null) { mFailed++; continue; }
                                double target = Norm(cur.Value + Math.PI);
                                double original = d0.TextRotation;
                                double setVal = target < 1e-6 ? 1e-6 : target;   // 0 = "default" in AutoCAD
                                d0.TextRotation = setVal;
                                d0.RecomputeDimensionBlock(true);

                                double? chk = DimTextAngle(d0);
                                if (chk != null && AngDiff(chk.Value, target) > Math.PI / 180)
                                {
                                    double s2 = Norm(setVal - (chk.Value - target));
                                    d0.TextRotation = s2 < 1e-6 ? 1e-6 : s2;
                                    d0.RecomputeDimensionBlock(true);
                                    chk = DimTextAngle(d0);
                                }
                                if (chk == null || AngDiff(chk.Value, target) > Math.PI / 180)
                                {
                                    d0.TextRotation = original;
                                    d0.RecomputeDimensionBlock(true);
                                    mFailed++;
                                    continue;
                                }
                                mFlipped++;
                            }
                            else if (ent is MLeader)
                            {
                                var l0 = (MLeader)ent;
                                if (l0.ContentType != ContentType.MTextContent) { mOther++; continue; }
                                tr.GetObject(id, OpenMode.ForWrite, false, true);
                                var m = l0.MText;
                                if (m == null) { mFailed++; continue; }
                                m.Rotation = Norm(m.Rotation + Math.PI);
                                l0.MText = m;
                                m.Dispose();
                                mFlipped++;
                                if (JustifyML(id, l0)) mJustified++;
                            }
                            else if (ent is BlockReference)
                            {
                                var b0 = (BlockReference)ent;
                                bool any = false;
                                foreach (ObjectId aid in b0.AttributeCollection)
                                {
                                    var att = tr.GetObject(aid, OpenMode.ForRead) as AttributeReference;
                                    if (att == null || att.Invisible) continue;
                                    if (SkipLockedLayers && IsLocked(att.Layer)) { mLocked++; continue; }
                                    tr.GetObject(aid, OpenMode.ForWrite, false, true);
                                    Spin(att, att.Position);
                                    mFlipped++;
                                    any = true;
                                }
                                if (!any) mOther++;
                            }
                            else mOther++;
                        }
                        catch { mFailed++; }
                    }

                    tr.Commit();
                    ed.Regen();

                    string mm = "TEXTFLIP (MANUAL - flip all selected" +
                                (presetUsed.Length > 0 ? ", preset \"" + presetUsed + "\"" : "") +
                                "): flipped " + mFlipped + " text item(s).";
                    if (IncludeMLeaders && JustifyMLeaders) mm += " MLeaders re-justified: " + mJustified + ".";
                    if (mLocked > 0) mm += " Skipped on locked layers: " + mLocked + ".";
                    if (mOther > 0)  mm += " Non-text objects ignored: " + mOther + ".";
                    if (mFailed > 0) mm += " Could not flip: " + mFailed + ".";
                    return mm;
                }

                // ======================= 2. CHECK AND FIX (AUTO MODE) =======================
                foreach (var id in ids)
                {
                    if (id.IsErased) continue;
                    var ent = tr.GetObject(id, OpenMode.ForRead) as DbEntity;
                    if (ent == null || ent is Viewport) continue;

                    bool isText = ent is DBText || ent is DbMText ||
                                  (IncludeDimensions && (ent is RotatedDimension || ent is AlignedDimension)) ||
                                  (IncludeMLeaders && ent is MLeader) ||
                                  (IncludeAttributes && ent is BlockReference);
                    if (!isText) continue;

                    if (!(ent is BlockReference) && IsExcluded(ent.Layer)) { excludedSkipped++; continue; }

                    bool locked = IsLocked(ent.Layer);
                    if (locked && SkipLockedLayers && !(ent is BlockReference)) { lockedSkipped++; continue; }

                    try
                    {
                        // ---------- TEXT ----------
                        if (ent is DBText dbt)
                        {
                            checkedCount++;
                            if (!NeedsFlip(dbt.Rotation)) continue;
                            tr.GetObject(id, OpenMode.ForWrite, false, true);
                            if (FixDBText(dbt)) txtFixed++;
                            continue;
                        }

                        // ---------- MTEXT ----------
                        if (ent is DbMText mt)
                        {
                            checkedCount++;
                            if (mt.Normal.Z < 0.999) { mirroredSkipped++; continue; }
                            double a = Math.Atan2(mt.Direction.Y, mt.Direction.X);
                            if (!NeedsFlip(a)) continue;
                            tr.GetObject(id, OpenMode.ForWrite, false, true);
                            Spin(mt, mt.Location);
                            mtFixed++;
                            continue;
                        }

                        // ---------- DIMENSIONS ----------
                        if (ent is Dimension dim)
                        {
                            checkedCount++;
                            double? cur = DimTextAngle(dim);
                            if (cur == null) { failed++; continue; }
                            if (!NeedsFlip(cur.Value)) continue;

                            double target = Norm(cur.Value + Math.PI);
                            if (target < 1e-6) target = 1e-6;
                            double original = dim.TextRotation;

                            tr.GetObject(id, OpenMode.ForWrite, false, true);
                            dim.TextRotation = target;
                            dim.RecomputeDimensionBlock(true);

                            double? chk = DimTextAngle(dim);
                            if (chk != null && AngDiff(chk.Value, target) > Math.PI / 180)
                            {
                                double offset = chk.Value - target;
                                double s2 = Norm(target - offset);
                                if (s2 < 1e-6) s2 = 1e-6;
                                dim.TextRotation = s2;
                                dim.RecomputeDimensionBlock(true);
                                chk = DimTextAngle(dim);
                            }
                            if (chk == null || AngDiff(chk.Value, target) > Math.PI / 180)
                            {
                                dim.TextRotation = original;
                                dim.RecomputeDimensionBlock(true);
                                failed++;
                                continue;
                            }
                            dimFixed++;
                            continue;
                        }

                        // ---------- MLEADERS ----------
                        if (ent is MLeader ml)
                        {
                            if (ml.ContentType != ContentType.MTextContent) continue;
                            checkedCount++;
                            var m = ml.MText;
                            if (m != null)
                            {
                                double a = Math.Atan2(m.Direction.Y, m.Direction.X);
                                if (NeedsFlip(a))
                                {
                                    tr.GetObject(id, OpenMode.ForWrite, false, true);
                                    m.Rotation = Norm(m.Rotation + Math.PI);
                                    ml.MText = m;
                                    mlFixed++;
                                }
                                m.Dispose();
                            }
                            if (JustifyML(id, ml)) mlJustified++;
                            continue;
                        }

                        // ---------- BLOCK ATTRIBUTES ----------
                        if (ent is BlockReference br)
                        {
                            foreach (ObjectId aid in br.AttributeCollection)
                            {
                                var att = tr.GetObject(aid, OpenMode.ForRead) as AttributeReference;
                                if (att == null || att.Invisible) continue;
                                if (IsExcluded(att.Layer)) { excludedSkipped++; continue; }
                                if (SkipLockedLayers && IsLocked(att.Layer)) { lockedSkipped++; continue; }
                                checkedCount++;
                                if (att.IsMTextAttribute)
                                {
                                    if (!NeedsFlip(att.Rotation)) continue;
                                    tr.GetObject(aid, OpenMode.ForWrite, false, true);
                                    Spin(att, att.Position);
                                    attFixed++;
                                    continue;
                                }
                                if (!NeedsFlip(att.Rotation)) continue;
                                tr.GetObject(aid, OpenMode.ForWrite, false, true);
                                if (FixDBText(att)) attFixed++;
                            }
                        }
                    }
                    catch { failed++; }
                }

                tr.Commit();
            }

            ed.Regen();

            int total = txtFixed + mtFixed + dimFixed + mlFixed + attFixed;
            string msg = "TEXTFLIP (AUTO " + (autoScope == "page" ? "whole page" : "selection") +
                         ", vertical " + (TopToBottom ? "top to bottom" : "bottom to top") +
                         (presetUsed.Length > 0 ? ", preset \"" + presetUsed + "\"" : "") +
                         " - wrong-way only): checked " + checkedCount + ", flipped " + total +
                         " (TEXT " + txtFixed + ", MTEXT " + mtFixed + ", DIM " + dimFixed +
                         ", MLEADER " + mlFixed + ", ATTRIB " + attFixed + ").";
            if (IncludeMLeaders && JustifyMLeaders) msg += " MLeaders re-justified: " + mlJustified + ".";
            if (excludedSkipped > 0) msg += " Skipped on excluded layers: " + excludedSkipped + ".";
            if (lockedSkipped > 0)   msg += " Skipped on locked layers: " + lockedSkipped + ".";
            if (mirroredSkipped > 0) msg += " Skipped mirrored text: " + mirroredSkipped + ".";
            if (failed > 0)          msg += " Could not fix: " + failed + ".";
            return msg;
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO TEXTFLIP  (shown in the TEXTFLIPSETTINGS window)
    // =====================================================================
    public class TextFlipSettings : KhaSettingsBase<TextFlipSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "TEXTFLIP";
        [JsonIgnore] public override string FileKey => "TextFlip";
        [JsonIgnore] public override string WindowTitle => "Text Flipper Settings";
        [JsonIgnore] public override string HelpText => Help;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask for a selection each run (manual / auto / whole page). Unchecked = no prompts: runs WHOLE PAGE auto-correct with these settings (pre-selected objects are still flipped manually)."
                : null;

        // ---------- Scope ----------
        [Category("1. Scope"), DisplayName("All Layouts"), Description("True = with Enter, check every layout in the drawing (not just the current one).")]
        public bool AllLayouts { get; set; } = false;

        [Category("1. Scope"), DisplayName("Skip Locked Layers"), Description("False = also fix text on locked layers.")]
        public bool SkipLockedLayers { get; set; } = true;

        [Category("1. Scope"), DisplayName("Exclude Layers"), ListSetting(ItemName = "Layer"), Description("Text on these layers is skipped by auto-correct (auto and whole page). Manual mode ignores this list. Separate layers with commas, e.g. TEXT-NOTES, G-ANNO-TTLB, *|C-ANNO*. Wildcards: * = any characters, ? = one character. Not case-sensitive. Blank = no layers excluded.")]
        public string ExcludeLayers { get; set; } = "";

        // ---------- Object types ----------
        [Category("2. Object Types"), DisplayName("Include Dimensions"), Description("Check linear dimensions (rotated and aligned). The dimension text is rotated in place; the dimension itself is not moved.")]
        public bool IncludeDimensions { get; set; } = true;

        [Category("2. Object Types"), DisplayName("Include MLeaders"), Description("Check multileader text. The leader and arrow do not move. False = MLeaders are not touched at all.")]
        public bool IncludeMLeaders { get; set; } = true;

        [Category("2. Object Types"), DisplayName("Include Attributes"), Description("Check attributes inside blocks (title blocks, tags, etc.).")]
        public bool IncludeAttributes { get; set; } = false;

        // ---------- Behavior ----------
        [Category("3. Behavior"), DisplayName("Vertical Text Reads"), Description("Direction vertical text is auto-corrected to. Top To Bottom = text reads downward (rotated 270 deg) and upward text is flipped. Bottom To Top = text reads upward (rotated 90 deg) and downward text is flipped.")]
        public VerticalReadDirection VerticalDirection { get; set; } = VerticalReadDirection.TopToBottom;

        double _tol = 5;
        [Category("3. Behavior"), DisplayName("Tolerance (deg)"), Description("Angles within this much of the 90/270 boundary are treated as vertical (0 to 45).")]
        public double ToleranceDeg { get => _tol; set => _tol = Math.Clamp(value, 0, 45); }

        [Category("3. Behavior"), DisplayName("Justify MLeaders"), Description("True = justify MLeader text toward its leader (leader on left = left justify, leader on right = right justify). Only works when Include MLeaders = true.")]
        public bool JustifyMLeaders { get; set; } = true;

        // ---------- Help (TEXTFLIP part - preset/export help is added by the menu) ----------
        const string Help =
            "TEXT FLIP - Fix upside-down / wrong-way text in paper space\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   TEXTFLIP           - Run the text flipper\r\n" +
            "   TEXTFLIPSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "READING RULE:\r\n" +
            "   - Text must read left to right (no upside-down text).\r\n" +
            "   - Vertical text follows the Vertical Text Reads setting:\r\n" +
            "       Top To Bottom (default) - text reading upward (90 deg) is flipped\r\n" +
            "         so it reads downward (270 deg). Flips 90 deg up to (but not\r\n" +
            "         including) 270 deg.\r\n" +
            "       Bottom To Top - text reading downward (270 deg) is flipped so it\r\n" +
            "         reads upward (90 deg). Flips above 90 deg up to and including\r\n" +
            "         270 deg.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Switch to a layout tab (TEXTFLIP only runs in paper space).\r\n" +
            "   2. Type TEXTFLIP and press Enter, then pick one of three modes:\r\n" +
            "\r\n" +
            "      MANUAL MODE - Select objects (or pre-select them before running).\r\n" +
            "         EVERY selected text item is flipped 180 deg, ignoring the\r\n" +
            "         reading rule.\r\n" +
            "\r\n" +
            "      AUTO MODE - Press Enter ONCE, then select objects.\r\n" +
            "         Only wrong-way text in the selection is flipped.\r\n" +
            "\r\n" +
            "      WHOLE PAGE - Press Enter TWICE.\r\n" +
            "         Checks the whole layout and flips only wrong-way text.\r\n" +
            "         Turn on All Layouts to check every layout in the drawing.\r\n" +
            "\r\n" +
            "   3. A summary of what was checked and flipped prints to the command line.\r\n" +
            "\r\n" +
            "   PROMPT USER OFF: TEXTFLIP asks nothing and runs WHOLE PAGE auto-correct\r\n" +
            "   right away (every layout if All Layouts is on). Objects you pre-select\r\n" +
            "   before running are still flipped in manual mode.\r\n" +
            "\r\n" +
            "   4. Use UNDO if you don't like the result.\r\n" +
            "\r\n" +
            "WHAT GETS FLIPPED:\r\n" +
            "   - Text and MText: always.\r\n" +
            "   - Linear dimensions: when Include Dimensions is on. Only the dimension\r\n" +
            "     text rotates; the dimension itself does not move.\r\n" +
            "   - MLeaders: when Include MLeaders is on. The leader and arrow do not move.\r\n" +
            "     With Justify MLeaders on, the text is also justified toward its leader.\r\n" +
            "   - Block attributes: when Include Attributes is on.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Text on locked layers is skipped unless Skip Locked Layers is off.\r\n" +
            "   - Exclude Layers: text on any listed layer is skipped by AUTO MODE and\r\n" +
            "     WHOLE PAGE. MANUAL MODE ignores the list and flips everything you\r\n" +
            "     select. Separate layers with commas, e.g.\r\n" +
            "        TEXT-NOTES, G-ANNO-TTLB, *|C-ANNO*\r\n" +
            "     Use * for any characters and ? for one character. *|NAME matches the\r\n" +
            "     layer in any xref. Attributes are checked on their own layer.\r\n" +
            "   - Mirrored text is skipped in auto mode.\r\n" +
            "   - Tolerance (deg) treats text close to vertical (90/270) as vertical, so\r\n" +
            "     nearly-vertical text is turned to match Vertical Text Reads.\r\n" +
            "     Raise it if nearly-vertical text is flipping when it shouldn't.";
    }

    public enum VerticalReadDirection
    {
        TopToBottom = 0,
        BottomToTop = 1
    }
}
