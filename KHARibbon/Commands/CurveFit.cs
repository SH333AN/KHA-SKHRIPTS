// CURVEFIT - Replace clustered polyline vertices with arc segments (and thin out straight runs)
// C# (AutoCAD .NET) conversion of the CURVEFIT KHA script, v2.
//
// WHAT IT DOES:
//   GIS/imported linework often draws curves as many short straight segments (lots of grips
//   bunched together). CURVEFIT walks along each polyline and replaces every stretch it can
//   with as few segments as possible:
//     - a stretch that follows a circle      -> ONE arc segment (a bulge)
//     - a stretch that is (nearly) straight  -> ONE straight segment   (Simplify Straight Runs)
//   Long gentle curves that are not a single perfect circle (spirals, compound curves, noisy
//   GIS data) become a short chain of arcs that meet end to end. Every new segment starts and
//   ends on an original vertex, so the polyline never moves more than Tolerance.
//
// HOW IT WORKS (greedy, vertex by vertex):
//   From each vertex it finds the longest arc that fits and the longest straight line that
//   fits, and keeps whichever covers more vertices, then carries on from where that ended.
//   An arc fits when:
//     - its segments are straight, no longer than Max Segment Length, and the direction changes
//       by no more than Max Turn between neighbouring segments;
//     - every vertex and every segment midpoint is within Tolerance of the arc, all turning the
//       same way (the circle is a best fit through the stretch, pinned to its two end vertices);
//     - radius is between Min Radius and Max Radius, the arc is no more than Max Sweep, and it
//       spans at least Min Segments segments.
//   A straight line fits when every vertex is within Tolerance of it and the vertices run
//   forward along it. Existing arc segments are left as they are.
//
// HOW TO USE:
//   Select polylines first or when asked, then run CURVEFIT. Use UNDO if you don't like it.
//   Prompt User on (CURVEFITSETTINGS): asks for Tolerance and Max Segment Length each run.
//   Ask For Preset on (CURVEFITSETTINGS): the command line first asks for a saved preset
//   name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the CURVEFIT command, the CURVEFITSETTINGS command and the options
// unique to CURVEFIT (CurveFitSettings class at the bottom). The settings window, Prompt
// Defaults, presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.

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

[assembly: CommandClass(typeof(KHARibbon.CurveFitCommand))]

namespace KHARibbon
{
    public class CurveFitCommand
    {
        const string ScriptName = "CURVEFIT";

        // Opens the universal settings window with the CURVEFIT options
        [CommandMethod("CURVEFITSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<CurveFitSettings>();

        [CommandMethod("CURVEFIT", CommandFlags.Modal | CommandFlags.UsePickSet)]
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
            // ---------------- SETTINGS (edit with CURVEFITSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            CurveFitSettings S = CurveFitSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " cancelled.";

            double MaxSegmentLength = S.MaxSegmentLength;
            int    MinSegments      = S.MinSegments;
            double Tolerance        = S.Tolerance;
            double MaxTurnDeg       = S.MaxTurnDeg;
            double MinRadius        = S.MinRadius;
            double MaxRadius        = S.MaxRadius;
            double MaxSweepDeg      = S.MaxSweepDeg;
            bool   SimplifyLines    = S.SimplifyStraightRuns;
            string LayerFilter      = (S.LayerFilter ?? "").Trim();
            bool   PromptUser       = S.PromptUser;
            // -------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;
            const double PI = Math.PI;

            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";
            if (MinRadius >= MaxRadius) return ScriptName + ": Min Radius must be smaller than Max Radius (CURVEFITSETTINGS).";

            // ---- Pre-selection first (prompts would clear it) ----
            var ids = new List<ObjectId>();
            PromptSelectionResult implied = ed.SelectImplied();
            if (implied.Status == PromptStatus.OK && implied.Value != null && implied.Value.Count > 0)
                ids.AddRange(implied.Value.GetObjectIds());

            // ---- Optional settings prompts ----
            if (PromptUser)
            {
                var dTol = new PromptDoubleOptions("\nArc fit tolerance <" + Tolerance + ">: ")
                { AllowNone = true, AllowNegative = false, AllowZero = false };
                PromptDoubleResult rTol = ed.GetDouble(dTol);
                if (rTol.Status == PromptStatus.Cancel) return ScriptName + " cancelled.";
                if (rTol.Status == PromptStatus.OK) Tolerance = rTol.Value;

                var dSeg = new PromptDoubleOptions("\nMax segment length in a curve <" + MaxSegmentLength + ">: ")
                { AllowNone = true, AllowNegative = false, AllowZero = false };
                PromptDoubleResult rSeg = ed.GetDouble(dSeg);
                if (rSeg.Status == PromptStatus.Cancel) return ScriptName + " cancelled.";
                if (rSeg.Status == PromptStatus.OK) MaxSegmentLength = rSeg.Value;
            }

            // ---- Select polylines (if nothing was pre-selected) ----
            if (ids.Count == 0)
            {
                var tv = new List<TypedValue> { new TypedValue((int)DxfCode.Start, "LWPOLYLINE") };
                if (LayerFilter.Length > 0) tv.Add(new TypedValue((int)DxfCode.LayerName, LayerFilter));
                var pso = new PromptSelectionOptions { MessageForAdding = "\nSelect polylines to fit arcs to: " };
                PromptSelectionResult sel = ed.GetSelection(pso, new SelectionFilter(tv.ToArray()));
                if (sel.Status != PromptStatus.OK) return ScriptName + " cancelled.";
                ids.AddRange(sel.Value.GetObjectIds());
            }

            // ---- Geometry helpers ----
            // Circle centre through three points. Shifted to a local origin first so large
            // state-plane coordinates don't lose precision. Returns false if the points are in a line.
            bool Circle3(Point2d a, Point2d b, Point2d c, out Point2d cen)
            {
                cen = Point2d.Origin;
                double bx = b.X - a.X, by = b.Y - a.Y, cx = c.X - a.X, cy = c.Y - a.Y;
                double d = 2.0 * (bx * cy - by * cx);
                if (Math.Abs(d) < 1e-12) return false;
                double b2 = bx * bx + by * by, c2 = cx * cx + cy * cy;
                cen = new Point2d(a.X + (cy * b2 - by * c2) / d, a.Y + (bx * c2 - cx * b2) / d);
                return true;
            }

            double Wrap(double ang)                                 // angle into (-PI, PI]
            {
                while (ang <= -PI) ang += 2 * PI;
                while (ang > PI) ang -= 2 * PI;
                return ang;
            }

            // Tries to fit vertices i..j with one arc that starts on P[i] and ends on P[j].
            // The centre sits on the perpendicular bisector of P[i]-P[j]; its position is the
            // median of the circles through P[i], each interior vertex and P[j] - a best fit that
            // copes with noisy GIS vertices. Returns the bulge, or double.NaN if it doesn't fit.
            double FitArc(List<Point2d> P, int i, int j)
            {
                Point2d A = P[i], B = P[j];
                Vector2d chord = B - A;
                double chordLen = chord.Length;
                if (chordLen < 1e-9) return double.NaN;
                var mid = new Point2d((A.X + B.X) / 2.0, (A.Y + B.Y) / 2.0);
                var nrm = new Vector2d(-chord.Y / chordLen, chord.X / chordLen);

                var ts = new List<double>();
                for (int k = i + 1; k < j; k++)
                    if (Circle3(A, P[k], B, out Point2d c)) ts.Add((c - mid).DotProduct(nrm));
                if (ts.Count == 0) return double.NaN;                   // all in a straight line
                ts.Sort();
                double t = ts.Count % 2 == 1 ? ts[ts.Count / 2] : (ts[ts.Count / 2 - 1] + ts[ts.Count / 2]) / 2.0;

                Point2d cen = mid + nrm * t;
                double R = cen.GetDistanceTo(A);
                if (R < MinRadius || R > MaxRadius) return double.NaN;

                double sweep = 0, sgn = 0;
                double prevA = Math.Atan2(A.Y - cen.Y, A.X - cen.X);
                for (int k = i + 1; k <= j; k++)
                {
                    // vertex on the arc
                    if (Math.Abs(cen.GetDistanceTo(P[k]) - R) > Tolerance) return double.NaN;
                    // segment midpoint on the arc too (catches runs that zig-zag across the circle)
                    var m = new Point2d((P[k - 1].X + P[k].X) / 2.0, (P[k - 1].Y + P[k].Y) / 2.0);
                    if (Math.Abs(cen.GetDistanceTo(m) - R) > Tolerance) return double.NaN;
                    // every step must turn the same way around the centre
                    double a = Math.Atan2(P[k].Y - cen.Y, P[k].X - cen.X);
                    double da = Wrap(a - prevA);
                    if (Math.Abs(da) < 1e-12) return double.NaN;
                    if (sgn == 0) sgn = Math.Sign(da);
                    else if (Math.Sign(da) != sgn) return double.NaN;
                    sweep += da;
                    prevA = a;
                }
                if (Math.Abs(sweep) > MaxSweepDeg * PI / 180.0 + 1e-9) return double.NaN;
                return Math.Tan(sweep / 4.0);                           // counter-clockwise = positive bulge
            }

            // True when every vertex between i and j is within Tolerance of the straight line
            // P[i]-P[j] and the vertices run forward along it (no doubling back).
            bool LineFits(List<Point2d> P, int i, int j)
            {
                Vector2d d = P[j] - P[i];
                double len = d.Length;
                if (len < 1e-9) return false;
                Vector2d u = d / len;
                double lastAlong = 0;
                for (int k = i + 1; k < j; k++)
                {
                    Vector2d v = P[k] - P[i];
                    double along = v.DotProduct(u);
                    double off = Math.Abs(v.X * u.Y - v.Y * u.X);
                    if (off > Tolerance) return false;
                    if (along < lastAlong - Tolerance || along > len + Tolerance) return false;
                    lastAlong = along;
                }
                return true;
            }

            // ---- Process each polyline ----
            int changedPl = 0, arcs = 0, lines = 0, removed = 0, locked = 0, skipped = 0;
            double maxTurn = MaxTurnDeg * PI / 180.0;

            using (doc.LockDocument())
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);

                foreach (ObjectId id in ids)
                {
                    if (!(tr.GetObject(id, OpenMode.ForRead) is Polyline pl)) { skipped++; continue; }
                    if (LayerFilter.Length > 0 && !pl.Layer.Equals(LayerFilter, StringComparison.OrdinalIgnoreCase)) { skipped++; continue; }
                    int n = pl.NumberOfVertices;
                    if (n < 3) continue;

                    var P = new List<Point2d>();
                    var Bul = new List<double>();
                    for (int k = 0; k < n; k++) { P.Add(pl.GetPoint2dAt(k)); Bul.Add(pl.GetBulgeAt(k)); }

                    bool Straight(int k) => Math.Abs(Bul[k]) <= 1e-9;
                    // segment k (vertex k -> k+1) can be part of an arc: straight, short, not zero length
                    bool Short(int k)
                    {
                        if (!Straight(k)) return false;
                        double len = P[k].GetDistanceTo(P[k + 1]);
                        return len > 1e-9 && len <= MaxSegmentLength;
                    }
                    // direction change between segment k-1 and segment k is gentle enough
                    bool TurnOk(int k)
                    {
                        Vector2d v1 = P[k] - P[k - 1];
                        Vector2d v2 = P[k + 1] - P[k];
                        return Math.Abs(Wrap(Math.Atan2(v2.Y, v2.X) - Math.Atan2(v1.Y, v1.X))) <= maxTurn;
                    }

                    // ---- greedy walk: keep vertex i, then jump to the end of the best arc / line ----
                    var keep = new List<(int Index, double Bulge, bool IsArc, bool IsLine)>();
                    int plArcs = 0, plLines = 0;
                    int i = 0;
                    while (i < n - 1)
                    {
                        if (!Straight(i)) { keep.Add((i, Bul[i], false, false)); i++; continue; }   // existing arc: keep

                        // longest arc from i
                        int arcEnd = -1; double arcBulge = 0;
                        if (Short(i))
                        {
                            int runEnd = i + 1;
                            while (runEnd < n - 1 && Short(runEnd) && TurnOk(runEnd)) runEnd++;
                            for (int e = runEnd; e - i >= MinSegments; e--)
                            {
                                double b = FitArc(P, i, e);
                                if (!double.IsNaN(b)) { arcEnd = e; arcBulge = b; break; }
                            }
                        }

                        // longest straight line from i
                        int lineEnd = i + 1;
                        if (SimplifyLines)
                            while (lineEnd < n - 1 && Straight(lineEnd) && LineFits(P, i, lineEnd + 1)) lineEnd++;

                        if (arcEnd > lineEnd)
                        {
                            keep.Add((i, arcBulge, true, false));
                            plArcs++;
                            i = arcEnd;
                        }
                        else
                        {
                            keep.Add((i, 0.0, false, lineEnd - i > 1));
                            if (lineEnd - i > 1) plLines++;
                            i = lineEnd;
                        }
                    }
                    keep.Add((n - 1, Bul[n - 1], false, false));                 // last vertex (closing bulge)

                    int plRemoved = n - keep.Count;
                    if (plArcs == 0 && plRemoved == 0) continue;

                    // ---- skip locked layers ----
                    if (lt.Has(pl.Layer))
                    {
                        var ltr = (LayerTableRecord)tr.GetObject(lt[pl.Layer], OpenMode.ForRead);
                        if (ltr.IsLocked) { locked++; continue; }
                    }

                    // ---- widths: each new segment runs from the start width of its first old segment
                    //      to the end width of its last old segment ----
                    var startW = new List<double>();
                    var endW = new List<double>();
                    for (int q = 0; q < keep.Count; q++)
                    {
                        int s = keep[q].Index;
                        int e = q + 1 < keep.Count ? keep[q + 1].Index : s;
                        startW.Add(pl.GetStartWidthAt(s));
                        endW.Add(pl.GetEndWidthAt(Math.Max(s, e - 1)));
                    }

                    // ---- apply: remove dropped vertices (last first), then set bulges / widths ----
                    pl.UpgradeOpen();
                    var kept = new HashSet<int>();
                    foreach (var kv in keep) kept.Add(kv.Index);
                    for (int k = n - 1; k >= 0; k--)
                        if (!kept.Contains(k)) pl.RemoveVertexAt(k);
                    for (int q = 0; q < keep.Count; q++)
                    {
                        pl.SetBulgeAt(q, keep[q].Bulge);
                        pl.SetStartWidthAt(q, startW[q]);
                        pl.SetEndWidthAt(q, endW[q]);
                    }

                    arcs += plArcs;
                    lines += plLines;
                    removed += plRemoved;
                    changedPl++;
                }
                tr.Commit();
            }

            ed.Regen();
            return ScriptName + ": " + arcs + " arc(s) created" +
                   (SimplifyLines ? ", " + lines + " straight run(s) simplified" : "") +
                   " in " + changedPl + " polyline(s), " + removed + " vertex(es) removed." +
                   (locked > 0 ? " " + locked + " polyline(s) on locked layers skipped." : "") +
                   (skipped > 0 ? " " + skipped + " object(s) skipped (not an LWPOLYLINE" + (LayerFilter.Length > 0 ? " on " + LayerFilter : "") + ")." : "") +
                   (arcs == 0 && removed == 0 ? " Nothing changed - try a larger Tolerance, Max Segment Length or Max Radius." : "") +
                   (presetUsed.Length > 0 ? " Preset \"" + presetUsed + "\"." : "");
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO CURVEFIT  (shown in the CURVEFITSETTINGS window)
    // =====================================================================
    public class CurveFitSettings : KhaSettingsBase<CurveFitSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "CURVEFIT";
        [JsonIgnore] public override string FileKey => "CurveFit";
        [JsonIgnore] public override string WindowTitle => "Curve Fit Settings";
        [JsonIgnore] public override string HelpText => Help;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask for Tolerance and Max Segment Length each run (Enter keeps the setting). Unchecked = no prompts."
                : null;

        // The KHA script default was PromptSettings = false - keep it.
        public CurveFitSettings() { PromptUser = false; }

        // ---------- Curve detection ----------
        double _seg = 25.0;
        [Category("1. Curve Detection"), DisplayName("Max Segment Length"), Description("Segments longer than this never become part of an arc. Long gentle curves need this larger than the spacing of their vertices (e.g. 25-50 ft). Drawing units.")]
        public double MaxSegmentLength { get => _seg; set => _seg = Math.Max(0.0001, value); }

        int _minSeg = 3;
        [Category("1. Curve Detection"), DisplayName("Min Segments"), Description("Fewest segments an arc must replace (2 or more).")]
        public int MinSegments { get => _minSeg; set => _minSeg = Math.Max(2, value); }

        double _tol = 0.10;
        [Category("1. Curve Detection"), DisplayName("Tolerance"), Description("Max distance any original vertex or segment midpoint may be from the new arc or line. Raise it (e.g. 0.25) for noisy GIS data or fewer points; lower it to follow the original more closely.")]
        public double Tolerance { get => _tol; set => _tol = Math.Max(0.000001, value); }

        double _turn = 35.0;
        [Category("1. Curve Detection"), DisplayName("Max Turn (deg)"), Description("Max change in direction between two neighbouring segments in an arc (1 to 90). Sharp corners above this are never rounded.")]
        public double MaxTurnDeg { get => _turn; set => _turn = Math.Clamp(value, 1.0, 90.0); }

        // ---------- Arc limits ----------
        double _minR = 0.5;
        [Category("2. Arc Limits"), DisplayName("Min Radius"), Description("Arcs tighter than this are not created.")]
        public double MinRadius { get => _minR; set => _minR = Math.Max(0.0, value); }

        double _maxR = 20000.0;
        [Category("2. Arc Limits"), DisplayName("Max Radius"), Description("Arcs flatter than this are not created. Long roadway curves often have radii of several thousand feet. Flatter stretches are handled by Simplify Straight Runs.")]
        public double MaxRadius { get => _maxR; set => _maxR = Math.Max(0.0001, value); }

        double _sweep = 180.0;
        [Category("2. Arc Limits"), DisplayName("Max Sweep (deg)"), Description("Largest arc, in degrees, one arc segment may become (1 to 359).")]
        public double MaxSweepDeg { get => _sweep; set => _sweep = Math.Clamp(value, 1.0, 359.0); }

        // ---------- Straight runs ----------
        [Category("3. Straight Runs"), DisplayName("Simplify Straight Runs"), Description("True = vertices on (nearly) straight stretches are removed when the line stays within Tolerance of them, so tangents become one segment. False = only arcs are fitted.")]
        public bool SimplifyStraightRuns { get; set; } = true;

        // ---------- Selection ----------
        [Category("4. Selection"), DisplayName("Layer Filter"), Description("Only change polylines on this layer. Blank = any layer.")]
        public string LayerFilter { get; set; } = "";

        // ---------- Help (CURVEFIT part - preset/export help is added by the menu) ----------
        const string Help =
            "CURVEFIT - Replace clustered polyline vertices with arcs and straight lines\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   CURVEFIT           - Fit arcs to the selected polylines\r\n" +
            "   CURVEFITSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   GIS/imported linework often draws curves as many short straight\r\n" +
            "   segments. CURVEFIT walks along each polyline and replaces every\r\n" +
            "   stretch it can with as few segments as possible:\r\n" +
            "     - stretches that follow a circle become ONE arc segment\r\n" +
            "     - (nearly) straight stretches become ONE straight segment\r\n" +
            "   Long gentle curves that are not one perfect circle (spirals, compound\r\n" +
            "   curves, noisy data) become a short chain of arcs meeting end to end.\r\n" +
            "   New segments always start and end on original vertices, so the line\r\n" +
            "   never moves more than Tolerance.\r\n" +
            "\r\n" +
            "HOW AN ARC IS FOUND:\r\n" +
            "   1. Straight segments no longer than Max Segment Length, with no more\r\n" +
            "      than Max Turn between neighbouring segments.\r\n" +
            "   2. A best-fit circle pinned to the two end vertices. Every vertex and\r\n" +
            "      segment midpoint must be within Tolerance, all turning one way.\r\n" +
            "   3. Radius between Min and Max Radius, no more than Max Sweep, at\r\n" +
            "      least Min Segments long. From each vertex the longer of the best arc\r\n" +
            "      and the best straight line is used.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Select the polylines (before or after typing CURVEFIT).\r\n" +
            "   2. If Prompt User is on, confirm Tolerance and Max Segment Length\r\n" +
            "      (Enter = setting).\r\n" +
            "   3. The command line shows how many arcs were created, straight runs\r\n" +
            "      simplified and vertices removed. Use UNDO to go back.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Long curve left with many points: raise Max Segment Length above its\r\n" +
            "     vertex spacing, raise Max Radius, or raise Tolerance a little.\r\n" +
            "   - A corner got rounded that shouldn't: lower Tolerance or Max Turn.\r\n" +
            "   - Defaults suit feet-based drawings - scale them down for meters.\r\n" +
            "   - Only LWPOLYLINEs are changed. The polyline is edited in place, so its\r\n" +
            "     layer, object data and xdata stay with it. Existing arcs are kept.\r\n" +
            "   - Closed polylines: the closing segment is not fitted.\r\n" +
            "   - Polylines on locked layers are skipped and counted in the summary.";
    }
}
