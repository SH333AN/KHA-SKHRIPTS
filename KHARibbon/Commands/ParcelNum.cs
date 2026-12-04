// PARCELNUM - Parcel Labeler
// C# (AutoCAD .NET) conversion of the PARCELNUM1 KHA script.
//
// Labels every MPolygon on SrcLayer (current layout/space) with the first number
// found in its FieldName object data field (or the full address if NumberOnly = false).
// Places middle-centered MText with a background mask on TextLayer at the parcel center.
// Annotative = true makes the labels annotative at the current annotation scale (CANNOSCALE).
//
// Prompt User on (PARCELNUMSETTINGS): asks "Use Full Address?" each run.
// Ask For Preset on (PARCELNUMSETTINGS): the command line first asks for a saved preset
// name to run with (Enter = Skip, use the current settings; ? = list presets).
// The preset is used for that run only.
//
// This one file holds the PARCELNUM command, the PARCELNUMSETTINGS command and the
// options unique to PARCELNUM (ParcelNumSettings class at the bottom). The settings
// window, Prompt Defaults, presets and Excel export/import come from KhaSettingsMenu.cs
// and KhaSettingsBase.cs.
//
// REQUIRES: ManagedMapApi.dll reference (Map 3D object data) - see the .csproj notes.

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
using MapApp = Autodesk.Gis.Map.HostMapApplicationServices;
using MapOD = Autodesk.Gis.Map.ObjectData;
using MapConst = Autodesk.Gis.Map.Constants;

[assembly: CommandClass(typeof(KHARibbon.ParcelNumCommand))]

namespace KHARibbon
{
    public class ParcelNumCommand
    {
        // Opens the universal settings window with the PARCELNUM options
        [CommandMethod("PARCELNUMSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<ParcelNumSettings>();

        [CommandMethod("PARCELNUM", CommandFlags.Modal)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            string result;
            try { result = Execute(doc); }
            catch (System.Exception ex) { result = "PARCELNUM error: " + ex.Message; }
            doc.Editor.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with PARCELNUMSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            ParcelNumSettings S = ParcelNumSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "PARCELNUM cancelled.";
            string SrcLayer   = S.SrcLayer;
            string FieldName  = S.FieldName;
            string TextLayer  = S.TextLayer;
            string StyleName  = S.StyleName;
            double TextHeight = S.TextHeight;
            double MaskScale  = S.MaskScale;
            string TextColor  = S.TextColor ?? "";
            bool   NumberOnly = S.NumberOnly;
            bool   PromptUser = S.PromptUser;
            bool   Annotative = S.Annotative;
            // -------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            // ---- Optional Use Full Address prompt ----
            if (PromptUser)
            {
                var ko = new PromptKeywordOptions(
                    "\nUse Full Address? (No = house number only) [Yes/No] <" + (NumberOnly ? "No" : "Yes") + ">: ");
                ko.Keywords.Add("Yes");
                ko.Keywords.Add("No");
                ko.AllowNone = true;
                var kr = ed.GetKeywords(ko);
                if (kr.Status == PromptStatus.OK && !string.IsNullOrEmpty(kr.StringResult))
                    NumberOnly = kr.StringResult == "No";       // Yes = full address; No = number only
                else if (kr.Status != PromptStatus.OK && kr.Status != PromptStatus.None)
                    return "PARCELNUM cancelled.";
            }

            AcColor textColor = ParseColor(TextColor);

            using (doc.LockDocument())
            {
                var filter = new SelectionFilter(new[]
                {
                    new TypedValue((int)DxfCode.Start, "MPOLYGON"),
                    new TypedValue((int)DxfCode.LayerName, SrcLayer),
                    new TypedValue((int)DxfCode.LayoutName, (string)AcApp.GetSystemVariable("CTAB"))
                });
                var sel = ed.SelectAll(filter);
                if (sel.Status != PromptStatus.OK || sel.Value == null)
                    return "No MPolygons found on layer " + SrcLayer + ".";

                int made = 0, skipped = 0;

                using (var tr = db.TransactionManager.StartTransaction())
                {
                    // ----- text layer (created if missing) -----
                    var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                    ObjectId layerId;
                    if (lt.Has(TextLayer)) layerId = lt[TextLayer];
                    else
                    {
                        lt.UpgradeOpen();
                        var ltr = new LayerTableRecord { Name = TextLayer };
                        layerId = lt.Add(ltr);
                        tr.AddNewlyCreatedDBObject(ltr, true);
                    }

                    // ----- text style (created with Arial if missing) -----
                    var tst = (TextStyleTable)tr.GetObject(db.TextStyleTableId, OpenMode.ForRead);
                    ObjectId styleId;
                    if (tst.Has(StyleName)) styleId = tst[StyleName];
                    else
                    {
                        tst.UpgradeOpen();
                        var ts = new TextStyleTableRecord
                        {
                            Name = StyleName,
                            FileName = "arial.ttf",
                            Font = new Autodesk.AutoCAD.GraphicsInterface.FontDescriptor("Arial", false, false, 0, 34),
                            TextSize = 0.0
                        };
                        styleId = tst.Add(ts);
                        tr.AddNewlyCreatedDBObject(ts, true);
                    }

                    // ----- annotation scale (used when Annotative = true) -----
                    AnnotationScale annoScale = db.Cannoscale;
                    double modelHeight = TextHeight;
                    if (Annotative && annoScale.Scale > 1e-12)
                        modelHeight = TextHeight / annoScale.Scale;   // Scale = paper units / drawing units

                    foreach (ObjectId id in sel.Value.GetObjectIds())
                    {
                        string raw = GetOD(id, FieldName);
                        string num = NumberOnly
                            ? FirstNum(raw)
                            : (string.IsNullOrWhiteSpace(raw) ? null : raw.Trim());
                        if (num == null) { skipped++; continue; }

                        var ent = (Entity)tr.GetObject(id, OpenMode.ForRead);
                        Point2d? pt = Center(ent);
                        if (pt == null) { skipped++; continue; }

                        var btr = (BlockTableRecord)tr.GetObject(ent.OwnerId, OpenMode.ForWrite);

                        var mt = new MText();
                        mt.SetDatabaseDefaults(db);                         // current color (CECOLOR)
                        mt.LayerId = layerId;
                        mt.TextStyleId = styleId;
                        if (textColor != null) mt.Color = textColor;
                        mt.Contents = num;
                        mt.TextHeight = TextHeight;
                        mt.Attachment = AttachmentPoint.MiddleCenter;
                        mt.Rotation = 0.0;
                        mt.LineSpacingStyle = LineSpacingStyle.AtLeast;
                        mt.LineSpacingFactor = 1.0;
                        mt.Width = 0.0;
                        mt.Location = new Point3d(pt.Value.X, pt.Value.Y, 0);

                        btr.AppendEntity(mt);
                        tr.AddNewlyCreatedDBObject(mt, true);

                        // Annotative toggle (set explicitly so an annotative text style doesn't override it)
                        if (Annotative)
                        {
                            mt.Annotative = AnnotativeStates.True;
                            if (!mt.HasContext(annoScale)) mt.AddContext(annoScale);
                            mt.TextHeight = modelHeight;            // paper height x current scale
                        }
                        else
                        {
                            mt.Annotative = AnnotativeStates.False;
                            mt.TextHeight = TextHeight;
                        }

                        // Background mask (drawing background color)
                        mt.BackgroundFill = true;
                        mt.UseBackgroundColor = true;
                        mt.BackgroundScaleFactor = MaskScale;

                        made++;
                    }

                    tr.Commit();
                }

                return "PARCELNUM: labeled " + made + " parcel(s)" +
                       (Annotative ? " (annotative, scale " + db.Cannoscale.Name + ")" : "") +
                       (presetUsed.Length > 0 ? " (preset \"" + presetUsed + "\")" : "") +
                       ". Skipped " + skipped + " (no " + FieldName + " value or no boundary).";
            }
        }

        // ---------- text color from setting (null = keep current color) ----------
        static AcColor ParseColor(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            s = s.Trim();
            if (s.Equals("ByLayer", StringComparison.OrdinalIgnoreCase))
                return AcColor.FromColorIndex(AcColorMethod.ByLayer, 256);
            if (s.Equals("ByBlock", StringComparison.OrdinalIgnoreCase))
                return AcColor.FromColorIndex(AcColorMethod.ByBlock, 0);
            if (short.TryParse(s, out short aci) && aci >= 1 && aci <= 255)
                return AcColor.FromColorIndex(AcColorMethod.ByAci, aci);
            var rgb = s.Trim('(', ')').Split(',');
            if (rgb.Length == 3 &&
                byte.TryParse(rgb[0].Trim(), out byte r) &&
                byte.TryParse(rgb[1].Trim(), out byte g) &&
                byte.TryParse(rgb[2].Trim(), out byte b))
                return AcColor.FromRgb(r, g, b);
            return null;   // unrecognized - fall back to current color
        }

        // ---------- first run of digits: "105 PLANT AVE" -> "105" ----------
        static string FirstNum(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            var m = Regex.Match(s, @"\d+");
            return m.Success ? m.Value : null;
        }

        // ---------- read field value from any OD table on the entity ----------
        static string GetOD(ObjectId id, string fieldName)
        {
            var tables = MapApp.Application.ActiveProject.ODTables;
            MapOD.Records recs = null;
            try
            {
                recs = tables.GetObjectRecords(0, id, MapConst.OpenMode.OpenForRead, false);
                if (recs == null || recs.Count == 0) return null;
                foreach (MapOD.Record rec in recs)
                {
                    var tbl = tables[rec.TableName];
                    var defs = tbl.FieldDefinitions;
                    for (int i = 0; i < defs.Count; i++)
                    {
                        if (!string.Equals(defs[i].Name, fieldName, StringComparison.OrdinalIgnoreCase))
                            continue;
                        var v = rec[i];
                        switch (v.Type)
                        {
                            case MapConst.DataType.Character: return v.StrValue;
                            case MapConst.DataType.Integer:   return v.Int32Value.ToString();
                            case MapConst.DataType.Real:      return Math.Round(v.DoubleValue).ToString("0");
                            default:                          return v.StrValue;
                        }
                    }
                }
            }
            catch { return null; }
            finally { recs?.Dispose(); }
            return null;
        }

        // ---------- boundary loops from MPolygon (exploded in memory only) ----------
        static List<List<Point2d>> GetLoops(Entity ent)
        {
            var loops = new List<List<Point2d>>();
            var objs = new DBObjectCollection();
            try { ent.Explode(objs); } catch { return loops; }

            foreach (DBObject o in objs)
            {
                if (o is Curve c)
                {
                    var pts = new List<Point2d>();
                    try
                    {
                        double sp = c.StartParam, ep = c.EndParam;
                        int n = (c is Line) ? 1
                              : (c is Polyline) ? Math.Max(1, (int)Math.Round(ep - sp)) * 8
                              : 32;
                        for (int k = 0; k < n; k++)
                        {
                            var p = c.GetPointAtParameter(sp + (ep - sp) * k / n);
                            pts.Add(new Point2d(p.X, p.Y));
                        }
                    }
                    catch { }
                    if (pts.Count >= 3) loops.Add(pts);
                }
                o.Dispose();
            }
            return loops;
        }

        // ---------- polygon centroid -> {x, y, area} or null ----------
        static double[] Centroid(List<Point2d> pts)
        {
            double a = 0, cx = 0, cy = 0;
            int n = pts.Count;
            for (int i = 0; i < n; i++)
            {
                var p = pts[i]; var q = pts[(i + 1) % n];
                double f = p.X * q.Y - q.X * p.Y;
                a += f; cx += (p.X + q.X) * f; cy += (p.Y + q.Y) * f;
            }
            if (Math.Abs(a) < 1e-9) return null;
            return new[] { cx / (3 * a), cy / (3 * a), Math.Abs(a / 2) };
        }

        // ---------- ray-cast point-in-polygon ----------
        static bool Inside(double x, double y, List<Point2d> pts)
        {
            bool inside = false;
            int n = pts.Count;
            for (int i = 0; i < n; i++)
            {
                var p = pts[i]; var q = pts[(i + 1) % n];
                if ((p.Y > y) != (q.Y > y) &&
                    x < p.X + (q.X - p.X) * (y - p.Y) / (q.Y - p.Y))
                    inside = !inside;
            }
            return inside;
        }

        // ---------- fallback: middle of widest horizontal span at y ----------
        static Point2d? ScanMid(double y, List<Point2d> pts)
        {
            var xs = new List<double>();
            int n = pts.Count;
            for (int i = 0; i < n; i++)
            {
                var p = pts[i]; var q = pts[(i + 1) % n];
                if ((p.Y > y) != (q.Y > y))
                    xs.Add(p.X + (q.X - p.X) * (y - p.Y) / (q.Y - p.Y));
            }
            xs.Sort();
            double best = 0; Point2d? res = null;
            for (int i = 0; i + 1 < xs.Count; i += 2)
            {
                double w = xs[i + 1] - xs[i];
                if (w > best) { best = w; res = new Point2d((xs[i] + xs[i + 1]) / 2.0, y); }
            }
            return res;
        }

        // ---------- label point for an MPolygon (largest loop) ----------
        static Point2d? Center(Entity ent)
        {
            List<Point2d> big = null;
            double[] bc = null; double best = 0;
            foreach (var lp in GetLoops(ent))
            {
                var c = Centroid(lp);
                if (c != null && c[2] > best) { best = c[2]; big = lp; bc = c; }
            }
            if (bc == null || big == null)
            {
                try
                {
                    var ext = ent.GeometricExtents;
                    return new Point2d((ext.MinPoint.X + ext.MaxPoint.X) / 2.0,
                                       (ext.MinPoint.Y + ext.MaxPoint.Y) / 2.0);
                }
                catch { return null; }
            }
            if (Inside(bc[0], bc[1], big)) return new Point2d(bc[0], bc[1]);
            return ScanMid(bc[1], big) ?? new Point2d(bc[0], bc[1]);
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO PARCELNUM  (shown in the PARCELNUMSETTINGS window)
    // =====================================================================
    public class ParcelNumSettings : KhaSettingsBase<ParcelNumSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "PARCELNUM";
        [JsonIgnore] public override string FileKey => "ParcelNum";
        [JsonIgnore] public override string WindowTitle => "Parcel Labeler Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowWidth => 960;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask Use Full Address each run (Enter keeps Number Only). Unchecked = use Number Only as set."
                : null;

        // Older PARCELNUM files saved Prompt User as "PromptSettings". This reads that value so
        // existing settings and presets carry over. It is never written back or shown.
        [JsonPropertyName("PromptSettings")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? LegacyPromptSettings
        {
            get => null;
            set { if (value.HasValue) PromptUser = value.Value; }
        }

        // ---------- Source ----------
        [Category("1. Source"), DisplayName("Source Layer"), Description("Layer of the parcel MPolygons.")]
        public string SrcLayer { get; set; } = "C-PROP-LINE";

        [Category("1. Source"), DisplayName("Field Name"), Description("Object data field to read the address from.")]
        public string FieldName { get; set; } = "PHY_ADDR1";

        // ---------- Text ----------
        [Category("2. Text"), DisplayName("Text Layer"), Description("Layer for the lot number text (created if missing).")]
        public string TextLayer { get; set; } = "TEXT-LOTNUMB";

        [Category("2. Text"), DisplayName("Text Style"), Description("Text style (created with Arial if missing).")]
        public string StyleName { get; set; } = "Arial";

        double _height = 2.4;
        [Category("2. Text"), DisplayName("Text Height"), Description("Text height.")]
        public double TextHeight { get => _height; set => _height = Math.Max(0.001, value); }

        double _mask = 1.5;
        [Category("2. Text"), DisplayName("Mask Scale"), Description("Background mask border offset factor (1.0 to 5.0).")]
        public double MaskScale { get => _mask; set => _mask = Math.Clamp(value, 1.0, 5.0); }

        [Category("2. Text"), DisplayName("Text Color"), Description("ByLayer, ByBlock, ACI number (1-255), or RGB (255,0,0). Blank = current color (CECOLOR).")]
        public string TextColor { get; set; } = "ByLayer";

        [Category("2. Text"), DisplayName("Annotative"), Description("True = labels are annotative and scale with the current annotation scale (CANNOSCALE); Text Height is then the PAPER height (e.g. 0.08). False = plain model-space text at Text Height.")]
        public bool Annotative { get; set; } = false;

        // ---------- Behavior ----------
        [Category("3. Behavior"), DisplayName("Number Only"), Description("True = house number only (105); false = full address (105 PLANT AVE).")]
        public bool NumberOnly { get; set; } = true;

        // ---------- Help (PARCELNUM part - preset/export help is added by the menu) ----------
        const string Help =
            "PARCELNUM - Parcel Labeler\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   PARCELNUM           - Run the parcel labeler\r\n" +
            "   PARCELNUMSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Labels every MPolygon on the Source Layer in the current layout/space with\r\n" +
            "   the house number read from its object data (Field Name), or the full\r\n" +
            "   address when Number Only is off. Each label is middle-centered MText with\r\n" +
            "   a background mask, placed at the center of the parcel on the Text Layer.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Make sure the parcel MPolygons (with object data attached) are on the\r\n" +
            "      Source Layer in the space you are working in.\r\n" +
            "   2. Type PARCELNUM and press Enter.\r\n" +
            "   3. If Prompt User is on, answer \"Use Full Address?\":\r\n" +
            "      - Yes = full address (105 PLANT AVE)\r\n" +
            "      - No  = house number only (105)\r\n" +
            "      - Enter keeps the Number Only setting.\r\n" +
            "      If Prompt User is off, this step is skipped and Number Only is used.\r\n" +
            "   4. All parcels are labeled automatically - no selection needed.\r\n" +
            "   5. A summary of labeled and skipped parcels prints to the command line.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Parcels with no Field Name value (or no readable boundary) are skipped.\r\n" +
            "   - Number Only uses the first number found in the field\r\n" +
            "     (\"105 PLANT AVE\" -> \"105\").\r\n" +
            "   - Text Layer and Text Style are created automatically if missing\r\n" +
            "     (the style is created with Arial).\r\n" +
            "   - Labels go at the center of the largest boundary loop. If that point\r\n" +
            "     falls outside an odd-shaped parcel, the label is moved inside it.\r\n" +
            "   - Text Color accepts ByLayer, ByBlock, an ACI number (1-255) or RGB\r\n" +
            "     (255,0,0). Blank uses the current color.\r\n" +
            "   - Annotative on: labels use the current annotation scale (CANNOSCALE) and\r\n" +
            "     Text Height is the plotted (paper) height, e.g. 0.08. Set the scale you\r\n" +
            "     want before running. Annotative off: Text Height is model-space height.\r\n" +
            "   - Running it twice creates duplicate labels. Use UNDO to remove a run.\r\n" +
            "   - Requires AutoCAD Map 3D / Civil 3D (object data).\r\n";
    }
}
