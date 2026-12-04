// SHEETNUMFIELD - Sheet Number Field from Layout Name
// C# (AutoCAD .NET) conversion of the KH_SHEETNUMFIELD KHA script.
//
// WHAT IT DOES:
//   Creates a FIELD that reads the number at the start of the current layout
//   name (the number before the "-"):
//       "7 - Plan Sheet"     ->  7
//       "10 - Layout1"       ->  10
//       "8-FDOT Details"     ->  8
//   The field is a DIESEL expression based on CTAB. It updates by itself when a
//   layout is renamed or renumbered (for example after running LAYOUTNUM),
//   so the title block sheet number always matches the tab.
//
// HOW TO USE:
//   1. Go to a layout (paper space).
//   2. Run SHEETNUMFIELD and choose a mode (Enter = Default Mode):
//        Replace - select existing text/MText (like the "5" in the SHEET box).
//                  The text keeps its style, height, layer, and position; only
//                  its contents become the field.
//        Place   - pick a point; new MText is created using the settings.
//      Turn off Prompt User (SHEETNUMFIELDSETTINGS) to skip the mode prompt.
//      Ask For Preset on (SHEETNUMFIELDSETTINGS): the command line first asks for a
//      saved preset name to run with (Enter = Skip, use the current settings;
//      ? = list presets). The preset is used for that run only.
//   3. If the number looks stale after renaming a tab, type REGEN.
//
// NOTES:
//   - Reads all leading digits. Layout names with no leading number (or a
//     leading 0) show Fallback Text. Blank Fallback Text shows 0 instead.
//   - Keep FIELDEVAL at 31 (the default) so fields update on open, save, plot,
//     regen, and eTransmit.
//   - Replace works on plain Text/MText. For a block attribute, paste the
//     field code (printed at the end) into the attribute with the FIELD command.
//
// This one file holds the SHEETNUMFIELD command, the SHEETNUMFIELDSETTINGS command and
// the options unique to SHEETNUMFIELD (SheetNumFieldSettings class at the bottom). The
// settings window, Prompt Defaults, presets and Excel export/import come from
// KhaSettingsMenu.cs and KhaSettingsBase.cs.

#nullable disable

using System;
using System.ComponentModel;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using DbMText = Autodesk.AutoCAD.DatabaseServices.MText;

[assembly: CommandClass(typeof(KHARibbon.SheetNumFieldCommand))]

namespace KHARibbon
{
    public class SheetNumFieldCommand
    {
        const string ScriptName = "SHEETNUMFIELD";

        // Opens the universal settings window with the SHEETNUMFIELD options
        [CommandMethod("SHEETNUMFIELDSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<SheetNumFieldSettings>();

        [CommandMethod("SHEETNUMFIELD", CommandFlags.Modal)]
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
            // ---------------- SETTINGS (edit with SHEETNUMFIELDSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            SheetNumFieldSettings S = SheetNumFieldSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " canceled.";

            string FallbackText   = S.FallbackText ?? "";
            bool   PromptUser     = S.PromptUser;
            bool   DefaultReplace = S.DefaultMode == SheetNumMode.Replace;
            string TextLayer      = (S.TextLayer ?? "").Trim();
            double TextHeight     = S.TextHeight;
            string TextStyleName  = (S.TextStyleName ?? "").Trim();
            AttachmentPoint TextAttachment = (AttachmentPoint)(int)S.TextAttachment;
            // ----------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";

            if (FallbackText.IndexOfAny(new[] { ',', '(', ')', '$', '"' }) >= 0)
                return ScriptName + " stopped: Fallback Text cannot contain , ( ) $ or quotes (SHEETNUMFIELDSETTINGS).";

            if (db.TileMode)
                return ScriptName + ": switch to a layout tab first.";
            if (Convert.ToInt32(AcApp.GetSystemVariable("CVPORT")) != 1)
                ed.SwitchToPaperSpace();

            // ---------- Mode ----------
            bool replaceMode = DefaultReplace;
            if (PromptUser)
            {
                var modeOptions = new PromptKeywordOptions(
                    "\nSheet number field mode [Replace/Place] <" + (replaceMode ? "Replace" : "Place") + ">: ");
                modeOptions.Keywords.Add("Replace");
                modeOptions.Keywords.Add("Place");
                modeOptions.AllowNone = true;
                PromptResult modePrompt = ed.GetKeywords(modeOptions);
                if (modePrompt.Status == PromptStatus.Cancel) return ScriptName + " canceled.";
                if (modePrompt.Status == PromptStatus.OK && !string.IsNullOrEmpty(modePrompt.StringResult))
                    replaceMode = modePrompt.StringResult == "Replace";
            }

            string fieldCode = "%<\\AcDiesel " + BuildDiesel(FallbackText) + ">%";
            string resultText = "";

            using (doc.LockDocument())
            {
                if (replaceMode)
                {
                    var pickOptions = new PromptEntityOptions("\nSelect sheet number text or MText: ");
                    pickOptions.SetRejectMessage("\nMust be Text or MText.");
                    pickOptions.AddAllowedClass(typeof(DBText), true);
                    pickOptions.AddAllowedClass(typeof(DbMText), true);
                    PromptEntityResult pick = ed.GetEntity(pickOptions);
                    if (pick.Status != PromptStatus.OK) return ScriptName + " canceled.";

                    using (Transaction tr = db.TransactionManager.StartTransaction())
                    {
                        var entity = (DbEntity)tr.GetObject(pick.ObjectId, OpenMode.ForRead);
                        var layer = (LayerTableRecord)tr.GetObject(entity.LayerId, OpenMode.ForRead);
                        if (layer.IsLocked)
                            return ScriptName + " stopped: layer " + layer.Name + " is locked.";

                        entity.UpgradeOpen();
                        var field = new Field(fieldCode);
                        field.Evaluate();

                        if (entity is DbMText mtext)
                        {
                            mtext.SetField(field);
                            tr.AddNewlyCreatedDBObject(field, true);
                            resultText = mtext.Text;
                        }
                        else if (entity is DBText dbtext)
                        {
                            dbtext.SetField(field);
                            tr.AddNewlyCreatedDBObject(field, true);
                            resultText = dbtext.TextString;
                        }
                        tr.Commit();
                    }
                }
                else
                {
                    PromptPointResult pointPrompt = ed.GetPoint("\nPick location for sheet number: ");
                    if (pointPrompt.Status != PromptStatus.OK) return ScriptName + " canceled.";
                    Point3d location = pointPrompt.Value.TransformBy(ed.CurrentUserCoordinateSystem);

                    using (Transaction tr = db.TransactionManager.StartTransaction())
                    {
                        if (TextLayer.Length > 0)
                        {
                            var layers = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                            if (!layers.Has(TextLayer))
                                return ScriptName + " stopped: missing layer " + TextLayer;
                        }

                        ObjectId styleId = db.Textstyle;
                        if (TextStyleName.Length > 0)
                        {
                            var styles = (TextStyleTable)tr.GetObject(db.TextStyleTableId, OpenMode.ForRead);
                            if (!styles.Has(TextStyleName))
                                return ScriptName + " stopped: missing text style " + TextStyleName;
                            styleId = styles[TextStyleName];
                        }

                        var space = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
                        var mtext = new DbMText();
                        mtext.SetDatabaseDefaults(db);
                        if (TextLayer.Length > 0) mtext.Layer = TextLayer;
                        mtext.TextStyleId = styleId;
                        mtext.TextHeight = TextHeight;
                        mtext.Attachment = TextAttachment;
                        mtext.Location = location;
                        mtext.Contents = "#";
                        space.AppendEntity(mtext);
                        tr.AddNewlyCreatedDBObject(mtext, true);

                        var field = new Field(fieldCode);
                        field.Evaluate();
                        mtext.SetField(field);
                        tr.AddNewlyCreatedDBObject(field, true);
                        resultText = mtext.Text;

                        tr.Commit();
                    }
                }
            }

            ed.Regen();
            string layoutName = LayoutManager.Current.CurrentLayout;
            ed.WriteMessage("\nField code: " + fieldCode);
            return ScriptName + ": field " + (replaceMode ? "applied to selected text" : "placed") +
                   " on layout \"" + layoutName + "\" -> shows \"" + resultText + "\"" +
                   (presetUsed.Length > 0 ? " (preset \"" + presetUsed + "\")" : "");
        }

        // Short expression - DIESEL inside a field fails (shows ####) when the
        // expression gets too long, so this stays small.
        // $(fix,...) converts the layout name to a whole number and reads only the
        // leading digits:  "7 - Plan Sheet" -> 7,  "10 - Layout1" -> 10.
        // Names with no leading number convert to 0 and show FallbackText instead.
        static string BuildDiesel(string fallbackText)
        {
            string num = "$(fix,$(getvar,ctab))";
            if (fallbackText.Length == 0) return num;
            return "$(if,$(=," + num + ",0)," + fallbackText + "," + num + ")";
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO SHEETNUMFIELD  (shown in the SHEETNUMFIELDSETTINGS window)
    // =====================================================================
    public class SheetNumFieldSettings : KhaSettingsBase<SheetNumFieldSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "SHEETNUMFIELD";
        [JsonIgnore] public override string FileKey => "SheetNumField";
        [JsonIgnore] public override string WindowTitle => "Sheet Number Field Settings";
        [JsonIgnore] public override string HelpText => Help;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask for the mode [Replace/Place] each run. Unchecked = no prompt; uses Default Mode."
                : null;

        // ---------- Field ----------
        [Category("1. Field"), DisplayName("Fallback Text"), Description("Shown when the layout name has no leading number (or a leading 0). Blank = show 0 instead. Cannot contain , ( ) $ or quotes.")]
        public string FallbackText { get; set; } = "--";

        // ---------- New MText (Place mode) ----------
        [Category("2. New MText (Place Mode)"), DisplayName("Text Layer"), Description("Layer for new MText (must already exist). Blank = current layer.")]
        public string TextLayer { get; set; } = "";

        double _height = 0.25;
        [Category("2. New MText (Place Mode)"), DisplayName("Text Height"), Description("Paper-space text height for new MText.")]
        public double TextHeight { get => _height; set => _height = Math.Max(0.001, value); }

        [Category("2. New MText (Place Mode)"), DisplayName("Text Style"), Description("Text style for new MText (must already exist). Blank = current text style.")]
        public string TextStyleName { get; set; } = "";

        [Category("2. New MText (Place Mode)"), DisplayName("Justification"), Description("Attachment point of new MText - the picked point is this spot on the text.")]
        public SheetNumJustify TextAttachment { get; set; } = SheetNumJustify.MiddleCenter;

        // ---------- Prompt Defaults (shown with the shared Prompt User / Ask For Preset) ----------
        [Category(PromptCategory), DisplayName("Default Mode"), Description("Replace = select existing Text/MText and turn it into the field (keeps its style, height, layer, position). Place = pick a point to create new MText.")]
        public SheetNumMode DefaultMode { get; set; } = SheetNumMode.Replace;

        // ---------- Help (SHEETNUMFIELD part - preset/export help is added by the menu) ----------
        const string Help =
            "SHEETNUMFIELD - Sheet Number Field from Layout Name\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   SHEETNUMFIELD           - Create the sheet number field\r\n" +
            "   SHEETNUMFIELDSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Creates a FIELD that reads the number at the start of the current\r\n" +
            "   layout name (the number before the \"-\"):\r\n" +
            "      \"7 - Plan Sheet\"   ->  7\r\n" +
            "      \"10 - Layout1\"     ->  10\r\n" +
            "      \"8-FDOT Details\"   ->  8\r\n" +
            "   The field updates by itself when a layout is renamed or renumbered\r\n" +
            "   (for example after running LAYOUTNUM), so the title block sheet number\r\n" +
            "   always matches the tab.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Go to a layout tab (paper space).\r\n" +
            "   2. Type SHEETNUMFIELD and press Enter, then choose a mode\r\n" +
            "      (Enter = Default Mode):\r\n" +
            "\r\n" +
            "      REPLACE - Select existing Text/MText (like the \"5\" in the SHEET box).\r\n" +
            "         The text keeps its style, height, layer, and position; only its\r\n" +
            "         contents become the field.\r\n" +
            "\r\n" +
            "      PLACE - Pick a point. New MText is created using the Text Layer,\r\n" +
            "         Text Height, Text Style, and Justification settings.\r\n" +
            "\r\n" +
            "   PROMPT USER OFF: the mode prompt is skipped and Default Mode is used.\r\n" +
            "\r\n" +
            "   3. If the number looks stale after renaming a tab, type REGEN.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Reads all leading digits. Layout names with no leading number (or a\r\n" +
            "     leading 0) show Fallback Text. Blank Fallback Text shows 0 instead.\r\n" +
            "   - Fallback Text cannot contain , ( ) $ or quotes - SHEETNUMFIELD stops\r\n" +
            "     with a message if it does.\r\n" +
            "   - Keep FIELDEVAL at 31 (the default) so fields update on open, save,\r\n" +
            "     plot, regen, and eTransmit.\r\n" +
            "   - Replace works on plain Text/MText. For a block attribute, paste the\r\n" +
            "     field code (printed on the command line) into the attribute with the\r\n" +
            "     FIELD command (Other > DieselExpression).\r\n" +
            "   - Text on a locked layer cannot be replaced - unlock it first.";
    }

    public enum SheetNumMode
    {
        Replace = 0,
        Place = 1
    }

    public enum SheetNumJustify
    {
        TopLeft = 1, TopCenter = 2, TopRight = 3,
        MiddleLeft = 4, MiddleCenter = 5, MiddleRight = 6,
        BottomLeft = 7, BottomCenter = 8, BottomRight = 9
    }
}
