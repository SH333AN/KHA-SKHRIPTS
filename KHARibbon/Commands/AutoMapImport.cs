// AUTOMAPIMPORT - Import a file with Map 3D's importer, using the file and options in the settings
//
// WHAT IT DOES:
//   Runs the same import engine as MAPIMPORT (the Map 3D .NET Importer), so there are no
//   dialogs to click through and no command-line prompts to answer. Everything comes from
//   AUTOMAPIMPORTSETTINGS:
//       File Folder / File Name   where the file is (blank folder = the drawing's folder);
//                                 File Folder has a Browse... button and a relative/absolute checkbox
//       File Type                 the import format (blank = worked out from the extension)
//       Drawing Layer             layer the imported objects are put on
//       Create Object Data        bring the attribute table in as object data
//   Afterwards it reports how many objects came in and which layer they are on.
//
// FILE TYPES:
//   .shp          ESRI shapefile (needs its .shx and .dbf next to it)
//   .kml / .kmz   Google Earth files (the "Google KML" import type in MAPIMPORT)
//                 KMZ is a zipped KML. It is imported directly first; if that brings in
//                 nothing, the .kml inside is extracted to a temp folder and imported instead
//                 (Extract KMZ If Needed). KML/KMZ coordinates are latitude/longitude (WGS84),
//                 so the drawing needs a coordinate system assigned (MAPCSASSIGN) or the
//                 objects land as tiny degree-sized shapes - the command warns when it sees that.
//
// HOW TO USE:
//   1. Run AUTOMAPIMPORTSETTINGS and fill in the file, layer and object data options.
//   2. Run AUTOMAPIMPORT (or click its ribbon button).
//   Prompt User is ON by default: asks "File to import <current>:" first (Enter = the
//   settings' file). Turn it off to import the settings' file with no prompt.
//   Ask For Preset on: asks for a saved preset first - one preset per file/layer combination
//   works well, or use the presets as steps in KHASEQUENCEBUILDER.
//
// HOW IT WORKS (Map 3D .NET API):
//   Importer.Init(format, file)  ->  for each InputLayer: SetLayerName(...) and, when Create
//   Object Data is on, SetDataMapping(NewObjectDataOnly, table)  ->  Importer.Import().
//   This follows the Autodesk community sample for importing shapefiles with object data.
//   For KML/KMZ the format code is not documented, so these are tried in order until one
//   imports something: KML, KMZ, GOOGLEKML, Google KML. The one that worked is reported;
//   type it in File Type to skip the others next time.
//
// NOTES:
//   - Imports into Model Space (the command switches to the Model tab if needed).
//   - Without a .prj file (shapefiles) the data is assumed to be in the drawing's coordinate system.
//   - Polygons come in as polygon objects (MPolygons) like the MAPIMPORT default, unless
//     Polygons As Closed Polylines is on (Autodesk's KML steps recommend it for single polygons).
//   - Use UNDO to remove an import.
//   - Needs the ManagedMapApi.dll reference in the project (already there if PARCELNUM builds).
//
// This one file holds the AUTOMAPIMPORT command, the AUTOMAPIMPORTSETTINGS command and the
// options unique to AUTOMAPIMPORT (AutoMapImportSettings class at the bottom). The settings
// window, Prompt Defaults, presets and Excel export/import come from KhaSettingsMenu.cs and
// KhaSettingsBase.cs.

#nullable disable

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;
using DbEntity = Autodesk.AutoCAD.DatabaseServices.Entity;
using MapApp = Autodesk.Gis.Map.HostMapApplicationServices;
using MapIE = Autodesk.Gis.Map.ImportExport;

[assembly: CommandClass(typeof(KHARibbon.AutoMapImportCommand))]

namespace KHARibbon
{
    public class AutoMapImportCommand
    {
        const string ScriptName = "AUTOMAPIMPORT";

        // Opens the universal settings window with the AUTOMAPIMPORT options
        [CommandMethod("AUTOMAPIMPORTSETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<AutoMapImportSettings>();

        [CommandMethod("AUTOMAPIMPORT", CommandFlags.Modal)]
        public void Run()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            string result;
            try { result = Execute(doc); }
            catch (System.Exception ex) { result = ScriptName + " error: " + Describe(ex); }
            if (!string.IsNullOrEmpty(result)) doc.Editor.WriteMessage("\n" + result + "\n");
        }

        static string Describe(System.Exception ex)
        {
            var sb = new System.Text.StringBuilder(ex.GetType().Name + ": " + ex.Message);
            for (System.Exception inner = ex.InnerException; inner != null; inner = inner.InnerException)
                sb.Append(" | " + inner.GetType().Name + ": " + inner.Message);
            return sb.ToString();
        }

        static bool ODTableExists(string name)
        {
            try { return MapApp.Application.ActiveProject.ODTables[name] != null; }
            catch { return false; }
        }

        // Pulls the main .kml out of a .kmz (a zip) into a new temp folder.
        static string ExtractKml(string kmzPath, out string tempDir)
        {
            tempDir = Path.Combine(Path.GetTempPath(), "KHA_KMZ_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(tempDir);
            using (ZipArchive zip = ZipFile.OpenRead(kmzPath))
            {
                ZipArchiveEntry entry =
                    zip.Entries.FirstOrDefault(e => e.FullName.Equals("doc.kml", StringComparison.OrdinalIgnoreCase)) ??
                    zip.Entries.FirstOrDefault(e => e.Name.EndsWith(".kml", StringComparison.OrdinalIgnoreCase));
                if (entry == null) throw new InvalidDataException("there is no .kml file inside the .kmz");
                string outPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(kmzPath) + ".kml");
                entry.ExtractToFile(outPath, true);
                return outPath;
            }
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with AUTOMAPIMPORTSETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            AutoMapImportSettings S = AutoMapImportSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return ScriptName + " canceled.";

            string presetNote = presetUsed.Length > 0 ? " (preset \"" + presetUsed + "\")" : "";
            string invalid = S.Validate();
            if (invalid != null)
                return ScriptName + " stopped: " + invalid + presetNote + " Fix it with AUTOMAPIMPORTSETTINGS.";

            string drawingLayer = (S.DrawingLayer ?? "").Trim();
            bool   createLayer  = S.CreateLayerIfMissing;
            bool   createData   = S.CreateObjectData;
            bool   asPolylines  = S.PolygonsAsClosedPolylines;
            bool   extractKmz   = S.ExtractKmzIfNeeded;
            // ----------------------------------------------------------------------------

            Database db = doc.Database;
            Editor ed = doc.Editor;

            if (doc.IsReadOnly) return "DRAWING IS READ-ONLY";

            // ---------- Which file ----------
            string drawingFolder = File.Exists(doc.Name) ? Path.GetDirectoryName(doc.Name) : null;

            string path;
            try { path = S.ResolvePath(drawingFolder); }
            catch (System.Exception ex) { return ScriptName + " stopped: " + ex.Message; }

            if (S.PromptUser)
            {
                var opts = new PromptStringOptions("\nFile to import <" + path + ">: ") { AllowSpaces = true };
                PromptResult pr = ed.GetString(opts);
                if (pr.Status != PromptStatus.OK) return ScriptName + " canceled.";
                string typed = (pr.StringResult ?? "").Trim().Trim('"');
                if (typed.Length > 0)
                {
                    if (!Path.IsPathRooted(typed))
                    {
                        if (drawingFolder == null) return ScriptName + " stopped: save the drawing first, or type a full path.";
                        typed = Path.Combine(drawingFolder, typed);
                    }
                    path = Path.GetFullPath(typed);
                }
            }

            if (!File.Exists(path)) return ScriptName + " stopped: file not found: " + path;

            string ext = Path.GetExtension(path).ToLowerInvariant();
            bool isKmz = ext == ".kmz";
            List<string> formats = S.CandidateFormats(Path.GetFileName(path));
            if (formats.Count == 0)
                return ScriptName + " stopped: File Type is blank and \"" + ext +
                       "\" is not a known extension (.shp, .kml, .kmz). Type the import format code in File Type.";

            string typeNote = "";
            string typeSetting = (S.FileType ?? "").Trim();
            if ((ext == ".kml" || ext == ".kmz") && typeSetting.Equals("SHP", StringComparison.OrdinalIgnoreCase))
                typeNote = " (File Type is SHP but the file is " + ext + " - the Google KML type was used instead)";

            if (formats.Count == 1 && formats[0].Equals("SHP", StringComparison.OrdinalIgnoreCase))
            {
                var missing = new[] { ".shx", ".dbf" }
                    .Where(e => !File.Exists(Path.ChangeExtension(path, e))).ToList();
                if (missing.Count > 0)
                    return ScriptName + " stopped: a shapefile needs its " + string.Join(" and ", missing) +
                           " file in the same folder as the .shp, or the import fails.";
            }

            // ---------- Target layer ----------
            if (drawingLayer.Length > 0 && !createLayer)
            {
                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                    if (!lt.Has(drawingLayer))
                        return ScriptName + " stopped: layer \"" + drawingLayer +
                               "\" does not exist (turn on Create Layer If Missing, or create it first).";
                    tr.Commit();
                }
            }

            // ---------- Import goes into Model Space ----------
            string switched = "";
            if (!db.TileMode)
            {
                LayoutManager.Current.CurrentLayout = "Model";
                switched = " (switched to the Model tab)";
            }

            ObjectId modelId = SymbolUtilityServices.GetBlockModelSpaceId(db);
            var before = new HashSet<ObjectId>();
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                var ms = (BlockTableRecord)tr.GetObject(modelId, OpenMode.ForRead);
                foreach (ObjectId id in ms) before.Add(id);
                tr.Commit();
            }

            int CountModel()
            {
                int n = 0;
                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    var ms = (BlockTableRecord)tr.GetObject(modelId, OpenMode.ForRead);
                    foreach (ObjectId id in ms) n++;
                    tr.Commit();
                }
                return n;
            }

            // ---------- Run the import (Map 3D .NET API) ----------
            var errors = new List<string>();
            string usedFormat = null;
            bool usedExtracted = false;
            int reported = 0;
            var tablesUsed = new List<string>();
            bool anyTableExisted = false;
            string baseName = Path.GetFileNameWithoutExtension(path);
            string tempDir = null;

            // Tries each (format, file) in turn; stops at the first that adds objects to Model Space.
            bool RunAttempts(List<string> fmts, string file, bool extracted)
            {
                foreach (string fmt in fmts)
                {
                    string label = fmt + (extracted ? " (.kml extracted from the .kmz)" : "");
                    int beforeCount = CountModel();
                    var tables = new List<string>();
                    bool existed = false;
                    try
                    {
                        using (doc.LockDocument())
                        {
                            MapIE.Importer importer = MapApp.Application.Importer;
                            importer.Init(fmt, file);

                            int idx = 0;
                            foreach (MapIE.InputLayer inputLayer in importer)
                            {
                                idx++;
                                if (drawingLayer.Length > 0)
                                    inputLayer.SetLayerName(MapIE.LayerNameType.LayerNameDirect, drawingLayer);

                                if (createData)
                                {
                                    // One table per input layer: KML files have several layers with different columns
                                    string table = S.ResolveTableName(baseName) + (idx > 1 ? "_" + idx : "");
                                    bool tableExists = ODTableExists(table);
                                    existed |= tableExists;
                                    tables.Add(table);
                                    inputLayer.SetDataMapping(
                                        tableExists ? MapIE.ImportDataMapping.ExistingObjectDataOnly
                                                    : MapIE.ImportDataMapping.NewObjectDataOnly,
                                        table);
                                }
                            }

                            importer.ImportPolygonsAsClosedPolylines = asPolylines;
                            var results = importer.Import(true);
                            reported = Convert.ToInt32(results.EntitiesImported);
                        }
                    }
                    catch (System.Exception ex)
                    {
                        errors.Add(label + ": " + Describe(ex));
                        continue;
                    }

                    if (CountModel() > beforeCount)
                    {
                        usedFormat = fmt;
                        usedExtracted = extracted;
                        tablesUsed = tables;
                        anyTableExisted = existed;
                        return true;
                    }
                    errors.Add(label + ": the importer ran but added nothing to Model Space (reported " + reported + ")");
                }
                return false;
            }

            try
            {
                bool ok = RunAttempts(formats, path, false);

                if (!ok && isKmz && extractKmz)
                {
                    string kml = null;
                    try { kml = ExtractKml(path, out tempDir); }
                    catch (System.Exception ex) { errors.Add("extracting the .kml from the .kmz: " + Describe(ex)); }
                    if (kml != null) ok = RunAttempts(formats, kml, true);
                }

                if (!ok)
                    return ScriptName + " stopped - nothing was imported." +
                           "\n   File: " + path +
                           "\n   Tried: " + string.Join("; ", errors.Select(e => e.Length > 220 ? e.Substring(0, 220) + "..." : e)) +
                           (formats.Count > 1
                               ? "\n   The KML/KMZ format code isn't documented, so these were tried: " + string.Join(", ", formats) +
                                 ". If you know the right one, type it in File Type."
                               : "") +
                           "\n   Check that the file has features, and that the drawing has a coordinate system assigned (MAPCSASSIGN)." +
                           typeNote;
            }
            finally
            {
                if (tempDir != null)
                {
                    try { Directory.Delete(tempDir, true); } catch { }
                }
            }

            // ---------- What came in ----------
            var added = new List<ObjectId>();
            var fromLayers = new SortedDictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                var ms = (BlockTableRecord)tr.GetObject(modelId, OpenMode.ForRead);
                foreach (ObjectId id in ms)
                {
                    if (before.Contains(id)) continue;
                    added.Add(id);
                    if (tr.GetObject(id, OpenMode.ForRead) is DbEntity e)
                    {
                        fromLayers.TryGetValue(e.Layer, out int n);
                        fromLayers[e.Layer] = n + 1;
                        try
                        {
                            Extents3d x = e.GeometricExtents;
                            minX = Math.Min(minX, x.MinPoint.X); minY = Math.Min(minY, x.MinPoint.Y);
                            maxX = Math.Max(maxX, x.MaxPoint.X); maxY = Math.Max(maxY, x.MaxPoint.Y);
                        }
                        catch { }
                    }
                }
                tr.Commit();
            }

            // Coordinates that fit inside +/-180 / +/-90 are degrees: the drawing has no coordinate system
            string degreeWarning = "";
            if (minX <= maxX && Math.Abs(minX) <= 180 && Math.Abs(maxX) <= 180 && Math.Abs(minY) <= 90 && Math.Abs(maxY) <= 90)
                degreeWarning = " WARNING: the imported coordinates look like latitude/longitude degrees, so the drawing probably " +
                                "has no coordinate system assigned and the objects will be tiny and in the wrong place. " +
                                "UNDO, assign one with MAPCSASSIGN (e.g. your state plane zone), and import again.";

            // ---------- Make sure everything is on the Drawing Layer ----------
            string layerNote;
            if (drawingLayer.Length == 0)
            {
                layerNote = " on layer " + string.Join(", ", fromLayers.Keys) + " (as set by Map)";
            }
            else
            {
                int moved = 0, stuck = 0;
                using (doc.LockDocument())
                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                    if (!lt.Has(drawingLayer))
                    {
                        lt.UpgradeOpen();
                        var ltr = new LayerTableRecord { Name = drawingLayer };
                        lt.Add(ltr);
                        tr.AddNewlyCreatedDBObject(ltr, true);
                    }
                    foreach (ObjectId id in added)
                    {
                        var e = tr.GetObject(id, OpenMode.ForRead) as DbEntity;
                        if (e == null || e.Layer.Equals(drawingLayer, StringComparison.OrdinalIgnoreCase)) continue;
                        try
                        {
                            e.UpgradeOpen();
                            e.Layer = drawingLayer;
                            if (e.Layer.Equals(drawingLayer, StringComparison.OrdinalIgnoreCase)) moved++; else stuck++;
                        }
                        catch { stuck++; }       // e.g. object on a locked layer
                    }
                    tr.Commit();
                }
                layerNote = " on layer " + drawingLayer + (moved > 0 ? " (" + moved + " moved there afterwards)" : "") +
                            (stuck > 0 ? " - WARNING: " + stuck + " object(s) could NOT be moved and are still on " +
                                         string.Join(", ", fromLayers.Keys) + " (is that layer locked?)" : "");
            }

            ed.Regen();
            return ScriptName + ": imported " + added.Count + " object(s) from " + Path.GetFileName(path) +
                   " (" + usedFormat + (usedExtracted ? ", .kml extracted from the .kmz" : "") + ")" + layerNote + "." +
                   (createData
                       ? " Object data: " + (tablesUsed.Count > 1 ? "tables " : "table ") + string.Join(", ", tablesUsed) +
                         (anyTableExisted ? " (existing table used for at least one layer)." : " (new).")
                       : " No object data requested.") +
                   (asPolylines ? " Polygons as closed polylines." : "") +
                   (formats.Count > 1 ? " Format code that worked: " + usedFormat + " (type it in File Type to skip the others next time)." : "") +
                   presetNote + switched + typeNote + degreeWarning;
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO AUTOMAPIMPORT  (shown in the AUTOMAPIMPORTSETTINGS window)
    // =====================================================================
    public class AutoMapImportSettings : KhaSettingsBase<AutoMapImportSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "AUTOMAPIMPORT";
        [JsonIgnore] public override string FileKey => "AutoMapImport";
        [JsonIgnore] public override string WindowTitle => "Auto Map Import Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 600;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask which file to import each run (Enter = the file set above). Unchecked = import the file set above with no prompt."
                : null;

        // Asks which file to import by default (Prompt User on). Enter keeps the file from the settings.
        public AutoMapImportSettings() { PromptUser = true; }

        // ---------- File ----------
        [Category("1. File"), DisplayName("File Folder"),
         FolderPath(RelativeToggle = nameof(FolderIsRelative)),
         Description("Folder that holds the file. Click Browse... to pick it, or type it: e.g. C:\\GIS\\Parcels, a network path, or a relative folder like ..\\GIS. Blank = the drawing's folder. %USERPROFILE%-style variables work.")]
        public string FileFolder { get; set; } = "";

        [Category("1. File"), DisplayName("Relative Folder Path"),
         Description("Checked = File Folder is stored relative to the drawing's folder (e.g. Received or ..\\GIS), so the same setting works on every project with the same folder layout (the drawing must be saved). Unchecked = a full path. Browse... follows this box, ticking or unticking it converts the folder shown, and typing a folder sets it for you.")]
        public bool FolderIsRelative { get; set; } = true;

        [Category("1. File"), DisplayName("File Name"),
         Description("File to import, with its extension: .shp, .kml or .kmz, e.g. Parcels.shp or Route.kmz. A name with no extension gets .shp added when File Type is SHP.")]
        public string FileName { get; set; } = "";

        [Category("1. File"), DisplayName("File Type"),
         Description("Import format code passed to the Map importer. Blank = Auto: SHP for .shp, and for .kml/.kmz the Google KML codes are tried in turn (KML, KMZ, GOOGLEKML, Google KML). A leftover SHP here is ignored for .kml/.kmz files.")]
        public string FileType { get; set; } = "";

        [Category("1. File"), DisplayName("Extract KMZ If Needed"),
         Description("True = if a .kmz imports nothing directly, the .kml inside it is extracted to a temp folder and imported instead (the temp folder is deleted afterwards). Only used for .kmz files.")]
        public bool ExtractKmzIfNeeded { get; set; } = true;

        // ---------- Import ----------
        [Category("2. Import"), DisplayName("Drawing Layer"),
         Description("Layer the imported objects are put on. Blank = the layer Map chooses (named after the file or the KML layer).")]
        public string DrawingLayer { get; set; } = "";

        [Category("2. Import"), DisplayName("Create Layer If Missing"),
         Description("True = the Drawing Layer is created when it doesn't exist. False = stop before importing if it doesn't exist.")]
        public bool CreateLayerIfMissing { get; set; } = true;

        [Category("2. Import"), DisplayName("Create Object Data"),
         Description("True = bring the attribute table in as object data. False = geometry only. KML/KMZ files have several input layers, so each gets its own table (name, name_2, name_3...).")]
        public bool CreateObjectData { get; set; } = true;

        [Category("2. Import"), DisplayName("Object Data Table"),
         Description("Name of the object data table to create. Blank = the file name (made safe: letters, digits and _ only). If a table with this name already exists in the drawing, it is used instead of creating a new one.")]
        public string ObjectDataTable { get; set; } = "";

        [Category("2. Import"), DisplayName("Polygons As Closed Polylines"),
         Description("False = polygons come in as polygon objects (MPolygons), the MAPIMPORT default - needed by PARCELNUM. True = closed polylines (recommended for KML/KMZ polygons you want as a single object).")]
        public bool PolygonsAsClosedPolylines { get; set; } = false;

        // ---------- Helpers ----------
        // Full path of the file. Blank folder = the drawing's folder; a relative folder is relative to it.
        public string ResolvePath(string drawingFolder)
        {
            string dir = Environment.ExpandEnvironmentVariables((FileFolder ?? "").Trim().Trim('"'));
            string name = Environment.ExpandEnvironmentVariables((FileName ?? "").Trim().Trim('"'));

            if (dir.Length == 0 || !Path.IsPathRooted(dir))
            {
                if (string.IsNullOrEmpty(drawingFolder))
                    throw new InvalidOperationException(
                        "save the drawing first - the File Folder is blank or relative, so it is measured from the drawing's folder.");
                dir = dir.Length == 0 ? drawingFolder : Path.Combine(drawingFolder, dir);
            }

            if (Path.GetExtension(name).Length == 0 &&
                string.Equals((FileType ?? "").Trim(), "SHP", StringComparison.OrdinalIgnoreCase))
                name += ".shp";

            return Path.GetFullPath(Path.Combine(dir, name));
        }

        // Format codes to try, in order. Empty list = can't be worked out.
        //   - File Type typed in (except a leftover SHP on a .kml/.kmz file) -> just that one
        //   - .shp -> SHP        - .kml / .kmz -> the Google KML codes
        public List<string> CandidateFormats(string fileName)
        {
            string type = (FileType ?? "").Trim();
            string ext = Path.GetExtension(fileName ?? "").ToLowerInvariant();
            bool isKml = ext == ".kml" || ext == ".kmz";

            if (type.Length > 0 && !(isKml && type.Equals("SHP", StringComparison.OrdinalIgnoreCase)))
                return new List<string> { type };
            if (ext == ".shp") return new List<string> { "SHP" };
            if (isKml) return new List<string> { "KML", "KMZ", "GOOGLEKML", "Google KML" };
            return new List<string>();
        }

        // Object data table name: the setting, or the file name made safe.
        public string ResolveTableName(string fileBaseName)
        {
            string t = (ObjectDataTable ?? "").Trim();
            if (t.Length > 0) return t;
            t = Regex.Replace(fileBaseName ?? "", @"[^A-Za-z0-9_]", "_");
            if (t.Length == 0 || !char.IsLetter(t[0])) t = "T_" + t;
            return t;
        }

        // Returns an error message, or null when everything is valid.
        // Checked by AUTOMAPIMPORT before it runs (the shared settings window does not check these).
        public string Validate()
        {
            string name = (FileName ?? "").Trim().Trim('"');
            if (name.Length == 0) return "File Name cannot be blank.";
            if (name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                return "File Name has characters that are not allowed in a file name.";
            if ((FileFolder ?? "").IndexOfAny(Path.GetInvalidPathChars()) >= 0)
                return "File Folder has characters that are not allowed in a folder path.";
            if (CandidateFormats(name).Count == 0 && Path.GetExtension(name).Length > 0)
                return "File Type is blank and the File Name extension isn't known (.shp, .kml, .kmz) - type the import format code in File Type.";

            string layer = (DrawingLayer ?? "").Trim();
            if (layer.Length > 0)
            {
                try { SymbolUtilityServices.ValidateSymbolName(layer, false); }
                catch (System.Exception) { return "Drawing Layer \"" + layer + "\" is not a valid layer name."; }
            }

            string table = (ObjectDataTable ?? "").Trim();
            if (CreateObjectData && table.Length > 0 && !Regex.IsMatch(table, @"^[A-Za-z][A-Za-z0-9_]*$"))
                return "Object Data Table must start with a letter and use only letters, digits and underscores.";
            return null;
        }

        // ---------- Help (AUTOMAPIMPORT part - preset/export help is added by the menu) ----------
        const string Help =
            "AUTOMAPIMPORT - Import a file with Map 3D using the settings\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   AUTOMAPIMPORT           - Import the file set below\r\n" +
            "   AUTOMAPIMPORTSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Runs Map 3D's importer (the same engine as MAPIMPORT) for you, so there\r\n" +
            "   are no Import Location / Import dialogs and no prompts to answer. It\r\n" +
            "   reports how many objects came in and which layer they are on.\r\n" +
            "\r\n" +
            "FILE TYPES:\r\n" +
            "   .shp           ESRI shapefile (needs its .shx and .dbf next to it)\r\n" +
            "   .kml / .kmz    Google Earth files (the Google KML type in MAPIMPORT)\r\n" +
            "   Leave File Type blank and it is picked from the file extension.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Set File Folder and File Name (with the extension).\r\n" +
            "      Click Browse... next to File Folder to pick the folder. The Relative\r\n" +
            "      Folder Path box decides whether it is stored relative to the drawing's\r\n" +
            "      folder (e.g. ..\\GIS - portable between projects) or as a full path.\r\n" +
            "      File Folder blank = the drawing's folder (save the drawing first).\r\n" +
            "   2. Set Drawing Layer (blank = the layer Map chooses) and turn Create\r\n" +
            "      Object Data on or off.\r\n" +
            "   3. Type AUTOMAPIMPORT. Prompt User is on by default, so it first asks\r\n" +
            "      \"File to import <current>:\" - Enter keeps the file from the settings.\r\n" +
            "      Turn Prompt User off to import the settings' file with no question.\r\n" +
            "   4. Use UNDO to remove the import.\r\n" +
            "\r\n" +
            "KML / KMZ:\r\n" +
            "   - KML and KMZ coordinates are latitude/longitude (WGS84). Assign a\r\n" +
            "     coordinate system to the drawing first (MAPCSASSIGN, e.g. your state\r\n" +
            "     plane zone). Without one the objects come in as degrees - tiny and in\r\n" +
            "     the wrong place. The command warns you when the result looks like that.\r\n" +
            "   - A KMZ is a zipped KML. It is imported directly first; if that adds\r\n" +
            "     nothing and Extract KMZ If Needed is on, the .kml inside is extracted to\r\n" +
            "     a temp folder, imported, and the temp folder deleted.\r\n" +
            "   - The format code for KML is not documented, so KML, KMZ, GOOGLEKML and\r\n" +
            "     Google KML are tried in turn until one imports something. The result\r\n" +
            "     line says which worked - type it in File Type to skip the others.\r\n" +
            "   - Polygons As Closed Polylines (on) gives one object per polygon instead\r\n" +
            "     of a polygon object made of separate edges.\r\n" +
            "   - KML files have several input layers (Placemark, Folder...). Each gets\r\n" +
            "     its own object data table: name, name_2, name_3...\r\n" +
            "   - Text labels and ground-overlay images in a KMZ are not imported as text\r\n" +
            "     or images; placemarks come in as points. Some attribute fields only\r\n" +
            "     appear when selected under Driver Options > Schema Attributes in the\r\n" +
            "     MAPIMPORT dialog, which this command does not set.\r\n" +
            "\r\n" +
            "OBJECT DATA:\r\n" +
            "   Create Object Data brings the attribute table in as object data.\r\n" +
            "   The table is named by Object Data Table (blank = the file name). If the\r\n" +
            "   drawing already has a table with that name it is used instead of making a\r\n" +
            "   new one, and the result line says so. PARCELNUM reads PHY_ADDR1 from this.\r\n" +
            "\r\n" +
            "POLYGONS:\r\n" +
            "   Polygons Off = polygon objects (MPolygons), the MAPIMPORT default and what\r\n" +
            "   PARCELNUM and SERVADDR look for. On = closed polylines.\r\n" +
            "\r\n" +
            "NOTES:\r\n" +
            "   - Imports into Model Space; the command switches to the Model tab if it\r\n" +
            "     is on a layout.\r\n" +
            "   - A shapefile needs its .shx and .dbf next to the .shp. The import fails\r\n" +
            "     without them, so the command checks first.\r\n" +
            "   - Without a .prj file the data is taken to be in the drawing's coordinate\r\n" +
            "     system. If objects land in the wrong place or are missing, add the .prj.\r\n" +
            "   - Create Layer If Missing: on = the Drawing Layer is created when it\r\n" +
            "     doesn't exist; off = the command stops before importing.\r\n" +
            "   - Shapefile geometry is 2D (Z = 0).\r\n" +
            "   - Save one preset per file/layer combination and turn on Ask For Preset,\r\n" +
            "     or use the presets as steps in KHASEQUENCEBUILDER.\r\n" +
            "\r\n" +
            "IF NOTHING IMPORTS:\r\n" +
            "   The command line lists every format it tried and what each reported.\r\n" +
            "   Typical causes: the .shx or .dbf is missing, the file is open in another\r\n" +
            "   program, the file type is wrong, or the drawing has no coordinate system\r\n" +
            "   (MAPCSASSIGN). Try the same file with the normal MAPIMPORT dialog - if\r\n" +
            "   that also fails, the problem is the file.";
    }
}
