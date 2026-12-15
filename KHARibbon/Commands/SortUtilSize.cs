// SORTUTILSIZE - Sort utility lines into layers by pipe size
// C# (AutoCAD / Civil 3D .NET) conversion of the "Sort Utility Lines into Layers by Pipe Size" KHA script
// (KH_UTILSIZE, Sort Utility Lines into Layers by Pipe Size_v2).
// Reads each utility line's pipe diameter from its Map Object Data and moves it to a size-specific layer such as
// V-WATR-PIPE-8IN, creating the sized layer by cloning the base layer (color, linetype, lineweight, transparency,
// plot style, plottable, description) when it does not exist yet. Object Data tables are mapped to base layers:
// storm, sanitary gravity, water and force/pressure mains (see KH_BaseLayer). Water lines of 2" or less and sizes
// not in the standard size list are flagged. Every object is logged, and a results CSV can be written.
//
// COMMANDS:
//   SORTUTILSIZE          - run the command
//   SORTUTILSIZESETTINGS  - open the settings window (Setting | Value | Description)
//   Prompt User (in Prompt Defaults) checked = ask every question each run (as the script does).
//   Unchecked = no questions: Mode, Process and Output CSV take their default answers from the settings, and a
//   mapped Object Data table without a field named Diameter Field Name is skipped (noted in the log). With
//   Process = Selection you are still asked to pick the lines.
//
//   Ask For Preset (preset bar at the top of the settings window) checked = the command line first
//   asks for a saved preset name to run with (Enter = Skip, use the current settings; ? = list presets).
//
// This one file holds the SORTUTILSIZE command, the SORTUTILSIZESETTINGS command and the options unique
// to SORTUTILSIZE (SortUtilSizeSettings class at the bottom). The settings window, Prompt Defaults,
// presets and Excel export/import come from KhaSettingsMenu.cs and KhaSettingsBase.cs.
// Settings are saved to %APPDATA%\KHARibbon\SortUtilSizeSettings.json
//
// HOW TO USE:
//   1. Save the drawing (the log and CSV are written in the drawing's folder). It must not be read-only.
//   2. Mode [Test/Apply] (default Test): Test only reports what would change; Apply moves the objects.
//   3. Process [Selection/Layers] (default Selection): Selection asks you to pick lines, polylines, arcs and
//      splines; Layers takes every such object on the four base layers.
//   4. For any mapped Object Data table without a field named Diameter, pick the diameter field by number, or Skip.
//   5. Output results CSV? (default No).
//   6. Read the summary: scanned / changed / already correct / skipped (with reasons), layers created and flags.
//      Esc at any prompt cancels before anything is changed.
//
// NOTES:
//   - Objects are processed in batches of Batch Size; the run stops if Max Same Errors objects in a row fail with the
//     same error, and the error is shown in the summary.
//   - If an object has records in more than one mapped table, the first valid diameter wins (table order from the
//     drawing); the others are noted.
//   - Diameters are rounded to Size Decimals places; values <= 0 or above Max Diameter are treated as invalid.
//   - The table-to-layer mapping is in KH_BaseLayer below.
//   - Needs Map 3D / Civil 3D: uses Map Object Data (ManagedMapApi.dll, already referenced by the project).
//   - The script's check that the active document is the one locked by the script host is not needed in a
//     ribbon command (AutoCAD locks the active document for the command) and was left out.
//
// The code inside Execute() is carried over from the script almost line for line (same steps, prompts,
// checks, log, CSV and summary).

#nullable disable

using System;
using System.ComponentModel;
using System.Text.Json.Serialization;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: CommandClass(typeof(KHARibbon.SortUtilSizeCommand))]

namespace KHARibbon
{
    // =====================================================================
    //  COMMAND  (SORTUTILSIZE)
    // =====================================================================
    public class SortUtilSizeCommand
    {
        // Opens the universal settings window with the SORTUTILSIZE options
        [CommandMethod("SORTUTILSIZESETTINGS")]
        public void ShowSettings() => KhaSettingsMenu.Show<SortUtilSizeSettings>();

        [CommandMethod("SORTUTILSIZE", CommandFlags.Modal)]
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
                result = "SORTUTILSIZE error: " + ex.Message;
            }
            if (!string.IsNullOrEmpty(result)) ed.WriteMessage("\n" + result + "\n");
        }

        static string Execute(Document doc)
        {
            // ---------------- SETTINGS (edit with SORTUTILSIZESETTINGS) ----------------
            // ForRun handles Ask For Preset (this run only - nothing is saved).
            SortUtilSizeSettings S = SortUtilSizeSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
            if (cancelled) return "SORTUTILSIZE cancelled.";
            string StormLayer         = S.StormLayer ?? "";                    // base layer for storm lines
            string SewerLayer         = S.SewerLayer ?? "";                    // base layer for sanitary gravity mains
            string WaterLayer         = S.WaterLayer ?? "";                    // base layer for water mains
            string ForceMainLayer     = S.ForceMainLayer ?? "";                // base layer for force / pressure mains
            string LayerSizeSuffix    = S.LayerSizeSuffix ?? "";               // new layer = base layer + "-" + size + this (e.g. V-FM-8IN)
            string DiameterFieldName  = S.DiameterFieldName ?? "";             // Object Data field read automatically (otherwise you are asked)
            int    SizeDecimals       = S.SizeDecimals;                        // diameter rounding (decimal places)
            decimal MaxDiameter       = (decimal)S.MaxDiameter;                // diameters above this are treated as invalid (in)
            decimal WaterCheckInches  = (decimal)S.WaterCheckInches;           // water lines this size or smaller are flagged CHECK WATER SIZE
            string StandardSizes      = S.StandardSizes ?? "";                 // sizes not listed are flagged NONSTANDARD
            string DefaultMode        = S.DefaultMode.ToString();              // default answer at Mode: Test or Apply
            string DefaultProcess     = S.DefaultProcess.ToString();           // default answer at Process: Selection or Layers
            bool   DefaultCsv         = S.DefaultCsv;                          // default answer at "Output results CSV?" (false = No)
            int    BatchSize          = S.BatchSize;                           // objects per transaction
            int    MaxSameErrors      = S.MaxSameErrors;                       // stop after this many consecutive objects fail with the same error
            string LogFileName        = string.IsNullOrWhiteSpace(S.LogFileName) ? "UtilSize_log.txt" : S.LogFileName;      // log file name, saved in the drawing's folder
            string CsvFileName        = string.IsNullOrWhiteSpace(S.CsvFileName) ? "UtilSize_Results.csv" : S.CsvFileName; // results CSV name, saved in the drawing's folder
            bool   PromptForAnswers   = S.PromptUser;                          // false = every prompt takes its default answer
            // ---------------------------------------------------------------------------

            if (presetUsed.Length > 0) doc.Editor.WriteMessage("\nSORTUTILSIZE: preset \"" + presetUsed + "\".");
            if (!PromptForAnswers) doc.Editor.WriteMessage("\nSORTUTILSIZE: Prompt User is off - every question takes its default answer.");

            // Prompt User off: a keyword prompt is not shown; None = use the default answer
            (PromptStatus Status, string StringResult) AskKeywords(PromptKeywordOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.None, "");
                PromptResult result = doc.Editor.GetKeywords(options);
                return (result.Status, result.StringResult);
            }

            // Prompt User off: the diameter field prompt answers Skip (the table is skipped and logged)
            (PromptStatus Status, string StringResult) AskField(PromptStringOptions options)
            {
                if (!PromptForAnswers) return (PromptStatus.OK, "Skip");
                PromptResult result = doc.Editor.GetString(options);
                return (result.Status, result.StringResult);
            }

            // ======================= HELPER FUNCTIONS =======================
            string KH_BaseLayer(string tableName)
            {
                if (tableName.Equals("Service_Laterals_line", System.StringComparison.OrdinalIgnoreCase))
                    return "";

                if (tableName.IndexOf("POINT", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    tableName.EndsWith("_PNT", System.StringComparison.OrdinalIgnoreCase) ||
                    tableName.EndsWith("_PTS", System.StringComparison.OrdinalIgnoreCase))
                    return "";

                if (tableName.Equals("Storm_Lines_line", System.StringComparison.OrdinalIgnoreCase))
                    return StormLayer;

                if (tableName.Equals("GravityMain_line", System.StringComparison.OrdinalIgnoreCase) ||
                    tableName.Equals("Sanitary_Gravity_Mains", System.StringComparison.OrdinalIgnoreCase))
                    return SewerLayer;

                if (tableName.Equals("Water_Mains_line", System.StringComparison.OrdinalIgnoreCase) ||
                    tableName.Equals("Water_Mains", System.StringComparison.OrdinalIgnoreCase))
                    return WaterLayer;

                if (tableName.Equals("Forcemains_line", System.StringComparison.OrdinalIgnoreCase) ||
                    tableName.Equals("Saniary_Pressure_Mains", System.StringComparison.OrdinalIgnoreCase) ||
                    tableName.IndexOf("FORCE", System.StringComparison.OrdinalIgnoreCase) >= 0 ||
                    tableName.IndexOf("PRESSURE", System.StringComparison.OrdinalIgnoreCase) >= 0)
                    return ForceMainLayer;

                return "";
            }

            void KH_Log(System.IO.StreamWriter writer, string message)
            {
                string[] lines = (message ?? "")
                    .Replace("\r\n", "\n")
                    .Replace("\r", "\n")
                    .Split(new char[] { '\n' });

                foreach (string line in lines)
                {
                    writer.WriteLine(line);
                    writer.Flush();
                }
            }

            string KH_CsvCell(string value)
            {
                return "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
            }

            string KH_ErrorCodes(System.Exception exception)
            {
                System.Text.StringBuilder codes = new System.Text.StringBuilder();

                for (System.Exception current = exception; current != null; current = current.InnerException)
                {
                    System.Reflection.PropertyInfo property = current.GetType().GetProperty("ErrorCode");
                    if (property != null && property.CanRead && property.GetIndexParameters().Length == 0)
                    {
                        object value = property.GetValue(current);
                        if (codes.Length > 0)
                            codes.Append("; ");

                        codes.Append(current.GetType().FullName);
                        codes.Append(".ErrorCode=");
                        codes.Append(System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture));
                    }

                    Autodesk.AutoCAD.Runtime.Exception acadException =
                        current as Autodesk.AutoCAD.Runtime.Exception;

                    if (acadException != null)
                    {
                        if (codes.Length > 0)
                            codes.Append("; ");

                        codes.Append("ErrorStatus=");
                        codes.Append(acadException.ErrorStatus.ToString());
                    }
                }

                return codes.ToString();
            }

            // ======================= 1. CHECKS AND SETUP =======================
            Document activeDocument = doc;

            if (activeDocument == null)
                return "SORTUTILSIZE: No active drawing.";

            Editor activeEditor = activeDocument.Editor;
            Database activeDatabase = activeDocument.Database;

            if (activeDocument.IsReadOnly)
            {
                activeEditor.WriteMessage("\nDRAWING IS READ-ONLY");
                return "DRAWING IS READ-ONLY";
            }

            string drawingPath = activeDatabase.Filename;
            if (string.IsNullOrWhiteSpace(drawingPath) ||
                !System.IO.Path.IsPathFullyQualified(drawingPath))
                return "SORTUTILSIZE: Save the drawing first so its folder can receive the log and results CSV.";

            string drawingFolder = System.IO.Path.GetDirectoryName(drawingPath);
            if (string.IsNullOrWhiteSpace(drawingFolder) || !System.IO.Directory.Exists(drawingFolder))
                return "SORTUTILSIZE: The drawing folder is unavailable.";

            string logPath = System.IO.Path.Combine(drawingFolder, LogFileName);
            string csvPath = System.IO.Path.Combine(drawingFolder, CsvFileName);
            System.Globalization.CultureInfo invariant = System.Globalization.CultureInfo.InvariantCulture;

            System.Collections.Generic.HashSet<decimal> standardSizes =
                new System.Collections.Generic.HashSet<decimal>();
            foreach (string sizeEntry in (StandardSizes ?? "").Split(new[] { ',' }))
            {
                decimal standardSize;
                if (decimal.TryParse(sizeEntry.Trim(), System.Globalization.NumberStyles.Float, invariant, out standardSize))
                    standardSizes.Add(standardSize);
            }

            System.Collections.Generic.SortedDictionary<string, long> skippedReasons =
                new System.Collections.Generic.SortedDictionary<string, long>(
                    System.StringComparer.OrdinalIgnoreCase);

            System.Collections.Generic.SortedDictionary<string, long> plannedLayerMoves =
                new System.Collections.Generic.SortedDictionary<string, long>(
                    System.StringComparer.OrdinalIgnoreCase);

            System.Collections.Generic.HashSet<string> createdLayers =
                new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);

            long scanned = 0;
            long changed = 0;
            long alreadyCorrect = 0;
            long skipped = 0;
            long flaggedObjects = 0;
            long waterFlags = 0;
            long nonstandardFlags = 0;

            int consecutiveFailures = 0;
            string previousFailureKey = "";
            string stoppedError = "";
            bool stopRequested = false;
            bool apply = false;
            bool outputCsv = false;

            System.Text.StringBuilder summary = new System.Text.StringBuilder();
            System.Text.StringBuilder csvResult = new System.Text.StringBuilder();

            using (System.IO.StreamWriter log = new System.IO.StreamWriter(
                logPath, false, new System.Text.UTF8Encoding(false)))
            {
                log.AutoFlush = true;
                KH_Log(log, "SORTUTILSIZE");
                KH_Log(log, "Drawing: " + drawingPath);
                KH_Log(log, "Started: " + System.DateTime.Now.ToString("O", invariant));

                // ======================= 2. PROMPTS AND OBJECT SELECTION =======================
                bool defaultApply = DefaultMode.Trim().Equals("Apply", System.StringComparison.OrdinalIgnoreCase);
                PromptKeywordOptions modeOptions = new PromptKeywordOptions("\nMode [Test/Apply] ");
                modeOptions.Keywords.Add("Test");
                modeOptions.Keywords.Add("Apply");
                modeOptions.Keywords.Default = defaultApply ? "Apply" : "Test";
                modeOptions.AllowNone = true;

                var modeResult = AskKeywords(modeOptions);
                if (modeResult.Status != PromptStatus.OK && modeResult.Status != PromptStatus.None)
                {
                    KH_Log(log, "Cancelled at Mode. No objects processed.");
                    return "SORTUTILSIZE cancelled. No objects processed.";
                }

                apply = modeResult.Status == PromptStatus.OK
                    ? modeResult.StringResult.Equals("Apply", System.StringComparison.OrdinalIgnoreCase)
                    : defaultApply;

                KH_Log(log, "Mode: " + (apply ? "Apply" : "Test"));

                PromptKeywordOptions processOptions =
                    new PromptKeywordOptions("\nProcess [Selection/Layers] ");
                processOptions.Keywords.Add("Selection");
                processOptions.Keywords.Add("Layers");
                bool defaultLayers = DefaultProcess.Trim().Equals("Layers", System.StringComparison.OrdinalIgnoreCase);
                processOptions.Keywords.Default = defaultLayers ? "Layers" : "Selection";
                processOptions.AllowNone = true;

                var processResult = AskKeywords(processOptions);
                if (processResult.Status != PromptStatus.OK && processResult.Status != PromptStatus.None)
                {
                    KH_Log(log, "Cancelled at Process. No objects processed.");
                    return "SORTUTILSIZE cancelled. No objects processed.";
                }

                bool processLayers = processResult.Status == PromptStatus.OK
                    ? processResult.StringResult.Equals("Layers", System.StringComparison.OrdinalIgnoreCase)
                    : defaultLayers;

                KH_Log(log, "Process: " + (processLayers ? "Layers" : "Selection"));

                TypedValue[] filterValues = processLayers
                    ? new TypedValue[]
                    {
                        new TypedValue((int)DxfCode.Start, "LINE,LWPOLYLINE,POLYLINE,ARC,SPLINE"),
                        new TypedValue(
                            (int)DxfCode.LayerName,
                            StormLayer + "," + SewerLayer + "," + WaterLayer + "," + ForceMainLayer)
                    }
                    : new TypedValue[]
                    {
                        new TypedValue((int)DxfCode.Start, "LINE,LWPOLYLINE,POLYLINE,ARC,SPLINE")
                    };

                SelectionFilter selectionFilter = new SelectionFilter(filterValues);
                PromptSelectionResult selectionResult;

                if (processLayers)
                {
                    selectionResult = activeEditor.SelectAll(selectionFilter);
                }
                else
                {
                    PromptSelectionOptions selectionOptions = new PromptSelectionOptions();
                    selectionOptions.MessageForAdding =
                        "\nSelect utility lines, polylines, arcs and splines: ";
                    selectionResult = activeEditor.GetSelection(selectionOptions, selectionFilter);
                }

                System.Collections.Generic.List<ObjectId> objectIds =
                    new System.Collections.Generic.List<ObjectId>();

                if (selectionResult.Status == PromptStatus.OK)
                {
                    System.Collections.Generic.HashSet<ObjectId> seenIds =
                        new System.Collections.Generic.HashSet<ObjectId>();

                    foreach (ObjectId id in selectionResult.Value.GetObjectIds())
                    {
                        if (seenIds.Add(id))
                            objectIds.Add(id);
                    }
                }
                else if (!processLayers || selectionResult.Status == PromptStatus.Cancel)
                {
                    KH_Log(log, "Cancelled at object selection. No objects processed.");
                    return "SORTUTILSIZE cancelled. No objects processed.";
                }

                // ======================= 3. MAP OBJECT DATA TABLES TO BASE LAYERS =======================
                Autodesk.Gis.Map.ObjectData.Tables odTables =
                    Autodesk.Gis.Map.HostMapApplicationServices.Application.ActiveProject.ODTables;

                System.Collections.Generic.List<(string Name, string BaseLayer, int DiameterField)> mappings =
                    new System.Collections.Generic.List<(string Name, string BaseLayer, int DiameterField)>();

                foreach (string tableName in odTables.GetTableNames())
                {
                    string baseLayer = KH_BaseLayer(tableName);
                    if (baseLayer.Length == 0)
                        continue;

                    Autodesk.Gis.Map.ObjectData.Table table = odTables[tableName];
                    Autodesk.Gis.Map.ObjectData.FieldDefinitions fields = table.FieldDefinitions;
                    int diameterField = -1;

                    for (int fieldIndex = 0; fieldIndex < fields.Count; fieldIndex++)
                    {
                        if (fields[fieldIndex].Name.Equals(
                            DiameterFieldName, System.StringComparison.OrdinalIgnoreCase))
                        {
                            diameterField = fieldIndex;
                            break;
                        }
                    }

                    if (diameterField < 0)
                    {
                        activeEditor.WriteMessage("\nFields in [" + tableName + "] (1-based):");
                        KH_Log(log, "Fields in [" + tableName + "] (1-based):");

                        for (int fieldIndex = 0; fieldIndex < fields.Count; fieldIndex++)
                        {
                            string fieldLine = (fieldIndex + 1).ToString(invariant) +
                                ": " + fields[fieldIndex].Name;
                            activeEditor.WriteMessage("\n" + fieldLine);
                            KH_Log(log, fieldLine);
                        }

                        if (fields.Count == 0)
                            activeEditor.WriteMessage("\nNo fields are defined; enter Skip.");

                        while (true)
                        {
                            PromptStringOptions fieldOptions = new PromptStringOptions(
                                "\nDiameter field for [" + tableName + "] (number, or Skip): ");
                            fieldOptions.AllowSpaces = false;

                            var fieldResult = AskField(fieldOptions);
                            if (fieldResult.Status != PromptStatus.OK)
                            {
                                KH_Log(log, "Cancelled at diameter field selection. No objects processed.");
                                return "SORTUTILSIZE cancelled. No objects processed.";
                            }

                            string answer = (fieldResult.StringResult ?? "").Trim();
                            if (answer.Equals("Skip", System.StringComparison.OrdinalIgnoreCase))
                                break;

                            int fieldNumber;
                            if (int.TryParse(
                                answer,
                                System.Globalization.NumberStyles.Integer,
                                invariant,
                                out fieldNumber) &&
                                fieldNumber >= 1 && fieldNumber <= fields.Count)
                            {
                                diameterField = fieldNumber - 1;
                                break;
                            }

                            activeEditor.WriteMessage(
                                "\nEnter a listed field number, or Skip. Only Skip skips this table.");
                        }
                    }

                    mappings.Add((tableName, baseLayer, diameterField));
                    KH_Log(log, "Mapping: " + tableName + " -> " + baseLayer +
                        "; diameter field: " +
                        (diameterField < 0
                            ? "Skip"
                            : (diameterField + 1).ToString(invariant) +
                                " (" + fields[diameterField].Name + ")"));
                }

                PromptKeywordOptions csvOptions =
                    new PromptKeywordOptions("\nOutput results CSV? [Yes/No] ");
                csvOptions.Keywords.Add("Yes");
                csvOptions.Keywords.Add("No");
                csvOptions.Keywords.Default = DefaultCsv ? "Yes" : "No";
                csvOptions.AllowNone = true;

                var csvPrompt = AskKeywords(csvOptions);
                if (csvPrompt.Status != PromptStatus.OK && csvPrompt.Status != PromptStatus.None)
                {
                    KH_Log(log, "Cancelled at CSV prompt. No objects processed.");
                    return "SORTUTILSIZE cancelled. No objects processed.";
                }

                outputCsv = csvPrompt.Status == PromptStatus.OK
                    ? csvPrompt.StringResult.Equals("Yes", System.StringComparison.OrdinalIgnoreCase)
                    : DefaultCsv;

                KH_Log(log, "CSV: " + (outputCsv ? csvPath : "No"));
                KH_Log(log, "Candidate objects: " + objectIds.Count.ToString(invariant));
                KH_Log(log, "Mapped tables are evaluated in GetTableNames order.");

                // ======================= 4. READ DIAMETERS AND MOVE OBJECTS (in batches) =======================
                using (System.IO.StreamWriter csv = outputCsv
                    ? new System.IO.StreamWriter(csvPath, false, new System.Text.UTF8Encoding(false))
                    : null)
                {
                    if (csv != null)
                    {
                        csv.AutoFlush = true;
                        string header =
                            "Handle,OD Table,Original Layer,Raw Diameter,Size (in),New Layer,Result,Note";
                        csv.WriteLine(header);
                        csvResult.AppendLine(header);
                    }

                    int batchSize = BatchSize > 0 ? BatchSize : 200;
                    for (int batchStart = 0; batchStart < objectIds.Count && !stopRequested; batchStart += batchSize)
                    {
                        int batchEnd = System.Math.Min(batchStart + batchSize, objectIds.Count);

                        using (Transaction transaction = activeDatabase.TransactionManager.StartTransaction())
                        {
                            LayerTable layerTable =
                                (LayerTable)transaction.GetObject(activeDatabase.LayerTableId, OpenMode.ForRead);

                            for (int objectIndex = batchStart; objectIndex < batchEnd; objectIndex++)
                            {
                                ObjectId objectId = objectIds[objectIndex];
                                string handle = objectId.ToString();
                                string originalLayer = "";
                                string selectedTable = "";
                                string rawDiameter = "";
                                string sizeText = "";
                                string newLayerName = "";
                                string currentTable = "";
                                string step = "OPEN OBJECT";
                                string action = "SKIPPED";
                                string skipReason = "";
                                bool objectFailed = false;
                                bool checkWater = false;
                                bool nonstandard = false;

                                System.Collections.Generic.List<string> notes =
                                    new System.Collections.Generic.List<string>();

                                scanned++;

                                try
                                {
                                    handle = objectId.Handle.ToString();
                                    Autodesk.AutoCAD.DatabaseServices.Entity entity =
                                        transaction.GetObject(objectId, OpenMode.ForRead)
                                            as Autodesk.AutoCAD.DatabaseServices.Entity;

                                    if (entity == null)
                                    {
                                        skipReason = "NOT AN ENTITY";
                                    }
                                    else
                                    {
                                        originalLayer = entity.Layer;

                                        bool supported = entity is Line || entity is Polyline ||
                                            entity is Polyline2d || entity is Polyline3d ||
                                            entity is Arc || entity is Spline;

                                        if (!supported)
                                        {
                                            skipReason = "UNSUPPORTED ENTITY";
                                        }
                                        else
                                        {
                                            bool foundRecords = false;
                                            bool foundEnabledRecords = false;
                                            bool foundValid = false;
                                            bool haveFirstRaw = false;
                                            decimal diameter = 0m;
                                            string selectedBase = "";

                                            System.Collections.Generic.List<string> tablesWithRecords =
                                                new System.Collections.Generic.List<string>();

                                            foreach ((string Name, string BaseLayer, int DiameterField) mapping in mappings)
                                            {
                                                currentTable = mapping.Name;
                                                step = "GET OBJECT DATA RECORDS";
                                                Autodesk.Gis.Map.ObjectData.Table table = odTables[mapping.Name];

                                                using (Autodesk.Gis.Map.ObjectData.Records records =
                                                    table.GetObjectTableRecords(
                                                        0,
                                                        objectId,
                                                        Autodesk.Gis.Map.Constants.OpenMode.OpenForRead,
                                                        false))
                                                {
                                                    if (records.Count == 0)
                                                        continue;

                                                    foundRecords = true;
                                                    tablesWithRecords.Add(mapping.Name);

                                                    if (selectedTable.Length == 0)
                                                        selectedTable = mapping.Name;

                                                    if (mapping.DiameterField < 0)
                                                    {
                                                        string skippedTableNote =
                                                            "TABLE SKIPPED [" + mapping.Name +
                                                            "] (Diameter field: Skip)";
                                                        notes.Add(skippedTableNote);
                                                        KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                            originalLayer + "; " + skippedTableNote);
                                                        continue;
                                                    }

                                                    foundEnabledRecords = true;
                                                    step = "READ OBJECT DATA VALUES";

                                                    foreach (Autodesk.Gis.Map.ObjectData.Record record in records)
                                                    {
                                                        string recordDiameter = "";
                                                        bool diameterPresent = false;

                                                        for (int i = 0; i < record.Count; i++)
                                                        {
                                                            Autodesk.Gis.Map.Utilities.MapValue value = record[i];
                                                            string converted = "";

                                                            if (value != null)
                                                            {
                                                                switch (value.Type)
                                                                {
                                                                    case Autodesk.Gis.Map.Constants.DataType.Integer:
                                                                        converted = value.Int32Value.ToString(invariant);
                                                                        break;
                                                                    case Autodesk.Gis.Map.Constants.DataType.Real:
                                                                        converted = value.DoubleValue.ToString("R", invariant);
                                                                        break;
                                                                    case Autodesk.Gis.Map.Constants.DataType.Character:
                                                                        converted = value.StrValue ?? "";
                                                                        break;
                                                                }
                                                            }

                                                            if (i == mapping.DiameterField)
                                                            {
                                                                recordDiameter = converted;
                                                                diameterPresent = true;
                                                            }
                                                        }

                                                        if (!haveFirstRaw)
                                                        {
                                                            rawDiameter = recordDiameter;
                                                            selectedTable = mapping.Name;
                                                            haveFirstRaw = true;
                                                        }

                                                        decimal parsed = 0m;
                                                        bool valid = diameterPresent &&
                                                            decimal.TryParse(
                                                                recordDiameter.Trim(),
                                                                System.Globalization.NumberStyles.Float,
                                                                invariant,
                                                                out parsed);

                                                        if (!valid)
                                                            parsed = 0m;

                                                        decimal rounded = valid
                                                            ? decimal.Round(
                                                                parsed, SizeDecimals, System.MidpointRounding.AwayFromZero)
                                                            : 0m;

                                                        valid = valid && parsed > 0m && parsed <= MaxDiameter &&
                                                            rounded > 0m;

                                                        if (!valid)
                                                        {
                                                            string invalidNote =
                                                                "NO VALID DIAMETER [" + recordDiameter + "]";
                                                            if (!diameterPresent)
                                                                invalidNote += " (field absent from record)";
                                                            else if (parsed > 0m && parsed <= MaxDiameter && rounded == 0m)
                                                                invalidNote += " (rounds to zero)";

                                                            notes.Add(mapping.Name + ": " + invalidNote);
                                                            KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                                originalLayer + "; Table=" + mapping.Name +
                                                                "; " + invalidNote);
                                                            continue;
                                                        }

                                                        if (!foundValid)
                                                        {
                                                            foundValid = true;
                                                            diameter = rounded;
                                                            rawDiameter = recordDiameter;
                                                            selectedTable = mapping.Name;
                                                            selectedBase = mapping.BaseLayer;
                                                        }
                                                        else
                                                        {
                                                            KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                                originalLayer + "; Table=" + mapping.Name +
                                                                "; ADDITIONAL VALID DIAMETER [" +
                                                                recordDiameter + "] ignored; first valid table=" +
                                                                selectedTable);
                                                        }
                                                    }
                                                }
                                            }

                                            if (foundValid)
                                            {
                                                foreach (string otherTable in tablesWithRecords)
                                                {
                                                    if (otherTable.Equals(
                                                        selectedTable, System.StringComparison.OrdinalIgnoreCase))
                                                        continue;

                                                    string otherNote = "OTHER MAPPED TABLE [" + otherTable +
                                                        "] ignored; using [" + selectedTable + "]";
                                                    notes.Add(otherNote);
                                                    KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                        originalLayer + "; " + otherNote);
                                                }

                                                currentTable = selectedTable;
                                                step = "FORMAT SIZE";
                                                sizeText = diameter.ToString("0.##", invariant);
                                                newLayerName = selectedBase + "-" + sizeText + LayerSizeSuffix;

                                                checkWater = selectedBase.Equals(
                                                    WaterLayer, System.StringComparison.OrdinalIgnoreCase) &&
                                                    diameter <= WaterCheckInches;

                                                nonstandard = !standardSizes.Contains(diameter);

                                                if (checkWater)
                                                {
                                                    string flag = "CHECK WATER SIZE [" + rawDiameter + "]";
                                                    notes.Add(flag);
                                                    KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                        originalLayer + "; Table=" + selectedTable +
                                                        "; " + flag);
                                                }

                                                if (nonstandard)
                                                {
                                                    string flag = "NONSTANDARD SIZE [" + rawDiameter + "]";
                                                    notes.Add(flag);
                                                    KH_Log(log, "Handle=" + handle + "; Layer=" +
                                                        originalLayer + "; Table=" + selectedTable +
                                                        "; " + flag);
                                                }

                                                if (originalLayer.Equals(
                                                    newLayerName, System.StringComparison.OrdinalIgnoreCase))
                                                {
                                                    action = "ALREADY CORRECT";
                                                }
                                                else if (!apply)
                                                {
                                                    step = "PLAN LAYER";
                                                    if (!layerTable.Has(newLayerName))
                                                    {
                                                        long moveCount;
                                                        plannedLayerMoves.TryGetValue(newLayerName, out moveCount);
                                                        plannedLayerMoves[newLayerName] = moveCount + 1;
                                                    }

                                                    action = "WOULD CHANGE";
                                                }
                                                else
                                                {
                                                    step = "OPEN OBJECT FOR WRITE";
                                                    entity.UpgradeOpen();

                                                    if (!createdLayers.Contains(newLayerName) &&
                                                        !layerTable.Has(newLayerName))
                                                    {
                                                        step = "READ CLONE SOURCE LAYER";
                                                        ObjectId sourceLayerId = layerTable.Has(selectedBase)
                                                            ? layerTable[selectedBase]
                                                            : entity.LayerId;

                                                        LayerTableRecord sourceLayer =
                                                            (LayerTableRecord)transaction.GetObject(
                                                                sourceLayerId, OpenMode.ForRead);

                                                        step = "CREATE SIZED LAYER";
                                                        if (!layerTable.IsWriteEnabled)
                                                            layerTable.UpgradeOpen();

                                                        using (LayerTableRecord newLayer = new LayerTableRecord())
                                                        {
                                                            newLayer.Name = newLayerName;
                                                            layerTable.Add(newLayer);
                                                            transaction.AddNewlyCreatedDBObject(newLayer, true);
                                                            createdLayers.Add(newLayerName);

                                                            try
                                                            {
                                                                newLayer.Color = sourceLayer.Color;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [Color] [" +
                                                                    exception.ToString() + "]");
                                                            }

                                                            try
                                                            {
                                                                newLayer.LinetypeObjectId = sourceLayer.LinetypeObjectId;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [LinetypeObjectId] [" +
                                                                    exception.ToString() + "]");
                                                            }

                                                            try
                                                            {
                                                                newLayer.LineWeight = sourceLayer.LineWeight;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [LineWeight] [" +
                                                                    exception.ToString() + "]");
                                                            }

                                                            try
                                                            {
                                                                newLayer.Transparency = sourceLayer.Transparency;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [Transparency] [" +
                                                                    exception.ToString() + "]");
                                                            }

                                                            if (!activeDatabase.PlotStyleMode)
                                                            {
                                                                try
                                                                {
                                                                    newLayer.PlotStyleName = sourceLayer.PlotStyleName;
                                                                }
                                                                catch (System.Exception exception)
                                                                {
                                                                    KH_Log(log, "Layer=[" + newLayerName +
                                                                        "]; LAYER PROPERTY NOT COPIED [PlotStyleName] [" +
                                                                        exception.ToString() + "]");
                                                                }
                                                            }

                                                            try
                                                            {
                                                                newLayer.IsPlottable = sourceLayer.IsPlottable;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [IsPlottable] [" +
                                                                    exception.ToString() + "]");
                                                            }

                                                            try
                                                            {
                                                                newLayer.Description = sourceLayer.Description;
                                                            }
                                                            catch (System.Exception exception)
                                                            {
                                                                KH_Log(log, "Layer=[" + newLayerName +
                                                                    "]; LAYER PROPERTY NOT COPIED [Description] [" +
                                                                    exception.ToString() + "]");
                                                            }
                                                        }

                                                        KH_Log(log, "LAYER CREATED [" + newLayerName +
                                                            "] cloned from [" + sourceLayer.Name + "]");
                                                    }

                                                    step = "CHANGE OBJECT LAYER";
                                                    entity.Layer = newLayerName;
                                                    action = "CHANGED";
                                                }
                                            }
                                            else
                                            {
                                                skipReason = !foundRecords
                                                    ? "NO MAPPED OBJECT DATA"
                                                    : !foundEnabledRecords
                                                        ? "DIAMETER FIELD SKIPPED"
                                                        : "NO VALID DIAMETER";
                                            }
                                        }
                                    }
                                }
                                catch (System.Exception exception)
                                {
                                    objectFailed = true;
                                    action = "SKIPPED";
                                    skipReason = "OBJECT ERROR";

                                    string codes = KH_ErrorCodes(exception);
                                    string failureKey = exception.GetType().FullName + "|" +
                                        exception.Message + "|" + codes;

                                    if (failureKey.Equals(previousFailureKey, System.StringComparison.Ordinal))
                                        consecutiveFailures++;
                                    else
                                    {
                                        previousFailureKey = failureKey;
                                        consecutiveFailures = 1;
                                    }

                                    string details = "Handle=" + handle + "; Layer=" + originalLayer +
                                        "; Table=" + currentTable + "; Step=" + step +
                                        (codes.Length == 0 ? "" : "; " + codes) +
                                        System.Environment.NewLine + exception.ToString();

                                    KH_Log(log, "OBJECT ERROR");
                                    KH_Log(log, details);

                                    notes.Add("ERROR at " + step + ": " +
                                        exception.GetType().FullName + ": " + exception.Message +
                                        (codes.Length == 0 ? "" : "; " + codes));

                                    if (consecutiveFailures >= MaxSameErrors)
                                    {
                                        stopRequested = true;
                                        stoppedError = details;
                                        KH_Log(log, "STOPPED: " + MaxSameErrors + " objects in a row failed with the same error.");
                                    }
                                }

                                if (!objectFailed)
                                {
                                    consecutiveFailures = 0;
                                    previousFailureKey = "";
                                }

                                if (checkWater)
                                    waterFlags++;
                                if (nonstandard)
                                    nonstandardFlags++;
                                if (checkWater || nonstandard)
                                    flaggedObjects++;

                                if (action == "CHANGED" || action == "WOULD CHANGE")
                                    changed++;
                                else if (action == "ALREADY CORRECT")
                                    alreadyCorrect++;
                                else
                                {
                                    skipped++;
                                    if (skipReason.Length == 0)
                                        skipReason = "UNSPECIFIED";

                                    long reasonCount;
                                    skippedReasons.TryGetValue(skipReason, out reasonCount);
                                    skippedReasons[skipReason] = reasonCount + 1;
                                    notes.Add(skipReason);
                                }

                                string csvAction = action;
                                if ((checkWater || nonstandard) && action != "SKIPPED")
                                {
                                    csvAction = "FLAG";
                                    notes.Insert(0, action);
                                }

                                string noteText = string.Join("; ", notes);

                                KH_Log(log, "Handle=" + handle + "; Layer=" + originalLayer +
                                    "; Table=" + selectedTable + "; Raw Diameter=[" + rawDiameter +
                                    "]; Size=" + sizeText + "; New Layer=" + newLayerName +
                                    "; " + action + (noteText.Length == 0 ? "" : "; " + noteText));

                                if (csv != null)
                                {
                                    string row = string.Join(",", new string[]
                                    {
                                        KH_CsvCell(handle),
                                        KH_CsvCell(selectedTable),
                                        KH_CsvCell(originalLayer),
                                        KH_CsvCell(rawDiameter),
                                        KH_CsvCell(sizeText),
                                        KH_CsvCell(newLayerName),
                                        KH_CsvCell(csvAction),
                                        KH_CsvCell(noteText)
                                    });

                                    csv.WriteLine(row);
                                    csvResult.AppendLine(row);
                                }

                                if (stopRequested)
                                    break;
                            }

                            transaction.Commit();
                        }

                        KH_Log(log, "Batch completed; scanned so far: " + scanned.ToString(invariant));
                    }
                }

                // ======================= 5. SUMMARY =======================
                summary.AppendLine("SORTUTILSIZE — " + (apply ? "Apply" : "Test"));
                summary.AppendLine("Objects scanned: " + scanned.ToString(invariant));
                summary.AppendLine((apply ? "Changed: " : "Would change: ") + changed.ToString(invariant));
                summary.AppendLine("Already correct: " + alreadyCorrect.ToString(invariant));
                summary.AppendLine("Skipped: " + skipped.ToString(invariant));

                foreach (System.Collections.Generic.KeyValuePair<string, long> reason in skippedReasons)
                    summary.AppendLine("  " + reason.Key + ": " + reason.Value.ToString(invariant));

                summary.AppendLine((apply ? "Layers created: " : "Layers would create: ") +
                    (apply ? createdLayers.Count : plannedLayerMoves.Count).ToString(invariant));

                summary.AppendLine("Flagged objects: " + flaggedObjects.ToString(invariant));
                summary.AppendLine("  CHECK WATER SIZE: " + waterFlags.ToString(invariant));
                summary.AppendLine("  NONSTANDARD SIZE: " + nonstandardFlags.ToString(invariant));

                if (!apply)
                {
                    summary.AppendLine("Layers that would be created / objects that would move:");

                    if (plannedLayerMoves.Count == 0)
                        summary.AppendLine("  None.");

                    foreach (System.Collections.Generic.KeyValuePair<string, long> layer in plannedLayerMoves)
                        summary.AppendLine("  " + layer.Key + ": " + layer.Value.ToString(invariant));

                    summary.AppendLine("Test mode made no drawing changes.");
                }

                if (stopRequested)
                {
                    summary.AppendLine("STOPPED: " + MaxSameErrors + " consecutive objects failed with the same error.");
                    summary.AppendLine("Objects not processed: " +
                        (objectIds.Count - scanned).ToString(invariant));
                    summary.AppendLine(stoppedError);
                }

                summary.AppendLine("Log: " + logPath);
                if (outputCsv)
                    summary.AppendLine("CSV: " + csvPath);

                KH_Log(log, "");
                KH_Log(log, "SUMMARY");
                KH_Log(log, summary.ToString());
                KH_Log(log, "Finished: " + System.DateTime.Now.ToString("O", invariant));
            }

            // (Run prints the returned summary on the command line)
            return outputCsv
                ? summary.ToString() + System.Environment.NewLine + csvResult.ToString()
                : summary.ToString();
        }
    }

    // =====================================================================
    //  OPTIONS UNIQUE TO SORTUTILSIZE  (shown in the SORTUTILSIZESETTINGS window)
    // =====================================================================
    public class SortUtilSizeSettings : KhaSettingsBase<SortUtilSizeSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "SORTUTILSIZE";
        [JsonIgnore] public override string FileKey => "SortUtilSize";
        [JsonIgnore] public override string WindowTitle => "Sort Utility Lines by Size Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowHeight => 720;

        // Set-once sections start folded in the settings window (click the header to open)
        [JsonIgnore] public override string[] StartCollapsed => new[] { "4. Processing", "5. Files" };

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask every question each run. Unchecked = no questions: Mode, Process and Output CSV take their defaults, and a mapped table without a Diameter field is skipped. With Process = Selection you still pick the lines."
                : null;

        // ---------- Base layers ----------
        [Category("1. Base Layers"), DisplayName("Storm Layer"), Description("Base layer for storm lines.")]
        public string StormLayer { get; set; } = "V-STRM-PIPE";

        [Category("1. Base Layers"), DisplayName("Sewer Layer"), Description("Base layer for sanitary gravity mains.")]
        public string SewerLayer { get; set; } = "V-SSWR-PIPE";

        [Category("1. Base Layers"), DisplayName("Water Layer"), Description("Base layer for water mains.")]
        public string WaterLayer { get; set; } = "V-WATR-PIPE";

        [Category("1. Base Layers"), DisplayName("Force Main Layer"), Description("Base layer for force / pressure mains.")]
        public string ForceMainLayer { get; set; } = "V-FM";

        [Category("1. Base Layers"), DisplayName("Layer Size Suffix"), Description("New layer = base layer + \"-\" + size + this (e.g. V-FM-8IN).")]
        public string LayerSizeSuffix { get; set; } = "IN";

        // ---------- Diameter ----------
        [Category("2. Diameter"), DisplayName("Diameter Field Name"), Description("Object Data field read automatically. Tables without it ask you to pick the field.")]
        public string DiameterFieldName { get; set; } = "Diameter";

        int _sizeDecimals = 2;
        [Category("2. Diameter"), DisplayName("Size Decimals"), Description("Diameter rounding (decimal places, 0-8).")]
        public int SizeDecimals { get => _sizeDecimals; set => _sizeDecimals = Math.Clamp(value, 0, 8); }

        double _maxDiameter = 120.0;
        [Category("2. Diameter"), DisplayName("Max Diameter"), Description("Diameters above this are treated as invalid (inches).")]
        public double MaxDiameter { get => _maxDiameter; set => _maxDiameter = Math.Max(0.01, value); }

        [Category("2. Diameter"), DisplayName("Water Check Size"), Description("Water lines this size or smaller are flagged CHECK WATER SIZE (inches).")]
        public double WaterCheckInches { get; set; } = 2.0;

        [Category("2. Diameter"), DisplayName("Standard Sizes"), ListSetting(ItemName = "Size"), Description("Comma-separated standard sizes (inches). Sizes not listed are flagged NONSTANDARD.")]
        public string StandardSizes { get; set; } = "0.75,1,1.25,1.5,2,3,4,6,8,10,12,14,15,16,18,20,21,24,27,30,36,42,48,54,60,72";

        // ---------- Default answers ----------
        [Category("3. Default Answers"), DisplayName("Mode"), Description("Default answer at Mode: Test only reports what would change; Apply moves the objects.")]
        public SortUtilSizeMode DefaultMode { get; set; } = SortUtilSizeMode.Test;

        [Category("3. Default Answers"), DisplayName("Process"), Description("Default answer at Process: Selection = pick lines; Layers = every line, polyline, arc and spline on the four base layers.")]
        public SortUtilSizeProcess DefaultProcess { get; set; } = SortUtilSizeProcess.Selection;

        [Category("3. Default Answers"), DisplayName("Output CSV"), Description("Default answer at \"Output results CSV?\". Checked = Yes.")]
        public bool DefaultCsv { get; set; } = false;

        // ---------- Processing ----------
        int _batchSize = 200;
        [Category("4. Processing"), DisplayName("Batch Size"), Description("Objects processed per transaction.")]
        public int BatchSize { get => _batchSize; set => _batchSize = Math.Max(1, value); }

        int _maxSameErrors = 10;
        [Category("4. Processing"), DisplayName("Max Same Errors"), Description("Stop after this many objects in a row fail with the same error.")]
        public int MaxSameErrors { get => _maxSameErrors; set => _maxSameErrors = Math.Max(1, value); }

        // ---------- Files ----------
        [Category("5. Files"), DisplayName("Log File Name"), Description("Log file name, saved in the drawing's folder and overwritten each run.")]
        public string LogFileName { get; set; } = "UtilSize_log.txt";

        [Category("5. Files"), DisplayName("CSV File Name"), Description("Results CSV name, saved in the drawing's folder.")]
        public string CsvFileName { get; set; } = "UtilSize_Results.csv";

        // ---------- Help (SORTUTILSIZE part - preset/export help is added by the menu) ----------
        const string Help =
            "SORTUTILSIZE - Sort utility lines into layers by pipe size\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   SORTUTILSIZE           - Run the command\r\n" +
            "   SORTUTILSIZESETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Reads each utility line's diameter from its Map Object Data and\r\n" +
            "   moves it to a sized layer such as V-WATR-PIPE-8IN, creating the\r\n" +
            "   layer as a copy of the base layer when needed.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Save the drawing (the log and CSV go in its folder).\r\n" +
            "   2. Mode: Test (report only) or Apply (move objects).\r\n" +
            "   3. Process: Selection (pick lines) or Layers (all on base layers).\r\n" +
            "   4. Pick the diameter field for any table without a Diameter field.\r\n" +
            "   5. Output results CSV? (default No)\r\n" +
            "   6. Read the summary. Esc cancels before anything changes.\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Run Test first to see the layers that would be created.\r\n" +
            "   - Water lines of 2\" or less and non-standard sizes are flagged.\r\n";
    }

    public enum SortUtilSizeMode
    {
        Test = 0,
        Apply = 1
    }

    public enum SortUtilSizeProcess
    {
        Selection = 0,
        Layers = 1
    }
}
