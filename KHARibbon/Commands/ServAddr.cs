// ServAddr.cs - SERVADDR command for the KHARibbon DLL
// Converted from the "Match Service Addresses and Hatch Parcels" KHA script.
//
// WHAT IT DOES
//   Reads service addresses from an Excel (.xlsx) or CSV file, matches them to
//   address text (MText/DText) on the source layers in Model Space, and moves
//   each matched text to the service layer. Optionally hatches the parcel
//   (closed polyline or MPolygon, including parcels in xrefs) that contains
//   each matched address. MPolygon holes are left unhatched.
//
// HOW TO USE
//   1. Save the drawing (the log and results CSV are written next to the DWG).
//   2. Run SERVADDR and answer the prompts (file, sheet, column, hatch,
//      test mode, hatch test, results log). Press Enter for the defaults.
//      With Prompt User off, only the file is asked for; everything else uses
//      the settings (sheet 1, the first ADDRESS column, the Prompt Defaults).
//   3. Change layers, hatch appearance, defaults and tolerances with
//      SERVADDRSETTINGS (saved to %APPDATA%\KHARibbon\ServAddrSettings.json).
//      Auto Open Address File on (SERVADDRSETTINGS): the address file set by Address
//      Folder + Address File Name is used automatically - no file picker. Blank folder =
//      the drawing's folder. If the file isn't found, you are asked to pick it.
//      Ask For Preset on (SERVADDRSETTINGS): the command line first asks for a saved
//      preset name to run with (Enter = Skip, use the current settings; ? = list
//      presets). The preset is used for that run only.
//
// This one file holds the SERVADDR command, the SERVADDRSETTINGS command and the
// options unique to SERVADDR (ServAddrSettings class at the bottom). The settings
// window, Prompt Defaults, presets and Excel export/import come from KhaSettingsMenu.cs
// and KhaSettingsBase.cs.

#nullable disable

using System;
using System.ComponentModel;
using System.Linq;
using System.Text.Json.Serialization;

using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: CommandClass(typeof(KHARibbon.ServAddrCommand))]

namespace KHARibbon
{
    public class ServAddrCommand
    {
        // ---------- Settings (loaded from ServAddrSettings each run) ----------
        private string ScriptName = "SERVADDR";
        private string ServiceLayer, HatchLayer, RowLayer, HatchPattern, LogFileName, ResultsFileName;
        private string[] SourceLayers, MPolygonLayers;
        private double HatchAngleDeg, HatchScale, HatchAreaTolerance, SharedAreaTol, SharedCentroidTol;
        private bool PromptUser, DefaultHatch, DefaultTestMode, DefaultHatchTest, DefaultWriteResults, IncludeMPolygons;
        private int ArcSegments;
        private bool AutoOpenAddressFile;
        private string AddressFolder, AddressFileName;

        private void ApplySettings(ServAddrSettings s)
        {
            ServiceLayer = s.ServiceLayer;
            HatchLayer = s.HatchLayer;
            RowLayer = s.RowLayer;
            SourceLayers = ServAddrSettings.SplitList(s.SourceLayers);
            IncludeMPolygons = s.IncludeMPolygons;
            MPolygonLayers = ServAddrSettings.SplitList(s.MPolygonLayers);
            ArcSegments = s.ArcSegments;
            HatchPattern = s.HatchPattern;
            HatchAngleDeg = s.HatchAngleDeg;
            HatchScale = s.HatchScale;
            PromptUser = s.PromptUser;
            DefaultHatch = s.DefaultHatch;
            DefaultTestMode = s.DefaultTestMode;
            DefaultHatchTest = s.DefaultHatchTest;
            DefaultWriteResults = s.DefaultWriteResults;
            LogFileName = s.LogFileName;
            ResultsFileName = s.ResultsFileName;
            HatchAreaTolerance = s.HatchAreaTolerance;
            SharedAreaTol = s.SharedAreaTol;
            SharedCentroidTol = s.SharedCentroidTol;
            AutoOpenAddressFile = s.AutoOpenAddressFile;
            AddressFolder = s.AddressFolder;
            AddressFileName = s.AddressFileName;
        }

        [CommandMethod("SERVADDR")]
        public void ServAddr()
        {
            Document doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            try
            {
                // ForRun handles Ask For Preset (this run only - nothing is saved).
                ServAddrSettings settings = ServAddrSettings.ForRun(doc.Editor, out string presetUsed, out bool cancelled);
                if (cancelled)
                {
                    doc.Editor.WriteMessage("\n" + ScriptName + " canceled.\n");
                    return;
                }
                string invalid = settings.Validate();
                if (invalid != null)
                {
                    doc.Editor.WriteMessage("\n" + ScriptName + " stopped: " + invalid +
                        (presetUsed.Length > 0 ? " (preset \"" + presetUsed + "\")" : "") +
                        " Fix it with SERVADDRSETTINGS.\n");
                    return;
                }
                ApplySettings(settings);
                string message = Execute(doc, doc.Database, doc.Editor);
                if (!string.IsNullOrEmpty(message)) doc.Editor.WriteMessage("\n" + message + "\n");
            }
            catch (System.Exception ex)
            {
                doc.Editor.WriteMessage("\n" + ScriptName + " error: " + ex.Message + "\n");
            }
        }

        // Opens the universal settings window with the SERVADDR options
        [CommandMethod("SERVADDRSETTINGS")]
        public void ServAddrSettingsCommand() => KhaSettingsMenu.Show<ServAddrSettings>();

        // ---------- Main routine (same logic as the KHA script) ----------
        private string Execute(Document Document, Database Database, Editor Editor)
        {
            // Lock the document so layer changes and hatches can be written
            // (required when run from the ribbon / a modeless context).
            using (Document.LockDocument())
            {
            string delivered = "";

            if (Document.IsReadOnly)
            {
                Editor.WriteMessage("\nDRAWING IS READ-ONLY");
                return "DRAWING IS READ-ONLY";
            }

            string drawingPath = Document.Name;
            if (string.IsNullOrWhiteSpace(drawingPath) || !System.IO.File.Exists(drawingPath))
                return "Save the drawing before running " + ScriptName + ".";

            string folder = System.IO.Path.GetDirectoryName(drawingPath);
            string logPath = System.IO.Path.Combine(folder, LogFileName);
            string resultsPath = System.IO.Path.Combine(folder, ResultsFileName);

            using (System.IO.StreamWriter log = new System.IO.StreamWriter(logPath, false, new System.Text.UTF8Encoding(true)))
            {
                log.AutoFlush = true;
                log.WriteLine(ScriptName + " " +
                    System.DateTime.Now.ToString("O", System.Globalization.CultureInfo.InvariantCulture));

                using (Transaction check = Database.TransactionManager.StartTransaction())
                {
                    LayerTable layers = (LayerTable)check.GetObject(Database.LayerTableId, OpenMode.ForRead);
                    string[] required = { ServiceLayer, HatchLayer, RowLayer };
                    foreach (string layer in required)
                    {
                        if (!layers.Has(layer))
                        {
                            Editor.WriteMessage("\n" + layer);
                            log.WriteLine("MISSING LAYER: " + layer);
                            return ScriptName + " stopped: missing layer " + layer;
                        }
                    }
                    check.Commit();
                }

                string addressPath = null;
                bool fromSettings = false;
                if (AutoOpenAddressFile)
                {
                    // Address Folder + Address File Name from the settings (blank folder = drawing folder)
                    string autoPath = ResolveAddressPath(folder);
                    if (System.IO.File.Exists(autoPath))
                    {
                        addressPath = autoPath;
                        fromSettings = true;
                        Editor.WriteMessage("\nUsing address file from settings: " + autoPath);
                    }
                    else
                    {
                        Editor.WriteMessage("\nAddress file from settings not found: " + autoPath +
                            "\nSelect it manually.");
                        log.WriteLine("AUTO ADDRESS FILE NOT FOUND: " + autoPath);
                    }
                }
                if (addressPath == null)
                {
                    PromptFileNameResult filePrompt = Editor.GetFileNameForOpen("Select address file (.xlsx or .csv)");
                    if (filePrompt.Status != PromptStatus.OK) return ScriptName + " canceled.";
                    addressPath = filePrompt.StringResult;
                }
                if (!System.IO.File.Exists(addressPath)) return "Address file not found.";

                string extension = System.IO.Path.GetExtension(addressPath).ToLowerInvariant();
                if (extension != ".csv" && extension != ".xlsx")
                    return "Select a .csv or .xlsx address file.";
                log.WriteLine("ADDRESS FILE: " + addressPath + (fromSettings ? " (from settings)" : ""));

                System.Collections.Generic.List<System.Collections.Generic.List<string>> rows =
                    new System.Collections.Generic.List<System.Collections.Generic.List<string>>();

                if (extension == ".csv")
                {
                    rows = ParseCsv(System.IO.File.ReadAllText(addressPath));
                }
                else
                {
                    using (System.IO.Compression.ZipArchive zip = new System.IO.Compression.ZipArchive(
                        System.IO.File.OpenRead(addressPath), System.IO.Compression.ZipArchiveMode.Read))
                    {
                        System.IO.Compression.ZipArchiveEntry workbookEntry = FindEntry(zip, "xl/workbook.xml");
                        System.IO.Compression.ZipArchiveEntry relationshipsEntry =
                            FindEntry(zip, "xl/_rels/workbook.xml.rels");
                        if (workbookEntry == null || relationshipsEntry == null)
                            return "Invalid XLSX workbook.";

                        System.Xml.XmlDocument workbook = LoadXml(workbookEntry);
                        System.Xml.XmlDocument relationships = LoadXml(relationshipsEntry);
                        System.Collections.Generic.Dictionary<string, string> targets =
                            new System.Collections.Generic.Dictionary<string, string>();

                        foreach (System.Xml.XmlNode relation in relationships.SelectNodes("//*[local-name()='Relationship']"))
                        {
                            string id = relation.Attributes?["Id"]?.Value ?? "";
                            string target = relation.Attributes?["Target"]?.Value ?? "";
                            if (id.Length > 0 && target.Length > 0)
                                targets[id] = new System.Uri(new System.Uri("http://zip/xl/workbook.xml"), target)
                                    .AbsolutePath.TrimStart('/');
                        }

                        System.Collections.Generic.List<(string Name, string Path)> sheets =
                            new System.Collections.Generic.List<(string Name, string Path)>();
                        foreach (System.Xml.XmlNode sheet in workbook.SelectNodes(
                            "//*[local-name()='sheets']/*[local-name()='sheet']"))
                        {
                            string id = (sheet as System.Xml.XmlElement)?.GetAttribute(
                                "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships") ?? "";
                            string target;
                            if (targets.TryGetValue(id, out target))
                                sheets.Add((sheet.Attributes?["name"]?.Value ?? "Sheet", target));
                        }
                        if (sheets.Count == 0) return "No readable XLSX sheets.";

                        int sheetIndex = 0;
                        if (sheets.Count > 1)
                        {
                            if (PromptUser)
                            {
                                Editor.WriteMessage("\nSheets:");
                                for (int i = 0; i < sheets.Count; i++)
                                    Editor.WriteMessage("\n" + (i + 1) + ". " + sheets[i].Name);
                            }

                            PromptStringOptions sheetOptions = new PromptStringOptions("\nSheet number <1>: ");
                            sheetOptions.AllowSpaces = false;
                            string selection = Ask(Editor, sheetOptions);
                            if (selection == null) return ScriptName + " canceled.";
                            if (selection.Length > 0)
                            {
                                int number;
                                if (!int.TryParse(selection, out number) || number < 1 || number > sheets.Count)
                                    return "Invalid sheet number.";
                                sheetIndex = number - 1;
                            }
                        }
                        log.WriteLine("SHEET: " + sheets[sheetIndex].Name);

                        System.IO.Compression.ZipArchiveEntry sheetEntry = FindEntry(zip, sheets[sheetIndex].Path);
                        if (sheetEntry == null) return "Selected worksheet not found.";

                        System.Collections.Generic.List<string> shared = new System.Collections.Generic.List<string>();
                        System.IO.Compression.ZipArchiveEntry sharedEntry = FindEntry(zip, "xl/sharedStrings.xml");
                        if (sharedEntry != null)
                        {
                            System.Xml.XmlDocument sharedXml = LoadXml(sharedEntry);
                            foreach (System.Xml.XmlNode item in sharedXml.SelectNodes("//*[local-name()='si']"))
                            {
                                System.Text.StringBuilder text = new System.Text.StringBuilder();
                                foreach (System.Xml.XmlNode part in item.SelectNodes(".//*[local-name()='t']"))
                                    text.Append(part.InnerText);
                                shared.Add(text.ToString());
                            }
                        }

                        System.Xml.XmlDocument worksheet = LoadXml(sheetEntry);
                        foreach (System.Xml.XmlNode xmlRow in worksheet.SelectNodes(
                            "//*[local-name()='sheetData']/*[local-name()='row']"))
                        {
                            System.Collections.Generic.List<string> row = new System.Collections.Generic.List<string>();
                            int nextColumn = 0;
                            foreach (System.Xml.XmlNode cell in xmlRow.SelectNodes("./*[local-name()='c']"))
                            {
                                string reference = cell.Attributes?["r"]?.Value ?? "";
                                System.Text.RegularExpressions.Match column =
                                    System.Text.RegularExpressions.Regex.Match(reference, @"^[A-Za-z]+");

                                int index = nextColumn;
                                if (column.Success)
                                {
                                    index = 0;
                                    foreach (char letter in column.Value.ToUpperInvariant())
                                        index = index * 26 + letter - 'A' + 1;
                                    index--;
                                }
                                if (index < 0 || index > 16383) continue;
                                while (row.Count <= index) row.Add("");
                                row[index] = CellText(cell, shared);
                                nextColumn = index + 1;
                            }
                            if (row.Exists(value => !string.IsNullOrWhiteSpace(value))) rows.Add(row);
                        }
                    }
                }

                if (rows.Count == 0) return "The address file has no header row.";
                System.Collections.Generic.List<string> headers = rows[0];
                int defaultColumn = 0;
                for (int i = 0; i < headers.Count; i++)
                    if (headers[i].IndexOf("ADDRESS", System.StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        defaultColumn = i;
                        break;
                    }

                if (PromptUser)
                {
                    Editor.WriteMessage("\nColumns:");
                    for (int i = 0; i < headers.Count; i++)
                        Editor.WriteMessage("\n" + (i + 1) + ". " +
                            headers[i].Replace("\r", " ").Replace("\n", " "));
                }

                PromptStringOptions columnOptions =
                    new PromptStringOptions("\nStreet-address column number <" + (defaultColumn + 1) + ">: ");
                columnOptions.AllowSpaces = false;
                string columnAnswer = Ask(Editor, columnOptions);
                if (columnAnswer == null) return ScriptName + " canceled.";

                int selectedColumn = defaultColumn;
                if (columnAnswer.Length > 0)
                {
                    int number;
                    if (!int.TryParse(columnAnswer, out number) || number < 1 || number > headers.Count)
                        return "Invalid column number.";
                    selectedColumn = number - 1;
                }
                log.WriteLine("COLUMN: " + headers[selectedColumn]);

                PromptStringOptions hatchOptions =
                    new PromptStringOptions("\nHatch parcels for matched addresses? [Yes/No] <" + (DefaultHatch ? "Yes" : "No") + ">: ");
                hatchOptions.AllowSpaces = false;
                string hatchAnswer = Ask(Editor, hatchOptions);
                if (hatchAnswer == null) return ScriptName + " canceled.";
                if (hatchAnswer.Length > 0 &&
                    !hatchAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase) &&
                    !hatchAnswer.Equals("No", System.StringComparison.OrdinalIgnoreCase))
                    return "Answer Yes or No for hatching.";
                bool hatchRequested = hatchAnswer.Length == 0 ? DefaultHatch :
                    hatchAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase);

                PromptStringOptions testOptions =
                    new PromptStringOptions("\nTest mode: report matches only, no changes? [Yes/No] <" + (DefaultTestMode ? "Yes" : "No") + ">: ");
                testOptions.AllowSpaces = false;
                string testAnswer = Ask(Editor, testOptions);
                if (testAnswer == null) return ScriptName + " canceled.";
                if (testAnswer.Length > 0 &&
                    !testAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase) &&
                    !testAnswer.Equals("No", System.StringComparison.OrdinalIgnoreCase))
                    return "Answer Yes or No for test mode.";
                bool testMode = testAnswer.Length == 0 ? DefaultTestMode :
                    testAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase);
                log.WriteLine("HATCH REQUESTED: " + hatchRequested + "; TEST MODE: " + testMode);

                PromptStringOptions hatchTestOptions =
                    new PromptStringOptions("\nHatch test: hatch only the first parcel? [Yes/No] <" + (DefaultHatchTest ? "Yes" : "No") + ">: ");
                hatchTestOptions.AllowSpaces = false;
                string hatchTestAnswer = Ask(Editor, hatchTestOptions);
                if (hatchTestAnswer == null) return ScriptName + " canceled.";
                if (hatchTestAnswer.Length > 0 &&
                    !hatchTestAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase) &&
                    !hatchTestAnswer.Equals("No", System.StringComparison.OrdinalIgnoreCase))
                    return "Answer Yes or No for hatch test.";
                bool hatchTest = hatchTestAnswer.Length == 0 ? DefaultHatchTest :
                    hatchTestAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase);
                log.WriteLine("HATCH TEST: " + hatchTest);

                PromptStringOptions resultsOptions =
                    new PromptStringOptions("\nOutput Excel results log? [Yes/No] <" + (DefaultWriteResults ? "Yes" : "No") + ">: ");
                resultsOptions.AllowSpaces = false;
                string resultsAnswer = Ask(Editor, resultsOptions);
                if (resultsAnswer == null) return ScriptName + " canceled.";
                if (resultsAnswer.Length > 0 &&
                    !resultsAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase) &&
                    !resultsAnswer.Equals("No", System.StringComparison.OrdinalIgnoreCase))
                    return "Answer Yes or No for the Excel results log.";
                bool writeResults = resultsAnswer.Length == 0 ? DefaultWriteResults :
                    resultsAnswer.Equals("Yes", System.StringComparison.OrdinalIgnoreCase);
                log.WriteLine("OUTPUT EXCEL RESULTS LOG: " + writeResults);

                if (!PromptUser)
                {
                    log.WriteLine("PROMPT USER: False (settings used without prompting)");
                    Editor.WriteMessage("\nPrompt User is off - running with current settings:" +
                        "\n  Column: " + headers[selectedColumn].Replace("\r", " ").Replace("\n", " ") +
                        "\n  Hatch: " + (hatchRequested ? "Yes" : "No") +
                        " | Test mode: " + (testMode ? "Yes" : "No") +
                        " | Hatch test: " + (hatchTest ? "Yes" : "No") +
                        " | Results CSV: " + (writeResults ? "Yes" : "No"));
                }

                System.Collections.Generic.List<(ObjectId Id, string Line, string FullText, string Base,
                    string Unit, string Layer, string Handle, Point3d Position)> drawingAddresses =
                    new System.Collections.Generic.List<(ObjectId, string, string, string, string, string, string, Point3d)>();

                System.Collections.Generic.List<System.Collections.Generic.List<Point2d>> existingHatches =
                    new System.Collections.Generic.List<System.Collections.Generic.List<Point2d>>();
                System.Collections.Generic.List<ParcelShape> parcels =
                    new System.Collections.Generic.List<ParcelShape>();
                System.Collections.Generic.List<(string Original, string Normalized, string Drawing,
                    string Handle, string Layer, string Result, string Hatched)> reportRows =
                    new System.Collections.Generic.List<(string, string, string, string, string, string, string)>();
                System.Collections.Generic.List<(int Row, string Address, Point3d Position)> hatchJobs =
                    new System.Collections.Generic.List<(int, string, Point3d)>();

                int excelCount = 0;
                int matches = 0;
                int changes = 0;
                int hatchesCreated = 0;
                int alreadyHatchedCount = 0;
                int sharedParcelCount = 0;
                int parcelsNotFound = 0;
                int regionsTooLarge = 0;
                int hatchErrors = 0;
                int invalidParcelCount = 0;
                int hatchTestDeferred = 0;
                int notFound = 0;

                System.Collections.Generic.HashSet<int> matchedDrawing = new System.Collections.Generic.HashSet<int>();
                System.Collections.Generic.HashSet<ObjectId> movedEntities = new System.Collections.Generic.HashSet<ObjectId>();
                System.Text.StringBuilder report = new System.Text.StringBuilder();
                report.AppendLine("Excel Address,Normalized,Drawing Text,Handle,Original Layer,Result,Hatched (Yes/No/Reason)");
                System.Diagnostics.Stopwatch matchingWatch = System.Diagnostics.Stopwatch.StartNew();

                try
                {
                    using (Transaction transaction = Database.TransactionManager.StartTransaction())
                    {
                        BlockTable blocks = (BlockTable)transaction.GetObject(Database.BlockTableId, OpenMode.ForRead);
                        BlockTableRecord model =
                            (BlockTableRecord)transaction.GetObject(blocks[BlockTableRecord.ModelSpace],
                                OpenMode.ForRead);

                        if (hatchRequested)
                        {
                            CollectRowParcels(model, transaction, Matrix3d.Identity, true, false,
                                new System.Collections.Generic.HashSet<ObjectId>(), parcels, log);
                            log.WriteLine(RowLayer + " PARCELS FOUND: " + parcels.Count);
                            if (parcels.Count == 0)
                                Editor.WriteMessage("\nNO " + RowLayer + " PARCELS FOUND");
                        }

                        foreach (ObjectId id in model)
                        {
                            Autodesk.AutoCAD.DatabaseServices.Entity entity =
                                transaction.GetObject(id, OpenMode.ForRead) as Autodesk.AutoCAD.DatabaseServices.Entity;
                            if (entity == null) continue;

                            if (hatchRequested && entity is Hatch hatch &&
                                entity.Layer.Equals(HatchLayer, System.StringComparison.OrdinalIgnoreCase))
                            {
                                System.Collections.Generic.List<Point2d> outline = HatchOutline(hatch);
                                if (outline.Count >= 3) existingHatches.Add(outline);
                            }

                            if (!entity.Layer.Equals(ServiceLayer, System.StringComparison.OrdinalIgnoreCase) &&
                                !System.Array.Exists(SourceLayers, layerName =>
                                    entity.Layer.Equals(layerName, System.StringComparison.OrdinalIgnoreCase)))
                                continue;

                            string fullText;
                            Point3d position;
                            if (entity is MText mtext)
                            {
                                fullText = PlainMText(mtext.Contents);
                                position = mtext.Location;
                            }
                            else if (entity is DBText dbtext)
                            {
                                fullText = dbtext.TextString;
                                position = dbtext.Position;
                            }
                            else continue;

                            foreach (string line in fullText.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
                            {
                                if (string.IsNullOrWhiteSpace(line)) continue;
                                (string Base, string Unit, string Full) normalized = NormalizeAddress(line, false);
                                if (normalized.Base.Length == 0) continue;
                                drawingAddresses.Add((id, line.Trim(), fullText, normalized.Base,
                                    normalized.Unit, entity.Layer, entity.Handle.ToString(), position));
                            }
                        }



                        for (int rowIndex = 1; rowIndex < rows.Count; rowIndex++)
                        {
                            string original = selectedColumn < rows[rowIndex].Count
                                ? rows[rowIndex][selectedColumn].Trim() : "";
                            if (original.Length == 0) continue;

                            excelCount++;
                            (string Base, string Unit, string Full) normalized = NormalizeAddress(original, true);

                            int found = -1;
                            bool unitDiffers = false;
                            for (int i = 0; i < drawingAddresses.Count; i++)
                            {
                                if (!string.Equals(normalized.Base, drawingAddresses[i].Base,
                                    System.StringComparison.Ordinal))
                                    continue;

                                string drawingUnit = drawingAddresses[i].Unit;
                                if (normalized.Unit.Length > 0 && drawingUnit.Length > 0 &&
                                    !string.Equals(normalized.Unit, drawingUnit, System.StringComparison.Ordinal))
                                    continue;

                                bool differs = normalized.Unit.Length != drawingUnit.Length;
                                if (found < 0 || (unitDiffers && !differs))
                                {
                                    found = i;
                                    unitDiffers = differs;
                                }
                                if (!differs) break;
                            }

                            string drawingText = "";
                            string handle = "";
                            string originalLayer = "";
                            string result;
                            string hatched;

                            if (found < 0)
                            {
                                result = "NO MATCH IN DRAWING";
                                hatched = "No - no match";
                                notFound++;
                            }
                            else
                            {
                                matches++;
                                matchedDrawing.Add(found);

                                (ObjectId Id, string Line, string FullText, string Base, string Unit,
                                    string Layer, string Handle, Point3d Position) candidate =
                                    drawingAddresses[found];

                                drawingText = candidate.FullText;
                                handle = candidate.Handle;
                                originalLayer = candidate.Layer;

                                bool alreadyMoved = movedEntities.Contains(candidate.Id) ||
                                    candidate.Layer.Equals(ServiceLayer,
                                        System.StringComparison.OrdinalIgnoreCase);
                                result = alreadyMoved ? "ALREADY SERVICE" :
                                    unitDiffers ? "MATCH - UNIT DIFFERS" : "MATCHED";

                                if (!testMode && !alreadyMoved)
                                {
                                    Autodesk.AutoCAD.DatabaseServices.Entity textEntity =
                                        (Autodesk.AutoCAD.DatabaseServices.Entity)transaction.GetObject(
                                            candidate.Id, OpenMode.ForWrite, false, true);
                                    textEntity.Layer = ServiceLayer;
                                    movedEntities.Add(candidate.Id);
                                    changes++;
                                }

                                hatched = hatchRequested ? "No - pending" : "No - hatching disabled";
                                if (hatchRequested)
                                    hatchJobs.Add((reportRows.Count, original, candidate.Position));
                            }

                            reportRows.Add((original, normalized.Full, drawingText, handle,
                                originalLayer, result, hatched));
                        }

                        if (!testMode) transaction.Commit();
                    }
                }
                finally
                {
                    matchingWatch.Stop();
                }

                System.Diagnostics.Stopwatch hatchingWatch = System.Diagnostics.Stopwatch.StartNew();

                if (hatchRequested && hatchJobs.Count > 0)
                {
                    System.Collections.Generic.HashSet<int> processedParcels =
                        new System.Collections.Generic.HashSet<int>();
                    bool hatchTestStopped = false;

                    foreach ((int Row, string Address, Point3d Position) job in hatchJobs)
                    {
                        string outcome;
                        if (hatchTestStopped)
                        {
                            hatchTestDeferred++;
                            outcome = "No - HATCH TEST NOT RUN";
                            log.WriteLine("HATCH TEST NOT RUN: " + job.Address);

                            (string Original, string Normalized, string Drawing, string Handle,
                                string Layer, string Result, string Hatched) deferred = reportRows[job.Row];
                            deferred.Hatched = outcome;
                            reportRows[job.Row] = deferred;
                            continue;
                        }

                        int parcelIndex = -1;
                        double smallestArea = double.PositiveInfinity;

                        for (int i = 0; i < parcels.Count; i++)
                        {
                            ParcelShape parcel = parcels[i];
                            if (parcel.Area >= smallestArea ||
                                job.Position.X < parcel.MinX || job.Position.X > parcel.MaxX ||
                                job.Position.Y < parcel.MinY || job.Position.Y > parcel.MaxY)
                                continue;

                            if (ParcelContains(parcel, job.Position))
                            {
                                parcelIndex = i;
                                smallestArea = parcel.Area;
                            }
                        }

                        if (parcelIndex < 0)
                        {
                            parcelsNotFound++;
                            outcome = "No - NO PARCEL FOUND";
                            log.WriteLine("NO PARCEL FOUND: " + job.Address);
                        }
                        else if (processedParcels.Contains(parcelIndex) ||
                            System.Linq.Enumerable.Any(processedParcels, previous =>
                                System.Math.Abs(parcels[previous].Area - parcels[parcelIndex].Area) <= SharedAreaTol &&
                                System.Math.Pow(parcels[previous].CentroidX - parcels[parcelIndex].CentroidX, 2) +
                                System.Math.Pow(parcels[previous].CentroidY - parcels[parcelIndex].CentroidY, 2) <= SharedCentroidTol * SharedCentroidTol))
                        {
                            sharedParcelCount++;
                            outcome = "No - SHARED PARCEL";
                            log.WriteLine("SHARED PARCEL: " + job.Address + " | area " +
                                smallestArea.ToString("F2",
                                    System.Globalization.CultureInfo.InvariantCulture));
                        }
                        else
                        {
                            System.Collections.Generic.List<Point2d> cleaned =
                                CleanParcelPoints(parcels[parcelIndex].Vertices);

                            bool alreadyCovered = false;
                            foreach (System.Collections.Generic.List<Point2d> outline in existingHatches)
                            {
                                if (PolygonContains(outline, job.Position))
                                {
                                    alreadyCovered = true;
                                    break;
                                }
                            }

                            if (alreadyCovered)
                            {
                                alreadyHatchedCount++;
                                outcome = "No - ALREADY HATCHED";
                                log.WriteLine("ALREADY HATCHED: " + job.Address);
                            }
                            else if (cleaned.Count < 3)
                            {
                                invalidParcelCount++;
                                outcome = "No - INVALID PARCEL";
                                log.WriteLine("INVALID PARCEL: " + job.Address +
                                    " | points " + cleaned.Count +
                                    " | area " + smallestArea.ToString("F2",
                                        System.Globalization.CultureInfo.InvariantCulture));
                            }
                            else if (testMode)
                            {
                                processedParcels.Add(parcelIndex);
                                outcome = "No - test mode; would hatch";
                                log.WriteLine("WOULD HATCH: " + job.Address + " | points " +
                                    cleaned.Count + " | area " +
                                    smallestArea.ToString("F2",
                                        System.Globalization.CultureInfo.InvariantCulture));
                                if (hatchTest) hatchTestStopped = true;
                            }
                            else
                            {
                                string step = "Open hatch layer";
                                try
                                {
                                    using (Transaction parcelTransaction =
                                        Database.TransactionManager.StartTransaction())
                                    {
                                        Hatch partialHatch = null;
                                        Polyline boundaryCopy = null;
                                        bool appended = false;
                                        bool boundaryAdded = false;
                                        try
                                        {
                                            LayerTable layerTable = (LayerTable)parcelTransaction.GetObject(
                                                Database.LayerTableId, OpenMode.ForRead);
                                            LayerTableRecord hatchLayer =
                                                (LayerTableRecord)parcelTransaction.GetObject(
                                                    layerTable[HatchLayer], OpenMode.ForWrite);
                                            bool wasOff = hatchLayer.IsOff;
                                            bool wasFrozen = hatchLayer.IsFrozen;
                                            bool wasLocked = hatchLayer.IsLocked;

                                            step = "Enable hatch layer";
                                            hatchLayer.IsOff = false;
                                            hatchLayer.IsFrozen = false;
                                            hatchLayer.IsLocked = false;

                                            step = "Open model space";
                                            BlockTable blocks = (BlockTable)parcelTransaction.GetObject(
                                                Database.BlockTableId, OpenMode.ForRead);
                                            BlockTableRecord model = (BlockTableRecord)parcelTransaction.GetObject(
                                                blocks[BlockTableRecord.ModelSpace], OpenMode.ForWrite);

                                            bool isMPolygon = parcels[parcelIndex].IsMPolygon;
                                            int expectedLoops = 1 + parcels[parcelIndex].Holes.Count;
                                            if (!isMPolygon)
                                            {
                                            step = "Clone parcel polyline";
                                            Polyline source = (Polyline)parcelTransaction.GetObject(
                                                parcels[parcelIndex].SourceId, OpenMode.ForRead);
                                            boundaryCopy = (Polyline)source.Clone();
                                            step = "Transform parcel polyline";
                                            boundaryCopy.TransformBy(parcels[parcelIndex].Transform);
                                            step = "Close and flatten parcel polyline";
                                            boundaryCopy.Closed = true;
                                            boundaryCopy.Normal = Vector3d.ZAxis;
                                            boundaryCopy.Elevation = 0;
                                            step = "Set copied boundary layer";
                                            boundaryCopy.SetDatabaseDefaults(Database);
                                            boundaryCopy.Layer = HatchLayer;
                                            step = "Append copied boundary";
                                            model.AppendEntity(boundaryCopy);
                                            boundaryAdded = true;
                                            parcelTransaction.AddNewlyCreatedDBObject(boundaryCopy, true);

                                            step = "Check parcel self-intersections";
                                            if (ParcelSelfIntersects(boundaryCopy))
                                            {
                                                step = "SELF-INTERSECTING PARCEL";
                                                boundaryCopy.Erase();
                                                throw new System.InvalidOperationException(
                                                    "Parcel polyline intersects itself.");
                                            }
                                            }

                                            step = "Create hatch";
                                            partialHatch = new Hatch();
                                            step = "SetDatabaseDefaults";
                                            partialHatch.SetDatabaseDefaults();
                                            step = "Set layer";
                                            partialHatch.Layer = HatchLayer;
                                            step = "Append hatch to model space";
                                            model.AppendEntity(partialHatch);
                                            appended = true;
                                            step = "AddNewlyCreatedDBObject";
                                            parcelTransaction.AddNewlyCreatedDBObject(partialHatch, true);
                                            step = "Set Normal";
                                            partialHatch.Normal = Vector3d.ZAxis;
                                            step = "Set Elevation";
                                            partialHatch.Elevation = 0;
                                            step = "SetHatchPattern";
                                            partialHatch.SetHatchPattern(HatchPatternType.PreDefined, HatchPattern);
                                            step = "Set PatternAngle";
                                            partialHatch.PatternAngle = HatchAngleDeg * System.Math.PI / 180;
                                            step = "Set PatternScale";
                                            partialHatch.PatternScale = HatchScale;
                                            step = "Set HatchStyle";
                                            partialHatch.HatchStyle = isMPolygon ? HatchStyle.Normal : HatchStyle.Outer;

                                            if (isMPolygon)
                                            {
                                                // Build loops straight from the MPolygon geometry (world coords).
                                                step = "AppendLoop (MPolygon outer)";
                                                AppendPointLoop(partialHatch,
                                                    HatchLoopTypes.External | HatchLoopTypes.Polyline,
                                                    parcels[parcelIndex].Vertices);
                                                foreach (System.Collections.Generic.List<Point2d> hole in
                                                    parcels[parcelIndex].Holes)
                                                {
                                                    step = "AppendLoop (MPolygon hole)";
                                                    AppendPointLoop(partialHatch, HatchLoopTypes.Polyline, hole);
                                                }
                                                step = "EvaluateHatch";
                                                partialHatch.EvaluateHatch(true);
                                            }
                                            else
                                            {
                                            ObjectIdCollection ids = new ObjectIdCollection();
                                            ids.Add(boundaryCopy.ObjectId);
                                            step = "AppendLoop";
                                            partialHatch.AppendLoop(
                                                HatchLoopTypes.External | HatchLoopTypes.Outermost, ids);
                                            step = "EvaluateHatch";
                                            partialHatch.EvaluateHatch(true);
                                            step = "Set Associative";
                                            partialHatch.Associative = false;
                                            step = "Erase copied boundary";
                                            boundaryCopy.Erase();
                                            }

                                            step = "Check hatch area";
                                            double hatchArea = partialHatch.Area;
                                            if (partialHatch.NumberOfLoops != expectedLoops ||
                                                double.IsNaN(hatchArea) ||
                                                System.Math.Abs(hatchArea - parcels[parcelIndex].Area) >
                                                    parcels[parcelIndex].Area * HatchAreaTolerance)
                                            {
                                                step = "HATCH AREA MISMATCH";
                                                partialHatch.Erase();
                                                throw new System.InvalidOperationException(
                                                    "Hatch area " + hatchArea.ToString("F2",
                                                        System.Globalization.CultureInfo.InvariantCulture) +
                                                    "; parcel area " + parcels[parcelIndex].Area.ToString("F2",
                                                        System.Globalization.CultureInfo.InvariantCulture) +
                                                    "; loops " + partialHatch.NumberOfLoops);
                                            }

                                            step = "Restore hatch layer";
                                            hatchLayer.IsLocked = wasLocked;
                                            hatchLayer.IsOff = wasOff;
                                            hatchLayer.IsFrozen = wasFrozen;
                                            step = "Commit hatch";
                                            parcelTransaction.Commit();
                                        }
                                        catch
                                        {
                                            if (appended && partialHatch != null && !partialHatch.IsErased)
                                            {
                                                try
                                                {
                                                    partialHatch.Erase();
                                                }
                                                catch (System.Exception cleanupError)
                                                {
                                                    log.WriteLine("PARTIAL HATCH CLEANUP: " +
                                                        job.Address + " | " + cleanupError.Message);
                                                }
                                            }
                                            else if (!appended && partialHatch != null)
                                            {
                                                partialHatch.Dispose();
                                            }

                                            if (boundaryCopy != null && boundaryAdded && !boundaryCopy.IsErased)
                                            {
                                                try
                                                {
                                                    boundaryCopy.Erase();
                                                }
                                                catch (System.Exception cleanupError)
                                                {
                                                    log.WriteLine("COPIED BOUNDARY CLEANUP: " +
                                                        job.Address + " | " + cleanupError.Message);
                                                }
                                            }
                                            else if (boundaryCopy != null && !boundaryAdded)
                                            {
                                                boundaryCopy.Dispose();
                                            }
                                            throw;
                                        }
                                    }

                                    processedParcels.Add(parcelIndex);
                                    hatchesCreated++;
                                    outcome = "Yes";
                                    log.WriteLine("HATCHED: " + job.Address + " | points " +
                                        cleaned.Count + " | area " +
                                        smallestArea.ToString("F2",
                                            System.Globalization.CultureInfo.InvariantCulture));
                                }
                                catch (System.Exception error)
                                {
                                    hatchErrors++;
                                    outcome = "No - ERROR at " + step + ": " + error.Message;
                                    if (step == "SELF-INTERSECTING PARCEL" ||
                                        step == "HATCH AREA MISMATCH")
                                        log.WriteLine(step + ": " + job.Address +
                                            " | parcel area " + smallestArea.ToString("F2",
                                                System.Globalization.CultureInfo.InvariantCulture) +
                                            " | " + error.Message);
                                    else
                                        log.WriteLine("HATCH ERROR: step " + step +
                                            " | address " + job.Address +
                                            " | points " + cleaned.Count +
                                            " | area " + smallestArea.ToString("F2",
                                                System.Globalization.CultureInfo.InvariantCulture) +
                                            " | " + error.Message);
                                }
                                if (hatchTest) hatchTestStopped = true;
                            }
                        }

                        (string Original, string Normalized, string Drawing, string Handle,
                            string Layer, string Result, string Hatched) result = reportRows[job.Row];
                        result.Hatched = outcome;
                        reportRows[job.Row] = result;
                    }
                }

                hatchingWatch.Stop();

                foreach ((string Original, string Normalized, string Drawing, string Handle,
                    string Layer, string Result, string Hatched) row in reportRows)
                {
                    report.AppendLine(string.Join(",", new string[]
                    {
                        CsvField(row.Original), CsvField(row.Normalized), CsvField(row.Drawing),
                        CsvField(row.Handle), CsvField(row.Layer), CsvField(row.Result),
                        CsvField(row.Hatched)
                    }));
                    log.WriteLine(row.Original + " | " + row.Result + " | " + row.Hatched);
                }

                if (writeResults)
                    System.IO.File.WriteAllText(resultsPath, report.ToString(), new System.Text.UTF8Encoding(true));

                System.Text.StringBuilder unmatched = new System.Text.StringBuilder();
                unmatched.AppendLine("Drawing NOSERV addresses unmatched in Excel:");
                int unmatchedCount = 0;
                for (int i = 0; i < drawingAddresses.Count; i++)
                {
                    if (matchedDrawing.Contains(i) ||
                        drawingAddresses[i].Layer.Equals(ServiceLayer,
                            System.StringComparison.OrdinalIgnoreCase))
                        continue;
                    unmatchedCount++;
                    string line = drawingAddresses[i].Line + " (handle " + drawingAddresses[i].Handle + ")";
                    unmatched.AppendLine(line);
                    log.WriteLine("DRAWING ADDRESS UNMATCHED: " + line);
                }
                if (unmatchedCount == 0) unmatched.AppendLine("(none)");

                string summary = "Excel rows: " + excelCount +
                    "; matches: " + matches +
                    "; layer changes: " + changes +
                    "; hatches created: " + hatchesCreated +
                    "; already hatched: " + alreadyHatchedCount +
                    "; shared parcel (merged): " + sharedParcelCount +
                    "; parcels not found: " + parcelsNotFound +
                    "; regions too large: " + regionsTooLarge +
                    "; hatch errors: " + hatchErrors +
                    "; invalid parcels: " + invalidParcelCount +
                    "; hatch test not run: " + hatchTestDeferred +
                    "; Excel addresses not found in the drawing: " + notFound +
                    "; matching: " + matchingWatch.Elapsed.TotalSeconds.ToString("F2",
                        System.Globalization.CultureInfo.InvariantCulture) + " s" +
                    "; hatching: " + hatchingWatch.Elapsed.TotalSeconds.ToString("F2",
                        System.Globalization.CultureInfo.InvariantCulture) + " s";

                log.WriteLine(summary);
                Editor.WriteMessage("\n" + summary);
                delivered = summary +
                    (writeResults ? "\nResults: " + resultsPath : "\nResults CSV: not requested") +
                    "\nLog: " + logPath +
                    "\n\n" + unmatched.ToString().TrimEnd();
            }

            return $"{delivered}";
            }
        }

        // ---------- Helpers ----------

        // Returns the typed answer ("" = Enter / use default), or null if canceled.
        // When Prompt User is off, no prompt is shown and "" is returned so the default is used.
        // Address Folder + Address File Name. Blank folder = the drawing's folder; a relative
        // folder is relative to the drawing's folder; %ENVVARS% in either are expanded.
        private string ResolveAddressPath(string drawingFolder)
        {
            string dir = System.Environment.ExpandEnvironmentVariables((AddressFolder ?? "").Trim().Trim('"'));
            string name = System.Environment.ExpandEnvironmentVariables((AddressFileName ?? "").Trim().Trim('"'));
            if (dir.Length == 0) dir = drawingFolder;
            else if (!System.IO.Path.IsPathRooted(dir)) dir = System.IO.Path.Combine(drawingFolder, dir);
            return System.IO.Path.GetFullPath(System.IO.Path.Combine(dir, name));
        }

        private string Ask(Editor editor, PromptStringOptions options)
        {
            if (!PromptUser) return "";
            PromptResult result = editor.GetString(options);
            if (result.Status == PromptStatus.Cancel) return null;
            return result.Status == PromptStatus.OK ? result.StringResult.Trim() : "";
        }

        private System.Collections.Generic.List<System.Collections.Generic.List<string>> ParseCsv(string content)
        {
            System.Collections.Generic.List<System.Collections.Generic.List<string>> rows = new System.Collections.Generic.List<System.Collections.Generic.List<string>>();
            System.Collections.Generic.List<string> row = new System.Collections.Generic.List<string>();
            System.Text.StringBuilder field = new System.Text.StringBuilder();
            bool quoted = false;

            for (int i = 0; i < content.Length; i++)
            {
                char ch = content[i];
                if (quoted)
                {
                    if (ch == '"' && i + 1 < content.Length && content[i + 1] == '"')
                    {
                        field.Append('"');
                        i++;
                    }
                    else if (ch == '"') quoted = false;
                    else field.Append(ch);
                }
                else if (ch == '"' && field.Length == 0) quoted = true;
                else if (ch == ',')
                {
                    row.Add(field.ToString());
                    field.Clear();
                }
                else if (ch == '\r' || ch == '\n')
                {
                    row.Add(field.ToString());
                    field.Clear();
                    if (row.Exists(value => !string.IsNullOrWhiteSpace(value))) rows.Add(row);
                    row = new System.Collections.Generic.List<string>();
                    if (ch == '\r' && i + 1 < content.Length && content[i + 1] == '\n') i++;
                }
                else field.Append(ch);
            }

            row.Add(field.ToString());
            if (row.Exists(value => !string.IsNullOrWhiteSpace(value))) rows.Add(row);
            return rows;
        }

        private string CsvField(string value)
        {
            return "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
        }

        private string PlainMText(string value)
        {
            System.Text.StringBuilder result = new System.Text.StringBuilder();
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                if (ch == '{' || ch == '}') continue;
                if (ch != '\\')
                {
                    result.Append(ch);
                    continue;
                }

                if (++i >= value.Length) break;
                char code = value[i];
                if (code == 'P') result.Append('\n');
                else if (code == '~') result.Append(' ');
                else if (code == '\\' || code == '{' || code == '}') result.Append(code);
                else if (code == 'U' && i + 5 < value.Length && value[i + 1] == '+')
                {
                    int unicode;
                    if (int.TryParse(value.Substring(i + 2, 4), System.Globalization.NumberStyles.HexNumber,
                        System.Globalization.CultureInfo.InvariantCulture, out unicode))
                    {
                        result.Append((char)unicode);
                        i += 5;
                    }
                }
                else if ("fFhHwWcCtTqQaApPsS".IndexOf(code) >= 0)
                {
                    while (i + 1 < value.Length && value[i + 1] != ';') i++;
                    if (i + 1 < value.Length) i++;
                }
            }
            return result.ToString();
        }

        private (string Base, string Unit, string Full) NormalizeAddress(string value, bool fromExcel)
        {
            string text = (value ?? "").ToUpperInvariant().Trim();
            if (fromExcel)
            {
                int comma = text.IndexOf(',');
                if (comma >= 0) text = text.Substring(0, comma);
            }

            text = System.Text.RegularExpressions.Regex.Replace(text, @"(?:\s+[A-Z]{2})?\s+\d{5}(?:-\d{4})?\s*$", "");
            text = text.Replace(".", "").Replace(",", "");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ").Trim();

            string unit = "";
            System.Text.RegularExpressions.Match unitMatch =
                System.Text.RegularExpressions.Regex.Match(text, @"(?:^|\s)(?:APT|APARTMENT|UNIT|STE|SUITE|#)\s*#?\s*([A-Z0-9-]+)\s*$");
            if (unitMatch.Success)
            {
                unit = unitMatch.Groups[1].Value;
                text = text.Substring(0, unitMatch.Index).Trim();
            }

            System.Collections.Generic.Dictionary<string, string> words =
                new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.Ordinal)
                {
                    ["STREET"] = "ST", ["AVENUE"] = "AVE", ["ROAD"] = "RD",
                    ["DRIVE"] = "DR", ["BOULEVARD"] = "BLVD", ["LANE"] = "LN",
                    ["COURT"] = "CT", ["CIRCLE"] = "CIR", ["PLACE"] = "PL",
                    ["TERRACE"] = "TER", ["PARKWAY"] = "PKWY", ["HIGHWAY"] = "HWY",
                    ["TRAIL"] = "TRL", ["NORTH"] = "N", ["SOUTH"] = "S",
                    ["EAST"] = "E", ["WEST"] = "W", ["NORTHEAST"] = "NE",
                    ["NORTHWEST"] = "NW", ["SOUTHEAST"] = "SE", ["SOUTHWEST"] = "SW"
                };

            string[] tokens = text.Split(new char[] { ' ' }, System.StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < tokens.Length; i++)
            {
                string replacement;
                if (words.TryGetValue(tokens[i], out replacement)) tokens[i] = replacement;
            }

            string street = string.Join(" ", tokens);
            return (street, unit, street + (unit.Length == 0 ? "" : " #" + unit));
        }

        private System.Xml.XmlDocument LoadXml(System.IO.Compression.ZipArchiveEntry entry)
        {
            System.Xml.XmlDocument xml = new System.Xml.XmlDocument();
            xml.XmlResolver = null;
            using (System.IO.Stream stream = entry.Open()) xml.Load(stream);
            return xml;
        }

        private System.IO.Compression.ZipArchiveEntry FindEntry(System.IO.Compression.ZipArchive zip, string path)
        {
            foreach (System.IO.Compression.ZipArchiveEntry entry in zip.Entries)
                if (string.Equals(entry.FullName, path, System.StringComparison.OrdinalIgnoreCase)) return entry;
            return null;
        }

        private string CellText(System.Xml.XmlNode cell, System.Collections.Generic.List<string> shared)
        {
            System.Xml.XmlNode value = cell.SelectSingleNode("./*[local-name()='v']");
            string type = cell.Attributes?["t"]?.Value ?? "";

            if (type == "s" && value != null)
            {
                int index;
                if (int.TryParse(value.InnerText, out index) && index >= 0 && index < shared.Count)
                    return shared[index];
                return "";
            }

            if (type == "inlineStr")
            {
                System.Text.StringBuilder inline = new System.Text.StringBuilder();
                foreach (System.Xml.XmlNode node in cell.SelectNodes(".//*[local-name()='t']"))
                    inline.Append(node.InnerText);
                return inline.ToString();
            }

            return value?.InnerText ?? "";
        }

        private bool IsRowLayer(string layer)
        {
            int separator = layer.LastIndexOf('|');
            string name = separator < 0 ? layer : layer.Substring(separator + 1);
            return name.Equals(RowLayer, System.StringComparison.OrdinalIgnoreCase);
        }

        private class ParcelShape
        {
            public System.Collections.Generic.List<Point2d> Vertices;
            public ObjectId SourceId;
            public Matrix3d Transform;
            public double Area;
            public double CentroidX;
            public double CentroidY;
            public double MinX;
            public double MinY;
            public double MaxX;
            public double MaxY;
            public bool IsMPolygon;
            public System.Collections.Generic.List<System.Collections.Generic.List<Point2d>> Holes =
                new System.Collections.Generic.List<System.Collections.Generic.List<Point2d>>();
        }

        private void AddRowParcel(Polyline polyline, Matrix3d transform,
            System.Collections.Generic.List<ParcelShape> parcels)
        {
            int count = polyline.NumberOfVertices;
            if (count < 3) return;

            Point3d first = polyline.GetPoint3dAt(0);
            Point3d last = polyline.GetPoint3dAt(count - 1);
            double dx = first.X - last.X;
            double dy = first.Y - last.Y;
            if (!polyline.Closed && dx * dx + dy * dy > 0.01) return;

            System.Collections.Generic.List<Point2d> local = new System.Collections.Generic.List<Point2d>();
            for (int i = 0; i < count - 1; i++)
            {
                Point3d start = polyline.GetPoint3dAt(i);
                Point3d end = polyline.GetPoint3dAt(i + 1);
                AppendBulge(local, new Point2d(start.X, start.Y),
                    new Point2d(end.X, end.Y), polyline.GetBulgeAt(i));
            }

            if (polyline.Closed && dx * dx + dy * dy > 1e-12)
                AppendBulge(local, new Point2d(last.X, last.Y),
                    new Point2d(first.X, first.Y), polyline.GetBulgeAt(count - 1));

            if (local.Count > 1)
            {
                Point2d a = local[0];
                Point2d b = local[local.Count - 1];
                double closeX = a.X - b.X;
                double closeY = a.Y - b.Y;
                if (closeX * closeX + closeY * closeY < 1e-12)
                    local.RemoveAt(local.Count - 1);
            }
            if (local.Count < 3) return;

            ParcelShape parcel = new ParcelShape();
            parcel.Vertices = new System.Collections.Generic.List<Point2d>(local.Count);
            parcel.MinX = parcel.MinY = double.PositiveInfinity;
            parcel.MaxX = parcel.MaxY = double.NegativeInfinity;

            foreach (Point2d point in local)
            {
                Point3d world = new Point3d(point.X, point.Y, first.Z).TransformBy(transform);
                Point2d vertex = new Point2d(world.X, world.Y);
                parcel.Vertices.Add(vertex);
                parcel.MinX = System.Math.Min(parcel.MinX, vertex.X);
                parcel.MinY = System.Math.Min(parcel.MinY, vertex.Y);
                parcel.MaxX = System.Math.Max(parcel.MaxX, vertex.X);
                parcel.MaxY = System.Math.Max(parcel.MaxY, vertex.Y);
            }

            double twiceArea = 0;
            double centroidXSum = 0;
            double centroidYSum = 0;
            for (int i = 0; i < parcel.Vertices.Count; i++)
            {
                Point2d a = parcel.Vertices[i];
                Point2d b = parcel.Vertices[(i + 1) % parcel.Vertices.Count];
                double cross = a.X * b.Y - b.X * a.Y;
                twiceArea += cross;
                centroidXSum += (a.X + b.X) * cross;
                centroidYSum += (a.Y + b.Y) * cross;
            }
            parcel.Area = System.Math.Abs(twiceArea) / 2;
            if (parcel.Area > 1e-6)
            {
                parcel.CentroidX = centroidXSum / (3 * twiceArea);
                parcel.CentroidY = centroidYSum / (3 * twiceArea);
                parcels.Add(parcel);
            }
        }

        private bool IsMPolygonLayer(string layer)
        {
            int separator = layer.LastIndexOf('|');
            string name = separator < 0 ? layer : layer.Substring(separator + 1);
            return System.Array.Exists(MPolygonLayers, l =>
                name.Equals(l, System.StringComparison.OrdinalIgnoreCase));
        }

        private bool IsMPolygonEntity(Autodesk.AutoCAD.DatabaseServices.Entity entity)
        {
            try
            {
                return entity.GetRXClass().DxfName.Equals("MPOLYGON",
                    System.StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        private double LoopSignedArea(System.Collections.Generic.List<Point2d> pts)
        {
            double a = 0;
            for (int i = 0; i < pts.Count; i++)
            {
                Point2d p = pts[i];
                Point2d q = pts[(i + 1) % pts.Count];
                a += p.X * q.Y - q.X * p.Y;
            }
            return a / 2;
        }

        // Explodes the MPolygon in memory (nothing is added to the drawing), traces each
        // boundary loop in world coordinates, then sorts loops into outer boundaries
        // and holes. Each outer boundary becomes its own parcel.
        private void AddMPolygonParcels(Autodesk.AutoCAD.DatabaseServices.Entity mpolygon, ObjectId id,
            Matrix3d transform, System.Collections.Generic.List<ParcelShape> parcels,
            System.IO.StreamWriter log)
        {
            System.Collections.Generic.List<System.Collections.Generic.List<Point2d>> loops =
                new System.Collections.Generic.List<System.Collections.Generic.List<Point2d>>();
            DBObjectCollection pieces = new DBObjectCollection();
            try { mpolygon.Explode(pieces); }
            catch (System.Exception error)
            {
                log.WriteLine("MPOLYGON EXPLODE FAILED: " + mpolygon.Handle + " | " + error.Message);
                return;
            }
            foreach (DBObject piece in pieces)
            {
                try
                {
                    System.Collections.Generic.List<Point2d> local = new System.Collections.Generic.List<Point2d>();
                    double z = 0;
                    if (piece is Polyline poly)
                    {
                        int count = poly.NumberOfVertices;
                        if (count < 2) continue;
                        z = poly.GetPoint3dAt(0).Z;
                        for (int i = 0; i < count; i++)
                        {
                            bool last = i == count - 1;
                            if (last && !poly.Closed) break;
                            Point3d a = poly.GetPoint3dAt(i);
                            Point3d b = poly.GetPoint3dAt(last ? 0 : i + 1);
                            AppendBulge(local, new Point2d(a.X, a.Y), new Point2d(b.X, b.Y),
                                poly.GetBulgeAt(i));
                        }
                    }
                    else if (piece is Curve curve)
                    {
                        double sp = curve.StartParam, ep = curve.EndParam;
                        int n = curve is Line ? 1 : System.Math.Max(8, ArcSegments);
                        for (int k = 0; k <= n; k++)
                        {
                            Point3d p = curve.GetPointAtParameter(sp + (ep - sp) * k / n);
                            z = p.Z;
                            local.Add(new Point2d(p.X, p.Y));
                        }
                    }
                    else continue;

                    System.Collections.Generic.List<Point2d> world = new System.Collections.Generic.List<Point2d>();
                    foreach (Point2d p in local)
                    {
                        Point3d w = new Point3d(p.X, p.Y, z).TransformBy(transform);
                        world.Add(new Point2d(w.X, w.Y));
                    }
                    world = CleanParcelPoints(world);
                    if (world.Count >= 3 && System.Math.Abs(LoopSignedArea(world)) > 1e-6)
                        loops.Add(world);
                }
                catch (System.Exception error)
                {
                    log.WriteLine("MPOLYGON LOOP SKIPPED: " + mpolygon.Handle + " | " + error.Message);
                }
                finally
                {
                    piece.Dispose();
                }
            }
            if (loops.Count == 0)
            {
                log.WriteLine("MPOLYGON HAS NO USABLE LOOPS: " + mpolygon.Handle);
                return;
            }

            // Largest first; a loop's nesting depth decides outer (even) vs hole (odd).
            loops.Sort((a, b) => System.Math.Abs(LoopSignedArea(b)).CompareTo(System.Math.Abs(LoopSignedArea(a))));
            int[] parent = new int[loops.Count];
            int[] depth = new int[loops.Count];
            for (int i = 0; i < loops.Count; i++)
            {
                parent[i] = -1;
                Point3d probe = new Point3d(loops[i][0].X, loops[i][0].Y, 0);
                for (int j = i - 1; j >= 0; j--)        // smallest larger loop that contains it
                {
                    if (PolygonContains(loops[j], probe)) { parent[i] = j; break; }
                }
                depth[i] = parent[i] < 0 ? 0 : depth[parent[i]] + 1;
            }

            System.Collections.Generic.Dictionary<int, ParcelShape> outers =
                new System.Collections.Generic.Dictionary<int, ParcelShape>();
            for (int i = 0; i < loops.Count; i++)
            {
                if (depth[i] % 2 != 0) continue;
                ParcelShape parcel = new ParcelShape();
                parcel.IsMPolygon = true;
                parcel.SourceId = id;
                parcel.Transform = transform;
                parcel.Vertices = loops[i];
                parcel.MinX = parcel.MinY = double.PositiveInfinity;
                parcel.MaxX = parcel.MaxY = double.NegativeInfinity;
                double twiceArea = 0, cxSum = 0, cySum = 0;
                for (int k = 0; k < loops[i].Count; k++)
                {
                    Point2d a = loops[i][k];
                    Point2d b = loops[i][(k + 1) % loops[i].Count];
                    parcel.MinX = System.Math.Min(parcel.MinX, a.X);
                    parcel.MinY = System.Math.Min(parcel.MinY, a.Y);
                    parcel.MaxX = System.Math.Max(parcel.MaxX, a.X);
                    parcel.MaxY = System.Math.Max(parcel.MaxY, a.Y);
                    double cross = a.X * b.Y - b.X * a.Y;
                    twiceArea += cross;
                    cxSum += (a.X + b.X) * cross;
                    cySum += (a.Y + b.Y) * cross;
                }
                parcel.Area = System.Math.Abs(twiceArea) / 2;
                parcel.CentroidX = cxSum / (3 * twiceArea);
                parcel.CentroidY = cySum / (3 * twiceArea);
                outers[i] = parcel;
            }
            for (int i = 0; i < loops.Count; i++)
            {
                if (depth[i] % 2 == 0 || !outers.ContainsKey(parent[i])) continue;
                outers[parent[i]].Holes.Add(loops[i]);
                outers[parent[i]].Area -= System.Math.Abs(LoopSignedArea(loops[i]));
            }
            foreach (ParcelShape parcel in outers.Values)
                if (parcel.Area > 1e-6) parcels.Add(parcel);
        }

        // True when the point is inside the parcel and not inside one of its holes.
        private void AppendPointLoop(Hatch hatch, HatchLoopTypes type,
            System.Collections.Generic.List<Point2d> points)
        {
            Point2dCollection vertices = new Point2dCollection();
            DoubleCollection bulges = new DoubleCollection();
            foreach (Point2d p in points) { vertices.Add(p); bulges.Add(0); }
            vertices.Add(points[0]);       // close the loop
            bulges.Add(0);
            hatch.AppendLoop(type, vertices, bulges);
        }

        private bool ParcelContains(ParcelShape parcel, Point3d point)
        {
            if (!PolygonContains(parcel.Vertices, point)) return false;
            foreach (System.Collections.Generic.List<Point2d> hole in parcel.Holes)
                if (PolygonContains(hole, point)) return false;
            return true;
        }

        private void CollectRowParcels(BlockTableRecord space, Transaction transaction,
            Matrix3d transform, bool isModelSpace, bool insideXref,
            System.Collections.Generic.HashSet<ObjectId> ancestors,
            System.Collections.Generic.List<ParcelShape> parcels, System.IO.StreamWriter log)
        {
            if (!ancestors.Add(space.ObjectId)) return;
            try
            {
                foreach (ObjectId id in space)
                {
                    Autodesk.AutoCAD.DatabaseServices.Entity entity =
                        transaction.GetObject(id, OpenMode.ForRead) as
                            Autodesk.AutoCAD.DatabaseServices.Entity;
                    if (entity == null) continue;

                    if ((isModelSpace || insideXref) && entity is Polyline polyline &&
                        IsRowLayer(entity.Layer))
                    {
                        int previousCount = parcels.Count;
                        AddRowParcel(polyline, transform, parcels);
                        if (parcels.Count > previousCount)
                        {
                            parcels[parcels.Count - 1].SourceId = id;
                            parcels[parcels.Count - 1].Transform = transform;
                        }
                    }

                    if (IncludeMPolygons && (isModelSpace || insideXref) &&
                        IsMPolygonLayer(entity.Layer) && IsMPolygonEntity(entity))
                    {
                        int before = parcels.Count;
                        AddMPolygonParcels(entity, id, transform, parcels, log);
                        if (parcels.Count > before)
                            log.WriteLine("MPOLYGON PARCELS: " + entity.Handle + " -> " + (parcels.Count - before));
                    }

                    if (entity is BlockReference reference)
                    {
                        try
                        {
                            BlockTableRecord definition = (BlockTableRecord)transaction.GetObject(
                                reference.BlockTableRecord, OpenMode.ForRead);
                            CollectRowParcels(definition, transaction,
                                transform * reference.BlockTransform, false,
                                insideXref || definition.IsFromExternalReference,
                                ancestors, parcels, log);
                        }
                        catch (System.Exception error)
                        {
                            log.WriteLine("SKIPPED BLOCK/XREF: " + error.Message);
                        }
                    }
                }
            }
            finally
            {
                ancestors.Remove(space.ObjectId);
            }
        }

        private void AppendBulge(System.Collections.Generic.List<Point2d> points, Point2d start, Point2d end, double bulge)
        {
            if (points.Count == 0) points.Add(start);
            if (System.Math.Abs(bulge) < 1e-10)
            {
                points.Add(end);
                return;
            }

            double dx = end.X - start.X;
            double dy = end.Y - start.Y;
            double chord = System.Math.Sqrt(dx * dx + dy * dy);
            if (chord < 1e-10) return;

            double centerOffset = chord * (1 - bulge * bulge) / (4 * bulge);
            double cx = (start.X + end.X) / 2 - dy / chord * centerOffset;
            double cy = (start.Y + end.Y) / 2 + dx / chord * centerOffset;
            double radius = System.Math.Sqrt((start.X - cx) * (start.X - cx) +
                (start.Y - cy) * (start.Y - cy));
            double firstAngle = System.Math.Atan2(start.Y - cy, start.X - cx);
            double sweep = 4 * System.Math.Atan(bulge);
            int segments = System.Math.Max(8, (int)System.Math.Ceiling(System.Math.Abs(sweep) * 24 / System.Math.PI));

            for (int i = 1; i < segments; i++)
            {
                double angle = firstAngle + sweep * i / segments;
                points.Add(new Point2d(cx + radius * System.Math.Cos(angle),
                    cy + radius * System.Math.Sin(angle)));
            }
            points.Add(end);
        }

        private System.Collections.Generic.List<Point2d> CleanParcelPoints(System.Collections.Generic.List<Point2d> vertices)
        {
            System.Collections.Generic.List<Point2d> cleaned =
                new System.Collections.Generic.List<Point2d>(vertices);

            while (cleaned.Count > 1)
            {
                Point2d first = cleaned[0];
                Point2d last = cleaned[cleaned.Count - 1];
                double dx = first.X - last.X;
                double dy = first.Y - last.Y;
                if (dx * dx + dy * dy >= 0.000001) break;
                cleaned.RemoveAt(cleaned.Count - 1);
            }

            for (int i = cleaned.Count - 1; i > 0; i--)
            {
                double dx = cleaned[i].X - cleaned[i - 1].X;
                double dy = cleaned[i].Y - cleaned[i - 1].Y;
                if (dx * dx + dy * dy < 0.000001)
                    cleaned.RemoveAt(i);
            }

            while (cleaned.Count > 1)
            {
                Point2d first = cleaned[0];
                Point2d last = cleaned[cleaned.Count - 1];
                double dx = first.X - last.X;
                double dy = first.Y - last.Y;
                if (dx * dx + dy * dy >= 0.000001) break;
                cleaned.RemoveAt(cleaned.Count - 1);
            }

            return cleaned;
        }

        private System.Collections.Generic.List<Point2d> HatchOutline(Hatch hatch)
        {
            System.Collections.Generic.List<Point2d> points = new System.Collections.Generic.List<Point2d>();
            if (hatch.NumberOfLoops == 0) return points;

            HatchLoop loop = hatch.GetLoopAt(0);
            if (loop.IsPolyline)
            {
                int count = loop.Polyline.Count;
                for (int i = 0; i < count; i++)
                {
                    BulgeVertex current = loop.Polyline[i];
                    BulgeVertex next = loop.Polyline[(i + 1) % count];
                    AppendBulge(points, current.Vertex, next.Vertex, current.Bulge);
                }
                return points;
            }

            foreach (Curve2d curve in loop.Curves)
            {
                if (curve is LineSegment2d segment)
                {
                    if (points.Count == 0) points.Add(segment.StartPoint);
                    points.Add(segment.EndPoint);
                }
                else if (curve is CircularArc2d arc)
                {
                    double start = System.Math.Atan2(arc.StartPoint.Y - arc.Center.Y,
                        arc.StartPoint.X - arc.Center.X);
                    double end = System.Math.Atan2(arc.EndPoint.Y - arc.Center.Y,
                        arc.EndPoint.X - arc.Center.X);
                    double sweep = end - start;
                    if (arc.IsClockWise)
                    {
                        while (sweep >= 0) sweep -= 2 * System.Math.PI;
                    }
                    else
                    {
                        while (sweep <= 0) sweep += 2 * System.Math.PI;
                    }

                    double bulge = System.Math.Tan(sweep / 4);
                    AppendBulge(points, arc.StartPoint, arc.EndPoint, bulge);
                }
                else
                {
                    points.Clear();
                    return points;
                }
            }
            return points;
        }

        private bool ParcelSelfIntersects(Polyline polyline)
        {
            int count = polyline.NumberOfVertices;
            if (count < 3) return true;

            Curve2d[] segments = new Curve2d[count];
            try
            {
                for (int i = 0; i < count; i++)
                    segments[i] = System.Math.Abs(polyline.GetBulgeAt(i)) < 1e-10
                        ? (Curve2d)polyline.GetLineSegment2dAt(i)
                        : (Curve2d)polyline.GetArcSegment2dAt(i);

                for (int i = 0; i < count; i++)
                {
                    for (int j = i + 1; j < count; j++)
                    {
                        bool adjacent = j == i + 1 || (i == 0 && j == count - 1);
                        using (CurveCurveIntersector2d intersections =
                            new CurveCurveIntersector2d(segments[i], segments[j]))
                        {
                            if (intersections.OverlapCount > 0 ||
                                intersections.NumberOfIntersectionPoints > (adjacent ? 1 : 0))
                                return true;
                        }
                    }
                }

                return false;
            }
            finally
            {
                foreach (Curve2d segment in segments)
                    if (segment != null) segment.Dispose();
            }
        }

        private bool PolygonContains(System.Collections.Generic.List<Point2d> polygon, Point3d point)
        {
            if (polygon.Count < 3) return false;
            bool inside = false;
            for (int i = 0, j = polygon.Count - 1; i < polygon.Count; j = i++)
            {
                Point2d a = polygon[i];
                Point2d b = polygon[j];
                if ((a.Y > point.Y) != (b.Y > point.Y) &&
                    point.X < (b.X - a.X) * (point.Y - a.Y) / (b.Y - a.Y) + a.X)
                    inside = !inside;
            }
            return inside;
        }



    }

    // =====================================================================
    //  OPTIONS UNIQUE TO SERVADDR  (shown in the SERVADDRSETTINGS window)
    // =====================================================================
    public class ServAddrSettings : KhaSettingsBase<ServAddrSettings>
    {
        // ---------- Identity ----------
        [JsonIgnore] public override string CommandName => "SERVADDR";
        [JsonIgnore] public override string FileKey => "ServAddr";
        [JsonIgnore] public override string WindowTitle => "Service Address Settings";
        [JsonIgnore] public override string HelpText => Help;
        [JsonIgnore] public override int WindowWidth => 960;
        [JsonIgnore] public override int WindowHeight => 640;

        public override string DescriptionFor(string propertyName) =>
            propertyName == nameof(PromptUser)
                ? "Checked = ask each prompt. Unchecked = run with these settings (only the file is asked for)"
                : null;

        // ---------- Address file ----------
        [Category("1. Address File"), DisplayName("Auto Open Address File"),
         Description("Checked = SERVADDR uses the file set by Address Folder + Address File Name automatically (no file picker). If the file isn't found, you are asked to pick it. Unchecked = always ask for the file")]
        public bool AutoOpenAddressFile { get; set; } = false;

        [Category("1. Address File"), DisplayName("Address Folder"),
         FolderPath,
         Description("Folder that holds the address file. Click Browse... to pick it, or type it: e.g. C:\\Projects\\Addresses or a network path. Blank = the drawing's folder. A relative folder is relative to the drawing. %USERPROFILE%-style variables work")]
        public string AddressFolder { get; set; } = "";

        [Category("1. Address File"), DisplayName("Address File Name"),
         Description("File name with extension (.xlsx or .csv), e.g. Addresses.xlsx")]
        public string AddressFileName { get; set; } = "";

        // ---------- Layers ----------
        [Category("2. Layers"), DisplayName("Service Layer"),
         Description("Matched address text is moved to this layer")]
        public string ServiceLayer { get; set; } = "C-ANNO-SERV-FPU";

        [Category("2. Layers"), DisplayName("Hatch Layer"),
         Description("Layer for the parcel hatches")]
        public string HatchLayer { get; set; } = "C-ANNO-ADDRESS-HATCH";

        [Category("2. Layers"), DisplayName("R/W Layer"),
         Description("Parcel polylines (xref prefixes OK)")]
        public string RowLayer { get; set; } = "C-ROW";

        [Category("2. Layers"), DisplayName("Source Layers"),
         ListSetting(ItemName = "Layer"),
         Description("Address text layers searched (comma separated)")]
        public string SourceLayers { get; set; } = "C-ANNO-NOSERV-AFFECTED, C-ANNO-NOSERV";

        // ---------- MPolygons ----------
        [Category("3. MPolygons"), DisplayName("Include MPolygons"),
         Description("Also hatch parcels drawn as MPolygons")]
        public bool IncludeMPolygons { get; set; } = true;

        [Category("3. MPolygons"), DisplayName("MPolygon Layers"),
         ListSetting(ItemName = "Layer"),
         Description("MPolygon parcel layers (comma separated, xref prefixes OK)")]
        public string MPolygonLayers { get; set; } = "C-ROW, C-PROP-LINE";

        [Category("3. MPolygons"), DisplayName("Arc Segments"),
         Description("Points used to trace curved MPolygon loops (8-512)")]
        public int ArcSegments { get; set; } = 64;

        // ---------- Hatch ----------
        [Category("4. Hatch"), DisplayName("Hatch Pattern"),
         Description("Predefined hatch pattern name")]
        public string HatchPattern { get; set; } = "ANSI31";

        [Category("4. Hatch"), DisplayName("Hatch Angle"),
         Description("Pattern angle in degrees")]
        public double HatchAngleDeg { get; set; } = 4.0;

        [Category("4. Hatch"), DisplayName("Hatch Scale"),
         Description("Pattern scale (must be greater than 0)")]
        public double HatchScale { get; set; } = 200.0;

        // ---------- Output ----------
        [Category("5. Output"), DisplayName("Log File Name"),
         Description("Log file saved in the drawing folder")]
        public string LogFileName { get; set; } = "ServAddr_log.txt";

        [Category("5. Output"), DisplayName("Results File Name"),
         Description("Results CSV saved in the drawing folder")]
        public string ResultsFileName { get; set; } = "ServAddr_Results.csv";

        // ---------- Tolerances ----------
        [Category("6. Tolerances"), DisplayName("Hatch Area Tolerance"),
         Description("Max hatch vs parcel area difference (0.01 = 1%)")]
        public double HatchAreaTolerance { get; set; } = 0.01;

        [Category("6. Tolerances"), DisplayName("Shared Area Tolerance"),
         Description("Parcels within this area difference are treated as shared")]
        public double SharedAreaTol { get; set; } = 1.0;

        [Category("6. Tolerances"), DisplayName("Shared Centroid Tolerance"),
         Description("...and with centroids within this distance")]
        public double SharedCentroidTol { get; set; } = 0.5;

        // ---------- Prompt Defaults (shown with the shared Prompt User / Ask For Preset) ----------
        [Category(PromptCategory), DisplayName("Hatch Parcels"),
         Description("Default answer: hatch parcels for matched addresses?")]
        public bool DefaultHatch { get; set; } = false;

        [Category(PromptCategory), DisplayName("Test Mode"),
         Description("Default answer: report matches only, no changes?")]
        public bool DefaultTestMode { get; set; } = false;

        [Category(PromptCategory), DisplayName("Hatch Test"),
         Description("Default answer: hatch only the first parcel?")]
        public bool DefaultHatchTest { get; set; } = false;

        [Category(PromptCategory), DisplayName("Write Results CSV"),
         Description("Default answer: output Excel (CSV) results log?")]
        public bool DefaultWriteResults { get; set; } = true;

        // ---------- Helpers ----------
        public static string[] SplitList(string value) =>
            (value ?? "").Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                         .Select(s => s.Trim()).Where(s => s.Length > 0).ToArray();

        // Returns an error message, or null when everything is valid.
        // Checked by SERVADDR before it runs (the shared settings window does not check these).
        public string Validate()
        {
            if (AutoOpenAddressFile)
            {
                string name = (AddressFileName ?? "").Trim().Trim('"');
                if (name.Length == 0) return "Address File Name cannot be blank when Auto Open Address File is on.";
                if (name.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0)
                    return "Address File Name has characters that are not allowed in a file name.";
                string ext = System.IO.Path.GetExtension(name).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".csv")
                    return "Address File Name must end in .xlsx or .csv.";
                if ((AddressFolder ?? "").IndexOfAny(System.IO.Path.GetInvalidPathChars()) >= 0)
                    return "Address Folder has characters that are not allowed in a folder path.";
            }
            if (string.IsNullOrWhiteSpace(ServiceLayer)) return "Service Layer cannot be blank.";
            if (string.IsNullOrWhiteSpace(HatchLayer)) return "Hatch Layer cannot be blank.";
            if (string.IsNullOrWhiteSpace(RowLayer)) return "R/W Layer cannot be blank.";
            if (SplitList(SourceLayers).Length == 0) return "Enter at least one Source Layer.";
            if (IncludeMPolygons && SplitList(MPolygonLayers).Length == 0)
                return "Enter at least one MPolygon Layer (or turn off Include MPolygons).";
            if (ArcSegments < 8 || ArcSegments > 512) return "Arc Segments must be 8 to 512.";
            if (string.IsNullOrWhiteSpace(HatchPattern)) return "Hatch Pattern cannot be blank.";
            if (HatchScale <= 0) return "Hatch Scale must be greater than 0.";
            if (string.IsNullOrWhiteSpace(LogFileName)) return "Log File Name cannot be blank.";
            if (string.IsNullOrWhiteSpace(ResultsFileName)) return "Results File Name cannot be blank.";
            if (HatchAreaTolerance <= 0 || HatchAreaTolerance >= 1)
                return "Hatch Area Tolerance must be between 0 and 1.";
            if (SharedAreaTol < 0) return "Shared Area Tolerance cannot be negative.";
            if (SharedCentroidTol < 0) return "Shared Centroid Tolerance cannot be negative.";
            return null;
        }

        // ---------- Help (SERVADDR part - preset/export help is added by the menu) ----------
        const string Help =
            "SERVICE ADDRESS - Match service addresses and hatch parcels\r\n" +
            "\r\n" +
            "COMMANDS (type in the command bar):\r\n" +
            "   SERVADDR           - Run the address matcher\r\n" +
            "   SERVADDRSETTINGS   - Open this settings window\r\n" +
            "\r\n" +
            "WHAT IT DOES:\r\n" +
            "   Reads service addresses from an Excel (.xlsx) or CSV file and matches them\r\n" +
            "   to address text (MText/DText) on the Source Layers in Model Space. Each\r\n" +
            "   matched text is moved to the Service Layer. Optionally hatches the parcel\r\n" +
            "   (closed polyline or MPolygon, including parcels in xrefs) that contains\r\n" +
            "   each matched address. MPolygon holes are left unhatched.\r\n" +
            "\r\n" +
            "BEFORE YOU START:\r\n" +
            "   - SAVE the drawing. The log and results CSV are written next to the DWG.\r\n" +
            "   - The Service Layer, Hatch Layer and R/W Layer must already exist in the\r\n" +
            "     drawing, or the command stops.\r\n" +
            "\r\n" +
            "HOW TO USE:\r\n" +
            "   1. Type SERVADDR and press Enter.\r\n" +
            "   2. Select the address file (.xlsx or .csv) - or skip this step with\r\n" +
            "      Auto Open Address File (see ADDRESS FILE below).\r\n" +
            "   3. If the workbook has more than one sheet, enter the sheet number.\r\n" +
            "   4. Enter the street-address column number. The default is the first\r\n" +
            "      column with ADDRESS in its header.\r\n" +
            "   5. Answer the Yes/No prompts (press Enter to accept the default shown):\r\n" +
            "      - Hatch parcels for matched addresses?\r\n" +
            "      - Test mode: report matches only, no changes?\r\n" +
            "      - Hatch test: hatch only the first parcel?\r\n" +
            "      - Output Excel results log?\r\n" +
            "   6. A summary prints to the command line, along with any drawing\r\n" +
            "      addresses that were not found in the Excel file.\r\n" +
            "\r\n" +
            "ADDRESS FILE (Address File settings):\r\n" +
            "   Set Address Folder and Address File Name, then turn on Auto Open Address\r\n" +
            "   File. SERVADDR then uses that file automatically - no file picker.\r\n" +
            "   - Address Folder blank = the drawing's folder. A relative folder is\r\n" +
            "     relative to the drawing. Network paths and %ENVVARS% work.\r\n" +
            "   - Address File Name needs its extension (.xlsx or .csv).\r\n" +
            "   - If the file isn't found, the command line says so and the usual file\r\n" +
            "     picker opens instead.\r\n" +
            "   - Save a preset per project to keep each project's address file handy.\r\n" +
            "\r\n" +
            "OUTPUT FILES (saved in the drawing folder):\r\n" +
            "   - Log File Name      - detailed log of every match and hatch\r\n" +
            "   - Results File Name  - CSV with one row per Excel address showing the\r\n" +
            "                          match result and whether it was hatched\r\n" +
            "\r\n" +
            "TIPS:\r\n" +
            "   - Run with Test Mode first to check matches without changing anything.\r\n" +
            "   - Use Hatch Test to try a single parcel before hatching the whole list.\r\n" +
            "   - The Prompt Defaults settings control the default answer for each\r\n" +
            "     Yes/No prompt.\r\n" +
            "   - Turn off Prompt User to skip steps 3-5: only the address file is asked\r\n" +
            "     for, and the command runs with sheet 1, the first ADDRESS column, and\r\n" +
            "     the Prompt Defaults values.\r\n" +
            "   - Source Layers and MPolygon Layers accept comma-separated lists.\r\n" +
            "   - Parcels that already have a hatch on the Hatch Layer are skipped.\r\n" +
            "   - Addresses that share the same parcel are hatched only once.\r\n" +
            "   - Use UNDO if you don't like the result.\r\n";
    }
}
