using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;

namespace AutoCADCleanupTool
{
    // One JSON request/result per isolated Core Console process. Never saves a source DWG.
    public partial class SimplerCommands
    {
        internal sealed class CleanJob
        {
            public string Operation { get; set; }
            public string ResultPath { get; set; }
            public string[] Files { get; set; }
            public string[] Catalog { get; set; }
            public Dictionary<string, string> Copies { get; set; }
            public List<CleanReference> References { get; set; }
            public List<CleanPdfReference> Pdfs { get; set; }
            public Dictionary<string, string> PdfCopies { get; set; }
            public List<CleanPdfReference> Images { get; set; }
            public Dictionary<string, string> ImageCopies { get; set; }
            public List<CleanPdfReference> MissingMedia { get; set; }
            public string Titleblock { get; set; }
            public string Output { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
            public string[] Layouts { get; set; }
            public bool FreezeRevisionLayers { get; set; }
            public bool VerifyReopen { get; set; }
            public SetupJobSpec Setup { get; set; }
        }

        internal sealed class CleanReference
        {
            public string Owner;
            public string Name;
            public string Path;
            public string Resolved;
        }

        internal sealed class CleanPdfReference
        {
            public string Owner, Handle, Path, Resolved, Page, Layout;
            public bool Clipped;
            public int Fade, Contrast;
        }

        [CommandMethod("ACIESCLEANJOB", CommandFlags.Modal)]
        public static void RunCleanDrawingJob()
        {
            CleanJob job = null;
            try
            {
                job = JsonConvert.DeserializeObject<CleanJob>(File.ReadAllText(
                    Environment.GetEnvironmentVariable("ACIES_CLEAN_JOB")));
                if (job == null || string.IsNullOrWhiteSpace(job.ResultPath))
                    throw new InvalidOperationException("Missing job/result path.");
                object details;
                if (job.Operation == "scan") details = ScanCleanInputs(job);
                else if (job.Operation == "setup-inspect") details = InspectSetupInputs(job);
                else if (job.Operation == "setup-prep-titleblock") details = PrepSetupTitleblock(Application.DocumentManager.MdiActiveDocument.Database, job);
                else if (job.Operation == "setup-prep-xref") details = PrepSetupXref(Application.DocumentManager.MdiActiveDocument.Database, job);
                else if (job.Operation == "setup-apply") details = ApplySetupToSheet(Application.DocumentManager.MdiActiveDocument.Database, job);
                else if (job.Operation == "plot-review") details = PlotCleanReview(job);
                else if (job.Operation == "remove-titleblock-marks")
                {
                    var db = Application.DocumentManager.MdiActiveDocument.Database;
                    if (string.IsNullOrWhiteSpace(job.Output) || File.Exists(job.Output))
                        throw new InvalidOperationException("Mark removal requires a new output DWG.");
                    details = RemoveTitleblockMarks(db);
                    db.SaveAs(job.Output, DwgVersion.Current);
                }
                else if (job.Operation == "validate-titleblock")
                    details = ValidateTitleblockBoundary(Application.DocumentManager.MdiActiveDocument.Database, job);
                else if (job.Operation == "prepare") { PrepareCleanCopies(job); details = new { }; }
                else if (job.Operation == "strip-proxies")
                {
                    var db = Application.DocumentManager.MdiActiveDocument.Database;
                    if (string.IsNullOrWhiteSpace(job.Output) || File.Exists(job.Output))
                        throw new InvalidOperationException("Proxy removal requires a new output DWG.");
                    var removed = StripProxies(db);
                    db.SaveAs(job.Output, DwgVersion.Current);
                    if (job.VerifyReopen)
                    {
                        var reopenedCounts = VerifyReopenedDatabase(job.Output, CountProxies);
                        if (JsonConvert.SerializeObject(reopenedCounts) != JsonConvert.SerializeObject(new { proxyEntities = 0, proxyObjects = 0 }))
                            throw new InvalidOperationException("Proxy objects remained after saving and reopening: " + job.Output);
                        details = new { removed, reopenVerified = true };
                    }
                    else details = removed;
                }
                else if (job.Operation == "verify-proxies")
                    details = CountProxies(Application.DocumentManager.MdiActiveDocument.Database);
                else if (job.Operation == "embed-media" || job.Operation == "verify-media")
                {
                    var db = Application.DocumentManager.MdiActiveDocument.Database;
                    if (job.Operation == "embed-media")
                    {
                        if (string.IsNullOrWhiteSpace(job.Output) || File.Exists(job.Output))
                            throw new InvalidOperationException("Media output must be a new DWG path.");
                        EmbedHeadlessMedia(db, Path.GetDirectoryName(job.ResultPath), job.MissingMedia);
                    }
                    var mediaValidation = VerifyLocalMedia(db);
                    if (job.Operation == "embed-media")
                    {
                        db.SaveAs(job.Output, DwgVersion.Current);
                        if (job.VerifyReopen)
                        {
                            var reopenedValidation = VerifyReopenedDatabase(job.Output, VerifyLocalMedia);
                            if (JsonConvert.SerializeObject(reopenedValidation) != JsonConvert.SerializeObject(mediaValidation))
                                throw new InvalidOperationException("Embedded content changed after saving and reopening: " + job.Output);
                            details = new { validation = reopenedValidation, reopenVerified = true };
                        }
                        else details = mediaValidation;
                    }
                    else details = mediaValidation;
                }
                else
                {
                    var db = Application.DocumentManager.MdiActiveDocument.Database;
                    object embedding = null;
                    if (job.Operation == "embed-prototype")
                    {
                        if (string.IsNullOrWhiteSpace(job.Output) || File.Exists(job.Output))
                            throw new InvalidOperationException("Prototype output must be a new DWG path.");
                        embedding = EmbedNativeImageGeometry(db);
                    }
                    else if (job.Operation == "titleblock") CleanTitleblockBatch(db, job);
                    else if (job.Operation == "sheet")
                    {
                        TitleBlockXrefResolver.ConfirmedBatchPath = job.Titleblock;
                        TitleBlockXrefResolver.ConfirmedBatchBoundary = new[] {
                            Point3d.Origin, new Point3d(job.Width, 0, 0),
                            new Point3d(job.Width, job.Height, 0), new Point3d(0, job.Height, 0) };
                        RunCleanSheetHeadless();
                        if (!HeadlessSheetSucceeded) throw new InvalidOperationException("CLEANCAD2 did not complete. See worker log.");
                    }
                    else if (job.Operation != "verify") throw new InvalidOperationException("Unknown operation.");
                    bool isTitleblock = job.Operation == "titleblock";
                    var validation = VerifyCleanDatabase(db, isTitleblock);
                    if (job.Operation != "verify")
                    {
                        if (string.Equals(Path.GetFullPath(job.Output), Path.GetFullPath(db.Filename), StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("Output must differ from worker input.");
                        db.SaveAs(job.Output, DwgVersion.Current);
                        if (job.VerifyReopen && (job.Operation == "titleblock" || job.Operation == "sheet"))
                        {
                            var reopenedValidation = VerifyReopenedDatabase(job.Output, reopened => VerifyCleanDatabase(reopened, isTitleblock));
                            if (JsonConvert.SerializeObject(reopenedValidation) != JsonConvert.SerializeObject(validation))
                                throw new InvalidOperationException("Entity counts changed after saving and reopening: " + job.Output);
                            details = new { validation = reopenedValidation, reopenVerified = true };
                        }
                        else details = embedding == null ? validation : new { embedding, validation };
                    }
                    else details = validation;
                }
                File.WriteAllText(job.ResultPath, JsonConvert.SerializeObject(new { success = true, details }, Formatting.Indented));
            }
            catch (System.Exception ex)
            {
                if (job != null && !string.IsNullOrWhiteSpace(job.ResultPath))
                    File.WriteAllText(job.ResultPath, JsonConvert.SerializeObject(new { success = false, error = ex.ToString() }));
                Application.DocumentManager.MdiActiveDocument?.Editor.WriteMessage("\nACIESCLEAN_ERROR: " + ex.Message);
            }
            finally
            {
                TitleBlockXrefResolver.ConfirmedBatchPath = null;
                TitleBlockXrefResolver.ConfirmedBatchBoundary = null;
            }
        }

        private static object VerifyReopenedDatabase(string path, Func<Database, object> inspector)
        {
            using (var reopened = new Database(false, true))
            {
                reopened.ReadDwgFile(path, FileOpenMode.OpenForReadAndAllShare, false, null);
                reopened.CloseInput(true);
                return inspector(reopened);
            }
        }

        private static object ValidateTitleblockBoundary(Database db, CleanJob job)
        {
            if (!(job.Width > 0 && job.Width <= 1000 && job.Height > 0 && job.Height <= 1000))
                throw new InvalidOperationException("Enter finite positive titleblock dimensions.");
            int inside = 0;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var active = new HashSet<ObjectId>();
                Action<ObjectId, Matrix3d> inspect = null;
                inspect = (blockId, transform) =>
                {
                    var block = (BlockTableRecord)tr.GetObject(blockId, OpenMode.ForRead);
                    if (block.IsFromExternalReference || block.IsDependent) return;
                    if (!active.Add(blockId)) throw new InvalidOperationException("Cyclic titleblock geometry.");
                    foreach (ObjectId id in block)
                    {
                        if (!(tr.GetObject(id, OpenMode.ForRead) is Entity entity)) continue;
                        if (entity is BlockReference reference)
                        { inspect(reference.BlockTableRecord, transform * reference.BlockTransform); continue; }
                        try
                        {
                            var bounds = entity.GeometricExtents;
                            bounds.TransformBy(transform);
                            if (bounds.MaxPoint.X >= 0 && bounds.MaxPoint.Y >= 0 && bounds.MinPoint.X <= job.Width && bounds.MinPoint.Y <= job.Height)
                                inside++;
                        }
                        catch (Autodesk.AutoCAD.Runtime.Exception) { /* Non-geometric metadata is not evidence of a border. */ }
                    }
                    active.Remove(blockId);
                };
                inspect(SymbolUtilityServices.GetBlockModelSpaceId(db), Matrix3d.Identity);
                tr.Commit();
            }
            if (inside == 0)
                throw new InvalidOperationException($"The selected XREF has no local titleblock geometry inside (0,0) to ({job.Width},{job.Height}). Select the border/titleblock DWG rather than a site or plan background, and confirm the sheet dimensions. No cleanup was started.");
            return new { localEntitiesInsideBoundary = inside };
        }

        private static object ScanCleanInputs(CleanJob job)
        {
            var pending = new Queue<string>(job.Files);
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var references = new List<CleanReference>();
            var media = new List<string>();
            var pdfs = new List<CleanPdfReference>();
            var images = new List<CleanPdfReference>();
            var proxies = new List<object>();
            var paperReferences = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            while (pending.Count > 0)
            {
                string file = Path.GetFullPath(pending.Dequeue());
                if (!visited.Add(file)) continue;
                using (var db = new Database(false, true))
                {
                    db.ReadDwgFile(file, FileOpenMode.OpenForReadAndAllShare, false, null);
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                        foreach (ObjectId id in bt)
                        {
                            var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                            if (block.IsFromExternalReference || block.IsFromOverlayReference)
                            {
                                if (block.IsDependent) continue;
                                string saved = block.PathName;
                                string resolved = Path.GetFullPath(Path.IsPathRooted(saved) ? saved : Path.Combine(Path.GetDirectoryName(file), saved));
                                if (!File.Exists(resolved))
                                {
                                    var matches = (job.Catalog ?? Array.Empty<string>()).Where(p =>
                                        string.Equals(Path.GetFileName(p), Path.GetFileName(saved), StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                                    if (matches.Count != 1) throw new IOException($"Missing or ambiguous XREF '{saved}' in '{file}'. Repair its path first.");
                                    resolved = Path.GetFullPath(matches[0]);
                                }
                                references.Add(new CleanReference { Owner = file, Name = block.Name, Path = saved, Resolved = resolved });
                                pending.Enqueue(resolved);
                                continue;
                            }
                            foreach (ObjectId entId in block)
                            {
                                var entity = tr.GetObject(entId, OpenMode.ForRead) as Entity;
                                if (block.IsLayout && block.Name != BlockTableRecord.ModelSpace && entity is BlockReference br)
                                {
                                    var definition = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                                    if (definition.IsFromExternalReference || definition.IsFromOverlayReference)
                                        paperReferences.Add(file + "\n" + definition.Name);
                                }
                                if (entity is PdfReference pdf)
                                {
                                    var definition = (PdfDefinition)tr.GetObject(pdf.DefinitionId, OpenMode.ForRead);
                                    string path = definition.SourceFileName;
                                    pdfs.Add(new CleanPdfReference { Owner = file, Handle = entId.Handle.ToString(), Path = path,
                                        Resolved = Path.GetFullPath(Path.IsPathRooted(path) ? path : Path.Combine(Path.GetDirectoryName(file), path)),
                                        Page = definition.ItemName, Layout = block.IsLayout ? ((Layout)tr.GetObject(block.LayoutId, OpenMode.ForRead)).LayoutName : null,
                                        Clipped = pdf.IsClipped, Fade = pdf.Fade, Contrast = pdf.Contrast });
                                }
                                else if (IsExternalRasterImage(entity))
                                {
                                    var image = (RasterImage)entity;
                                    string path = ((RasterImageDef)tr.GetObject(image.ImageDefId, OpenMode.ForRead)).SourceFileName;
                                    images.Add(new CleanPdfReference { Owner = file, Handle = entId.Handle.ToString(), Path = path,
                                        Resolved = Path.GetFullPath(Path.IsPathRooted(path) ? path : Path.Combine(Path.GetDirectoryName(file), path)) });
                                }
                                else if (entity is UnderlayReference || (entity is Ole2Frame ole && ole.IsLinked))
                                    media.Add(file + ": " + entity.GetType().Name + " " + entId.Handle);
                            }
                        }
                        var found = FindProxies(db, tr);
                        if (found.Entities.Count > 0 || found.Objects.Count > 0)
                            proxies.Add(new { File = file, Entities = found.Entities.Count, Objects = found.Objects.Count });
                        tr.Commit();
                    }
                }
            }
            return new { files = visited.ToArray(), references, media, pdfs, images, proxies,
                titleblocks = references.Where(r => paperReferences.Contains(r.Owner + "\n" + r.Name))
                    .Select(r => r.Resolved).Distinct(StringComparer.OrdinalIgnoreCase).ToArray() };
        }

        private static void PrepareCleanCopies(CleanJob job)
        {
            var copies = new Dictionary<string, string>(job.Copies, StringComparer.OrdinalIgnoreCase);
            foreach (var pair in copies)
            {
                using (var db = new Database(false, true))
                {
                    db.ReadDwgFile(pair.Value, FileOpenMode.OpenForReadAndAllShare, false, null);
                    db.CloseInput(true);
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                        var expected = job.References.Where(r => string.Equals(r.Owner, pair.Key, StringComparison.OrdinalIgnoreCase))
                            .ToDictionary(r => r.Name, StringComparer.OrdinalIgnoreCase);
                        int found = 0;
                        foreach (ObjectId id in bt)
                        {
                            var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                            if ((!block.IsFromExternalReference && !block.IsFromOverlayReference) || block.IsDependent) continue;
                            if (!expected.TryGetValue(block.Name, out var reference) ||
                                !string.Equals(block.PathName, reference.Path, StringComparison.OrdinalIgnoreCase))
                                throw new IOException("Reference graph changed since inspection: " + pair.Key);
                            found++;
                            block.UpgradeOpen();
                            block.PathName = copies[reference.Resolved];
                        }
                        if (found != expected.Count) throw new IOException("Reference graph changed since inspection: " + pair.Key);
                        RedirectCleanMedia(db, tr, job, pair.Key);
                        tr.Commit();
                    }
                    db.SaveAs(pair.Value, DwgVersion.Current);
                }
            }
        }

        [CommandMethod("CLEANTBLK2", CommandFlags.Modal)]
        public static void RunCleanTitleBlockHeadless()
        {
            // Batch supplies the confirmed dimensions; no interactive fallback.
            RunCleanDrawingJob();
        }

        private static void CleanTitleblockBatch(Database db, CleanJob job)
        {
            if (double.IsNaN(job.Width) || double.IsInfinity(job.Width) || job.Width <= 0 ||
                double.IsNaN(job.Height) || double.IsInfinity(job.Height) || job.Height <= 0)
                throw new InvalidOperationException("A finite positive titleblock size is required.");
            var preflight = InspectForHeadlessBlockers(db);
            if (!preflight.Succeeded || preflight.RasterImageCount > 0 || preflight.UnderlayCount > 0 || preflight.LinkedOleCount > 0)
                throw new InvalidOperationException("Unsupported media or unreadable titleblock. No cleanup performed.");
            ResetHeadlessWorkflowState();
            using var originalLayers = new TemporaryLayerAccess(db);
            EnsureAllLayersVisibleAndUnlocked(db, Application.DocumentManager.MdiActiveDocument.Editor);
            // Stamp/signature XREFs were already removed by remove-titleblock-marks. Any
            // other XREF (e.g. the firm logo) is titleblock content: insert-bind it so the
            // explode and boundary prune below keep its geometry instead of detaching it.
            var xrefsToBind = new ObjectIdCollection();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                foreach (ObjectId id in bt)
                {
                    var b = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    if (!(b.IsFromExternalReference || b.IsFromOverlayReference) || b.IsDependent ||
                        IsApprovalMark(b.Name + " " + Path.GetFileName(b.PathName))) continue;
                    if (!b.IsResolved)
                        throw new InvalidOperationException($"Titleblock XREF '{b.Name}' is not loaded, so its content cannot be kept. No cleanup performed.");
                    xrefsToBind.Add(id);
                }
                tr.Commit();
            }
            if (xrefsToBind.Count > 0)
            {
                var savedText = CaptureXrefJustifiedText(db, xrefsToBind.Cast<ObjectId>());
                db.BindXrefs(xrefsToBind, true);
                int restoredText = RestoreXrefJustifiedText(db, savedText);
                Application.DocumentManager.MdiActiveDocument?.Editor.WriteMessage(
                    $"\nKept {restoredText} justified XREF text position(s) as they plotted before binding.");
            }
            ExplodeAllBlockReferences();
            CleanupCommands.PruneFixedTitleblock(db, job.Width, job.Height);
            // Only approval-mark references can remain; remove them with the rest of the marks.
            ObjectId[] xrefsToDetach;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                xrefsToDetach = bt.Cast<ObjectId>().Where(id => {
                    var b = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    return (b.IsFromExternalReference || b.IsFromOverlayReference) && !b.IsDependent;
                }).ToArray();
                tr.Commit();
            }
            foreach (var id in xrefsToDetach) db.DetachXref(id);
        }

        /// <summary>
        /// An attached XREF draws justified text at its saved position; binding recomputes
        /// that position with this computer's font metrics, which can move the text when
        /// its metrics differ from the authoring machine's. Capture the saved positions
        /// before binding so RestoreXrefJustifiedText can keep the text where it plotted.
        /// </summary>
        internal static Dictionary<string, List<Tuple<string, Point3d, Point3d>>> CaptureXrefJustifiedText(
            Database db, IEnumerable<ObjectId> xrefIds)
        {
            // Keyed by block name: binding can replace the XREF's block table record.
            var saved = new Dictionary<string, List<Tuple<string, Point3d, Point3d>>>(StringComparer.OrdinalIgnoreCase);
            using (var tr = db.TransactionManager.StartTransaction())
            {
                foreach (ObjectId id in xrefIds)
                {
                    var block = tr.GetObject(id, OpenMode.ForRead) as BlockTableRecord;
                    Database xrefDb = block != null && block.IsResolved ? block.GetXrefDatabase(false) : null;
                    if (xrefDb == null) continue;
                    var texts = new List<Tuple<string, Point3d, Point3d>>();
                    using (var xtr = xrefDb.TransactionManager.StartOpenCloseTransaction())
                    {
                        var model = (BlockTableRecord)xtr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(xrefDb), OpenMode.ForRead);
                        foreach (ObjectId entityId in model)
                        {
                            if (xtr.GetObject(entityId, OpenMode.ForRead) is DBText text &&
                                !(text is AttributeDefinition) && HasComputedPosition(text))
                                texts.Add(Tuple.Create(text.TextString, text.Position, text.AlignmentPoint));
                        }
                        xtr.Commit();
                    }
                    if (texts.Count > 0) saved[block.Name] = texts;
                }
                tr.Commit();
            }
            return saved;
        }

        internal static int RestoreXrefJustifiedText(
            Database db, Dictionary<string, List<Tuple<string, Point3d, Point3d>>> saved)
        {
            int restored = 0;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var table = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                foreach (var pair in saved)
                {
                    if (!table.Has(pair.Key)) continue;
                    var block = tr.GetObject(table[pair.Key], OpenMode.ForRead) as BlockTableRecord;
                    if (block == null || block.IsFromExternalReference || block.IsFromOverlayReference) continue;
                    var remaining = new List<Tuple<string, Point3d, Point3d>>(pair.Value);
                    foreach (ObjectId entityId in block)
                    {
                        if (!(tr.GetObject(entityId, OpenMode.ForRead) is DBText text) ||
                            text is AttributeDefinition || !HasComputedPosition(text))
                            continue;
                        var match = remaining.FirstOrDefault(t =>
                            t.Item1 == text.TextString && t.Item3.DistanceTo(text.AlignmentPoint) <= 1e-6);
                        if (match == null) continue;
                        remaining.Remove(match);
                        if (!IsAwayFromPlottedPosition(text, match.Item2)) continue;
                        text.UpgradeOpen();
                        AnchorAtPlottedPosition(text, match.Item2);
                        restored++;
                    }
                }
                tr.Commit();
            }
            return restored;
        }

        private static object VerifyCleanDatabase(Database db, bool titleblock)
        {
            var check = InspectForHeadlessBlockers(db);
            if (!check.Succeeded || check.RasterImageCount > 0 || check.UnderlayCount > 0 || check.LinkedOleCount > 0 || FindRemainingDwgXrefs(db).Count > 0)
                throw new InvalidOperationException("Output contains external references/media or could not be inspected.");
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                int modelEntities = ((BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead)).Cast<ObjectId>().Count(id => !id.IsErased);
                int paperEntities = 0;
                int wipeouts = 0;
                foreach (ObjectId id in bt)
                {
                    var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    // AutoCAD drops unreferenced anonymous blocks (e.g. a dynamic block's
                    // leftover representation after explode) on save; they never display.
                    bool droppedOnSave = block.IsAnonymous && !block.IsLayout &&
                        block.GetBlockReferenceIds(true, false).Count == 0;
                    if (!droppedOnSave)
                        foreach (ObjectId entityId in block)
                            if (!entityId.IsErased && tr.GetObject(entityId, OpenMode.ForRead) is Wipeout) wipeouts++;
                    if (block.IsLayout && id != bt[BlockTableRecord.ModelSpace])
                        paperEntities += block.Cast<ObjectId>().Count(e => !e.IsErased && e.ObjectClass.DxfName != "VIEWPORT");
                }
                if (titleblock ? modelEntities == 0 : modelEntities + paperEntities == 0)
                    throw new InvalidOperationException("Cleanup produced an empty drawing.");
                tr.Commit();
                return new { modelEntities, paperEntities, externalReferences = 0, wipeouts };
            }
        }
    }

    public partial class CleanupCommands
    {
        internal static void PruneFixedTitleblock(Database db, double width, double height)
        {
            var keep = new HashSet<ObjectId>();
            var polygon = new Point3dCollection(new[] { Point3d.Origin, new Point3d(width, 0, 0), new Point3d(width, height, 0), new Point3d(0, height, 0) });
            ObjectId spaceId = SymbolUtilityServices.GetBlockModelSpaceId(db);
            ShrinkOutsideMTextsBeforePrune(
                db,
                spaceId,
                origin => PointInPolygonXY(origin, polygon),
                ext => ExtentsIntersectsPolygonXY(ext, polygon));
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var space = (BlockTableRecord)tr.GetObject(spaceId, OpenMode.ForRead);
                foreach (ObjectId id in space)
                {
                    var entity = tr.GetObject(id, OpenMode.ForRead) as Entity;
                    if (entity == null) continue;
                    if (entity is BlockReference br)
                    {
                        var definition = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                        if (definition.IsFromExternalReference || definition.IsFromOverlayReference) continue;
                        throw new InvalidOperationException("A local titleblock block could not be exploded: " + id.Handle);
                    }
                    var bounds = TryGetExtents(entity);
                    // Blank text has no extents and draws nothing; it is not titleblock content.
                    if (!bounds.HasValue && IsBlankText(entity)) continue;
                    if (!bounds.HasValue) throw new InvalidOperationException("Cannot measure titleblock entity " + id.Handle);
                    // Conservative crossing semantics: never discard an entity whose bounds touch the sheet.
                    if (ExtentsIntersectsPolygonXY(bounds.Value, polygon)) keep.Add(id);
                }
                tr.Commit();
            }
            if (keep.Count == 0) throw new InvalidOperationException("No local titleblock geometry inside the confirmed boundary.");
            EraseEntitiesExcept(db, spaceId, keep);
        }

        private static bool IsBlankText(Entity entity)
        {
            if (entity is DBText text) return string.IsNullOrWhiteSpace(text.TextString);
            if (entity is MText mtext) return string.IsNullOrWhiteSpace(mtext.Text);
            return false;
        }
    }
}
