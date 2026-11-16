using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;

namespace AutoCADCleanupTool
{
    public partial class SimplerCommands
    {
        private static object VerifyLocalMedia(Database db)
        {
            int entities = 0, solids = 0;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                foreach (ObjectId id in (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead))
                {
                    var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    if (block.IsFromExternalReference || block.IsDependent) continue;
                    foreach (ObjectId entityId in block)
                    {
                        var entity = tr.GetObject(entityId, OpenMode.ForRead) as Entity;
                        if (IsExternalRasterImage(entity) || entity is UnderlayReference || (entity is Ole2Frame ole && ole.IsLinked))
                            throw new InvalidOperationException("External media remains after conversion: " + entityId.Handle);
                        entities++;
                        if (entity is Solid) solids++;
                    }
                }
                tr.Commit();
            }
            return new { entities, solids, externalMedia = 0 };
        }

        // Attachments whose source files were missing at inspection display nothing in
        // AutoCAD. Erase exactly those (by handle and unchanged saved path) so no broken
        // external dependency survives into the cleaned drawing.
        private static void RemoveMissingMedia(Database db, IEnumerable<CleanPdfReference> missing)
        {
            if (missing == null) return;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var pdfDefinitions = new HashSet<ObjectId>();
                foreach (var record in missing)
                {
                    var id = db.GetObjectId(false, new Handle(Convert.ToInt64(record.Handle, 16)), 0);
                    var entity = tr.GetObject(id, OpenMode.ForWrite, false, true) as Entity;
                    string source;
                    if (entity is PdfReference pdf)
                    {
                        source = ((PdfDefinition)tr.GetObject(pdf.DefinitionId, OpenMode.ForRead)).SourceFileName;
                        pdfDefinitions.Add(pdf.DefinitionId);
                    }
                    else if (IsExternalRasterImage(entity))
                        source = ((RasterImageDef)tr.GetObject(((RasterImage)entity).ImageDefId, OpenMode.ForRead)).SourceFileName;
                    else throw new IOException("Missing attachment changed since inspection: " + record.Handle);
                    if (!string.Equals(source, record.Path, StringComparison.OrdinalIgnoreCase))
                        throw new IOException("Missing attachment path changed since inspection: " + record.Handle);
                    entity.Erase();
                }
                // Unused raster definitions are purged after image conversion; PDF definitions are purged here.
                if (pdfDefinitions.Count > 0)
                {
                    foreach (ObjectId blockId in (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead))
                        foreach (ObjectId entityId in (BlockTableRecord)tr.GetObject(blockId, OpenMode.ForRead))
                            if (tr.GetObject(entityId, OpenMode.ForRead) is PdfReference pdf)
                                pdfDefinitions.Remove(pdf.DefinitionId);
                    foreach (var definitionId in pdfDefinitions)
                        tr.GetObject(definitionId, OpenMode.ForWrite).Erase();
                }
                tr.Commit();
            }
        }

        private static void EmbedHeadlessMedia(Database db, string workspace, IEnumerable<CleanPdfReference> missing)
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            var ed = doc.Editor;
            RemoveMissingMedia(db, missing);
            var ids = new List<ObjectId>();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                foreach (ObjectId id in (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead))
                {
                    var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    if (block.IsFromExternalReference || block.IsDependent) continue;
                    foreach (ObjectId entityId in block)
                    {
                        if (!(tr.GetObject(entityId, OpenMode.ForRead) is PdfReference pdf)) continue;
                        if (!block.IsLayout || pdf.Fade != 0 || pdf.Contrast != 100 || pdf.Monochrome)
                            throw new InvalidOperationException("PDF conversion requires layout-level underlays with default fade, contrast and color. Underlay " + entityId.Handle);
                        if (!pdf.Normal.IsParallelTo(Vector3d.ZAxis) && PdfClipPolygon(pdf) != null)
                            throw new InvalidOperationException("PDF conversion cannot preserve the clip of an underlay outside its layout plane. Underlay " + entityId.Handle);
                        var definition = (PdfDefinition)tr.GetObject(pdf.DefinitionId, OpenMode.ForRead);
                        if (!File.Exists(definition.SourceFileName)) throw new FileNotFoundException("Staged PDF is missing.", definition.SourceFileName);
                        ids.Add(entityId);
                    }
                }
                tr.Commit();
            }
            string layout = LayoutManager.Current.CurrentLayout;
            var ucs = ed.CurrentUserCoordinateSystem;
            var settings = new Dictionary<string, object>();
            // Conversion needs every layer editable, but the saved sheet must plot as before:
            // layers that were frozen, off or locked go back to that state afterwards.
            ObjectId currentLayer = db.Clayer;
            var layerStates = new Dictionary<ObjectId, Tuple<bool, bool, bool>>();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                foreach (ObjectId layerId in (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead))
                {
                    var layer = (LayerTableRecord)tr.GetObject(layerId, OpenMode.ForRead);
                    layerStates[layerId] = Tuple.Create(layer.IsFrozen, layer.IsOff, layer.IsLocked);
                }
                tr.Commit();
            }
            try
            {
                foreach (string name in new[] { "FILEDIA", "PDFIMPORTFILTER", "PDFIMPORTMODE", "PDFIMPORTLAYERS", "PDFIMPORTIMAGEPATH" })
                    settings[name] = Application.GetSystemVariable(name);
                Application.SetSystemVariable("FILEDIA", 0);
                Application.SetSystemVariable("PDFIMPORTFILTER", 0); // Never silently omit image content.
                Application.SetSystemVariable("PDFIMPORTMODE", 7); // One block, lineweights and joined paths; opaque solids.
                Application.SetSystemVariable("PDFIMPORTLAYERS", 2);
                Application.SetSystemVariable("PDFIMPORTIMAGEPATH", workspace);
                ed.CurrentUserCoordinateSystem = Matrix3d.Identity;
                EnsureAllLayersVisibleAndUnlocked(db, ed);
                foreach (ObjectId id in ids)
                {
                    ObjectId ownerId;
                    HashSet<ObjectId> before;
                    Point3d[] clip;
                    bool clipInverted;
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var pdf = (PdfReference)tr.GetObject(id, OpenMode.ForWrite);
                        ownerId = pdf.OwnerId;
                        // -PDFIMPORT returns nothing for a clipped underlay, so the clip moves to the imported block.
                        clip = PdfClipPolygon(pdf);
                        clipInverted = clip != null && pdf.IsClipInverted;
                        if (clip != null) pdf.IsClipped = false;
                        var owner = (BlockTableRecord)tr.GetObject(ownerId, OpenMode.ForRead);
                        LayoutManager.Current.CurrentLayout = ((Layout)tr.GetObject(owner.LayoutId, OpenMode.ForRead)).LayoutName;
                        before = new HashSet<ObjectId>(owner.Cast<ObjectId>());
                        db.Clayer = pdf.LayerId;
                        tr.Commit();
                    }
                    ed.Command("_.-PDFIMPORT", id, "_All", "_Keep");
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var owner = (BlockTableRecord)tr.GetObject(ownerId, OpenMode.ForRead);
                        var imported = owner.Cast<ObjectId>().Where(x => !before.Contains(x) && !x.IsErased).ToArray();
                        if (imported.Length != 1 || !(tr.GetObject(imported[0], OpenMode.ForWrite) is BlockReference replacement))
                            throw new InvalidOperationException("PDF import did not produce one native content block for " + id.Handle + ". It produced: " +
                                (imported.Length == 0 ? "nothing" : string.Join(", ", imported.GroupBy(x => x.ObjectClass.DxfName).Select(g => g.Count() + " " + g.Key))));
                        var content = (BlockTableRecord)tr.GetObject(replacement.BlockTableRecord, OpenMode.ForRead);
                        if (!content.Cast<ObjectId>().Any()) throw new InvalidOperationException("PDF import returned empty content.");
                        var original = (PdfReference)tr.GetObject(id, OpenMode.ForWrite);
                        replacement.SetPropertiesFrom(original);
                        replacement.Visible = original.Visible && original.IsOn;
                        if (clip != null) ClipBlockReference(tr, replacement, clip, clipInverted);
                        var order = (DrawOrderTable)tr.GetObject(owner.DrawOrderTableId, OpenMode.ForWrite);
                        order.MoveAbove(new ObjectIdCollection(imported), id);
                        original.Erase();
                        tr.Commit();
                    }
                    ed.WriteMessage("\nConverted PDF underlay " + id.Handle);
                }
                EmbedNativeImageGeometry(db);
                VerifyLocalMedia(db);
            }
            finally
            {
                foreach (var setting in settings) Application.SetSystemVariable(setting.Key, setting.Value);
                db.Clayer = currentLayer;
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    foreach (var state in layerStates)
                    {
                        if (state.Key.IsErased) continue;
                        var layer = (LayerTableRecord)tr.GetObject(state.Key, OpenMode.ForWrite);
                        if (layer.IsFrozen != state.Value.Item1) layer.IsFrozen = state.Value.Item1;
                        if (layer.IsOff != state.Value.Item2) layer.IsOff = state.Value.Item2;
                        if (layer.IsLocked != state.Value.Item3) layer.IsLocked = state.Value.Item3;
                    }
                    tr.Commit();
                }
                LayoutManager.Current.CurrentLayout = layout;
                ed.CurrentUserCoordinateSystem = ucs;
            }
        }

        // World-coordinate outline of a custom underlay clip, or null when the whole page shows.
        // A fresh attachment has clipping enabled but no explicit boundary.
        private static Point3d[] PdfClipPolygon(PdfReference pdf)
        {
            if (!pdf.IsClipped) return null;
            var points = pdf.GetClipBoundary();
            if (points == null || points.Length < 2) return null;
            if (points.Length == 2) // Two opposite corners of a rectangle in underlay coordinates.
                points = new[] { points[0], new Point2d(points[1].X, points[0].Y), points[1], new Point2d(points[0].X, points[1].Y) };
            return points.Select(p => new Point3d(p.X, p.Y, 0).TransformBy(pdf.Transform)).ToArray();
        }

        // Equivalent of XCLIP: the imported page keeps showing only what the underlay showed.
        private static void ClipBlockReference(Transaction tr, BlockReference reference, Point3d[] worldPolygon, bool inverted)
        {
            var toBlock = reference.BlockTransform.Inverse();
            var outline = new Point2dCollection();
            foreach (var point in worldPolygon)
            {
                var local = point.TransformBy(toBlock);
                outline.Add(new Point2d(local.X, local.Y));
            }
            var filter = new Autodesk.AutoCAD.DatabaseServices.Filters.SpatialFilter
            {
                Definition = new Autodesk.AutoCAD.DatabaseServices.Filters.SpatialFilterDefinition(
                    outline, Vector3d.ZAxis, 0, double.PositiveInfinity, double.NegativeInfinity, true)
            };
            if (reference.ExtensionDictionary.IsNull) reference.CreateExtensionDictionary();
            var extension = (DBDictionary)tr.GetObject(reference.ExtensionDictionary, OpenMode.ForWrite);
            if (extension.Contains("ACAD_FILTER")) throw new InvalidOperationException("Imported PDF block already has a filter: " + reference.Handle);
            var filters = new DBDictionary();
            extension.SetAt("ACAD_FILTER", filters);
            tr.AddNewlyCreatedDBObject(filters, true);
            filters.SetAt("SPATIAL", filter);
            tr.AddNewlyCreatedDBObject(filter, true);
            if (inverted) { filter.Inverted = true; return; }
            // Content wholly outside the clip was never visible. Dropping it keeps hidden page
            // content (and images that cannot be converted) out of the delivered drawing.
            double minX = outline.Cast<Point2d>().Min(p => p.X), maxX = outline.Cast<Point2d>().Max(p => p.X);
            double minY = outline.Cast<Point2d>().Min(p => p.Y), maxY = outline.Cast<Point2d>().Max(p => p.Y);
            var content = (BlockTableRecord)tr.GetObject(reference.BlockTableRecord, OpenMode.ForRead);
            foreach (ObjectId id in content)
            {
                if (!(tr.GetObject(id, OpenMode.ForRead) is Entity entity)) continue;
                Extents3d bounds;
                try { bounds = entity.GeometricExtents; }
                catch (Autodesk.AutoCAD.Runtime.Exception) { continue; } // Unmeasurable content is kept.
                if (bounds.MaxPoint.X >= minX && bounds.MinPoint.X <= maxX && bounds.MaxPoint.Y >= minY && bounds.MinPoint.Y <= maxY) continue;
                entity.UpgradeOpen();
                entity.Erase();
            }
            if (content.Cast<ObjectId>().All(id => id.IsErased))
                throw new InvalidOperationException("The PDF underlay clip shows no page content: " + reference.Handle);
        }

        private static void RedirectCleanMedia(Database db, Transaction tr, CleanJob job, string originalOwner)
        {
            foreach (bool pdf in new[] { true, false })
            {
                var records = pdf ? job.Pdfs : job.Images;
                var copies = pdf ? job.PdfCopies : job.ImageCopies;
                if (records == null) continue;
                foreach (var record in records.Where(x => string.Equals(x.Owner, originalOwner, StringComparison.OrdinalIgnoreCase)))
                {
                    var id = db.GetObjectId(false, new Handle(Convert.ToInt64(record.Handle, 16)), 0);
                    if (pdf)
                    {
                        var entity = (PdfReference)tr.GetObject(id, OpenMode.ForRead);
                        var definition = (PdfDefinition)tr.GetObject(entity.DefinitionId, OpenMode.ForWrite);
                        string target = copies[record.Resolved];
                        if (definition.SourceFileName != record.Path && definition.SourceFileName != target)
                            throw new IOException("PDF path changed since inspection.");
                        if (definition.ItemName != record.Page) throw new IOException("PDF page changed since inspection.");
                        definition.SourceFileName = target;
                    }
                    else
                    {
                        var entity = (RasterImage)tr.GetObject(id, OpenMode.ForRead);
                        var definition = (RasterImageDef)tr.GetObject(entity.ImageDefId, OpenMode.ForWrite);
                        string target = copies[record.Resolved];
                        if (definition.SourceFileName != record.Path && definition.SourceFileName != target)
                            throw new IOException("Image path changed since inspection.");
                        definition.SourceFileName = target;
                    }
                }
            }
        }
    }
}
