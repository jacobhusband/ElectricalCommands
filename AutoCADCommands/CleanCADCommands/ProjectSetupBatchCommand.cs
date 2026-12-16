using Acies.AutoCAD.Shared;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace AutoCADCleanupTool
{
    public partial class SimplerCommands
    {
        internal sealed class SetupJobSpec
        {
            public string FloorShell { get; set; }
            public string ShellLinkName { get; set; }
            public bool ReverseShellLink { get; set; }
            public Dictionary<string, string> PlanDependencies { get; set; }
            public bool StyleBackground { get; set; }
            public bool RegionPreview { get; set; }
            public string ScopeBase {get;set;}
            public string ScopeRcp {get;set;}
            public string ScopeEvidence {get;set;}
            public bool SchwabPowerOnly { get; set; }
            public string ExtractBlockName { get; set; }
            public List<BorderEvidence> SheetEvidence { get; set; }
            public string FieldSource { get; set; }
            public string ExtractHandle { get; set; }
            public double BorderSpan { get; set; }
            public List<double[]> BorderLines { get; set; }
            public List<string> MissingLogos = new List<string>();
            public SetupExtentsSpec PriorOutline { get; set; }
            public string PriorNumber { get; set; }
            public string CurrentNumber { get; set; }
            public string CurrentAddress { get; set; }
            public string CurrentCity { get; set; }
            public string ProjectLabel { get; set; }
            public double TitleblockScale { get; set; }
            public string TargetLayoutName { get; set; }
            public string PageSetupName { get; set; }
            public string SheetNumber { get; set; }
            public string SheetTitle { get; set; }
            public string ViewTitle { get; set; }
            public string ViewNumber { get; set; }
            public string ViewportLayer { get; set; }
            public string SheetNumberLayer { get; set; }
            public string SheetTitleLayer { get; set; }
            public string ViewTitleBlockName { get; set; }
            public double SheetWidth { get; set; }
            public double SheetHeight { get; set; }
            public double TitleStripLeftX { get; set; }
            public double MaxViewportWidth { get; set; }
            public double MaxViewportHeight { get; set; }
            public List<SetupXrefSpec> Xrefs { get; set; }
            public SetupViewportSpec ExactViewport { get; set; }
            public SetupViewportSpec SecondViewport { get; set; }
            public string SecondViewTitle { get; set; }
            public double PlanDivider { get; set; }
            public double ColumnBreak { get; set; }
            public SetupExtentsSpec RegionExtents { get; set; }
            public SetupAnchorSpec SheetNumberAnchor { get; set; }
            public SetupAnchorSpec SheetTitleAnchor { get; set; }
            public SetupPointSpec ViewTitlePosition { get; set; }
        }

        internal sealed class SetupXrefSpec
        {
            public string Name { get; set; }
            public string Path { get; set; }
            public string Layer { get; set; }
        }

        internal sealed class SetupViewportSpec
        {
            public double CenterX { get; set; }
            public double CenterY { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
            public double ViewTargetX { get; set; }
            public double ViewTargetY { get; set; }
            public double ViewCenterX { get; set; }
            public double ViewCenterY { get; set; }
            public double ViewHeight { get; set; }
            public double CustomScale { get; set; }
            public double TwistAngle { get; set; }
        }

        internal sealed class SetupExtentsSpec
        {
            public double MinX { get; set; }
            public double MinY { get; set; }
            public double MaxX { get; set; }
            public double MaxY { get; set; }
        }

        internal sealed class SetupAnchorSpec
        {
            public double X { get; set; }
            public double Y { get; set; }
            public double Height { get; set; }
            public double Rotation { get; set; }
            public double BoxWidth { get; set; }
        }

        internal sealed class SetupPointSpec
        {
            public double X { get; set; }
            public double Y { get; set; }
        }

        private static readonly Regex ArchSheetCodeRegex = new Regex(
            @"^[A-Z]{1,3}[-.]?\d{1,3}(?:\.\d{1,2})?[A-Z]?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled
        );

        private static object InspectSetupInputs(CleanJob job)
        {
            var results = new List<object>();
            foreach (string path in job.Files ?? Array.Empty<string>())
            {
                if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                {
                    results.Add(new { file = path, error = "File not found." });
                    continue;
                }
                try
                {
                    results.Add(InspectSingleArchDwg(path));
                }
                catch (Exception ex)
                {
                    // Broken paper-space objects need not prevent model reference recovery.
                    string[] planLinks = Array.Empty<string>();
                    var viewports = new List<object>();
                    try
                    {
                        using (var modelDb = new Database(false, true))
                        {
                            modelDb.ReadDwgFile(path, FileOpenMode.OpenForReadAndAllShare, true, "");
                            planLinks = PlanLinks(modelDb).Values.ToArray();
                            RecoverPlanViews(modelDb, viewports);
                        }
                    }
                    catch (Exception) { /* Preserve the original inspection failure. */ }
                    results.Add(new { file = path, error = ex.Message, planLinks, viewports });
                }
            }
            return new { files = results };
        }

        private static object DescribePlanViewport(Layout lay, Viewport vp)
        {
            return new
                                {
                layout = lay.LayoutName,
                centerX = Math.Round(vp.CenterPoint.X, 4),
                centerY = Math.Round(vp.CenterPoint.Y, 4),
                width = Math.Round(vp.Width, 4),
                height = Math.Round(vp.Height, 4),
                viewTargetX = Math.Round(vp.ViewTarget.X, 4),
                viewTargetY = Math.Round(vp.ViewTarget.Y, 4),
                viewCenterX = Math.Round(vp.ViewCenter.X, 4),
                viewCenterY = Math.Round(vp.ViewCenter.Y, 4),
                viewHeight = Math.Round(vp.ViewHeight, 4),
                customScale = vp.CustomScale,
                twistAngle = vp.TwistAngle,
                scaleLabel = ViewportCreationHelper.FormatScaleLabel(vp.CustomScale, compact: true)
                                };
        }

        // An erased image, attribute or titleblock may have interrupted full
        // inspection. Read only viewport records and retain the inspection error.
        private static void RecoverPlanViews(Database db, List<object> views)
        {
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var layouts = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                foreach (DBDictionaryEntry entry in layouts)
                {
                    var lay = (Layout)tr.GetObject(entry.Value, OpenMode.ForRead);
                    if (lay.ModelType) continue;
                    var paper = (BlockTableRecord)tr.GetObject(lay.BlockTableRecordId, OpenMode.ForRead);
                    foreach (ObjectId id in paper)
                    {
                        try
                        {
                            if (id.IsErased || !(tr.GetObject(id, OpenMode.ForRead) is Viewport vp)) continue;
                            if (vp.Number == 1 || vp.Width <= 1 || vp.Height <= 1 ||
                                vp.Width > 50 || vp.Height > 44 || vp.CustomScale <= 0 ||
                                (vp.Number < 1 && Math.Abs(vp.CustomScale - 1) < 1e-8 && !vp.Locked)) continue;
                            views.Add(DescribePlanViewport(lay, vp));
                        }
                        catch (Autodesk.AutoCAD.Runtime.Exception) { continue; }
                    }
                }
                tr.Commit();
            }
        }

        private static object InspectSingleArchDwg(string filePath)
        {
            using (var sideDb = new Database(false, true))
            {
                sideDb.ReadDwgFile(filePath, FileOpenMode.OpenForReadAndAllShare, true, "");
                sideDb.CloseInput(true);

                var viewports = new List<object>();
                var plotSizes = new List<object>();
                var imageFiles = new List<string>();
                var titleblockXrefs = new List<object>();
                var frameLines = new List<double[]>();
                var titleblockBlocks = new List<object>();
                SetupExtentsSpec rawModelExtents = null;
                object sheetNumberAnchor = null;
                object sheetTitleAnchor = null;
                object viewTitleAnchor = null;
                double paperWidth = 0.0;
                double paperHeight = 0.0;
                SetupExtentsSpec modelExtents = null;

                using (var tr = sideDb.TransactionManager.StartTransaction())
                {
                    var bt = (BlockTable)tr.GetObject(sideDb.BlockTableId, OpenMode.ForRead);
                    var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
                    var images = RasterImageDef.GetImageDictionary(sideDb);
                    if (!images.IsNull)
                    {
                        foreach (DBDictionaryEntry entry in (DBDictionary)tr.GetObject(images, OpenMode.ForRead))
                        {
                            var image = tr.GetObject(entry.Value, OpenMode.ForRead) as RasterImageDef;
                            if (image != null && !string.IsNullOrEmpty(image.SourceFileName))
                                imageFiles.Add(Path.GetFileName(image.SourceFileName));
                        }
                    }
                    rawModelExtents = ComputeRawExtents(tr, ms);
                    if (Path.GetFileName(filePath).Equals("x-TB.dwg",StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(Path.GetFileName(Path.GetDirectoryName(filePath)), "titleblock", StringComparison.OrdinalIgnoreCase))
                    {
                        int budget = 30000;
                        void ReadFrame(BlockTableRecord record, Matrix3d transform, int depth)
                        {
                            if (depth > 8 || record.IsFromExternalReference) return;
                            void Segment(Point3d a, Point3d b)
                            {
                                a = a.TransformBy(transform);
                                b = b.TransformBy(transform);
                                if (a.DistanceTo(b) >= 1 && (Math.Abs(a.X-b.X)<.001 || Math.Abs(a.Y-b.Y)<.001))
                                    frameLines.Add(new [] {a.X,a.Y,b.X,b.Y});
                            }
                            foreach (ObjectId key in record)
                            {
                                if (--budget < 0 || frameLines.Count >= 3000) return;
                                var e = tr.GetObject(key,OpenMode.ForRead) as Entity;
                                if (e == null || !e.Visible) continue;
                                var layer = (LayerTableRecord)tr.GetObject(e.LayerId,OpenMode.ForRead);
                                if (layer.IsOff || layer.IsFrozen || !layer.IsPlottable) continue;
                                if (e is Line ln) Segment(ln.StartPoint,ln.EndPoint);
                                else if (e is Polyline pl)
                                {
                                    int count=pl.NumberOfVertices;
                                    for (int j=0; j<(pl.Closed ? count : count-1) && --budget>0; j++)
                                        if (pl.GetBulgeAt(j)==0) Segment(pl.GetPoint3dAt(j),pl.GetPoint3dAt((j+1)%count));
                                }
                                else if (e is BlockReference nested)
                                    ReadFrame((BlockTableRecord)tr.GetObject(nested.BlockTableRecord,OpenMode.ForRead),
                                        transform * nested.BlockTransform,depth+1);
                            }
                        }
                        ReadFrame(ms,Matrix3d.Identity,0);
                    }
                    modelExtents = ComputeTrimmedExtents(tr, ms);

                    // Unnamed Model Space inserts require sheet-code evidence inside the
                    // block AND a matching PDF page size before they can be selected.
                    foreach (ObjectId key in ms)
                    {
                        var insert = tr.GetObject(key, OpenMode.ForRead) as BlockReference;
                        if (insert == null || !insert.Visible) continue;
                        bool named = Regex.IsMatch(insert.Name, @"(?i)title[ _-]?block|(?:^|[ _-])(border|x?ttbl|tblk|x-?tb|tb)(?:$|[ _-])");
                        var def = (BlockTableRecord)tr.GetObject(insert.BlockTableRecord, OpenMode.ForRead);
                        if (def.IsFromExternalReference) continue;
                        var box = TryGetExtents(insert);
                        if (!box.HasValue) continue;
                        var delta = box.Value.MaxPoint-box.Value.MinPoint;
                        if (delta.Y <= 0 || delta.X/delta.Y < 1.2 || delta.X/delta.Y > 1.75) continue;
                        if (!named && (delta.X < 15 || delta.X > 1300)) continue;
                        var evidence = EvidenceFor(tr,named ? ms : null,insert,box.Value);
                        if (!named && evidence.Length == 0) continue;
                        titleblockBlocks.Add(new { name = insert.Name, width = delta.X, height = delta.Y,
                            handle = key.Handle.ToString(), layout = "Model", pdfOnly = !named, evidence });
                    }

                    var layoutDict = (DBDictionary)tr.GetObject(sideDb.LayoutDictionaryId, OpenMode.ForRead);
                    var paperLayouts = new List<Layout>();
                    foreach (DBDictionaryEntry entry in layoutDict)
                    {
                        var lay = tr.GetObject(entry.Value, OpenMode.ForRead) as Layout;
                        if (lay != null && !lay.ModelType)
                        {
                            paperLayouts.Add(lay);
                        }
                    }

                    foreach (var lay in paperLayouts.OrderBy(l => l.TabOrder))
                    {
                        var ps = (BlockTableRecord)tr.GetObject(lay.BlockTableRecordId, OpenMode.ForRead);
                        plotSizes.Add(new { layout = lay.LayoutName, media = lay.CanonicalMediaName });
                        var psTexts = new List<(string Text, Point3d Pos, double Height, double Rotation)>();
                        Viewport primaryVp = null;
                        double primaryVpArea = 0.0;


                        foreach (ObjectId id in ps)
                        {
                            var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                            if (ent == null) continue;

                            if (ent is Viewport vp)
                            {
                                // Revit may append the overall viewport after the plan.
                                // Side databases report -1 for both. Filter by sheet bounds downstream.
                                if (vp.Number < 1 && Math.Abs(vp.CustomScale - 1) < 1e-8 && !vp.Locked)
                                    continue;
                                if (vp.Number == 1 || vp.Width <= 1.0 || vp.Height <= 1.0 || vp.CustomScale <= 0.0)
                                    continue;
                                if (vp.Width > 50.0 || vp.Height > 44.0)
                                    continue;
                                double area = vp.Width * vp.Height;
                                if (area > primaryVpArea)
                                {
                                    primaryVpArea = area;
                                    primaryVp = vp;
                                }
                                viewports.Add(DescribePlanViewport(lay, vp));
                            }
                            else if (ent is BlockReference br)
                            {
                                var btr = tr.GetObject(br.BlockTableRecord, OpenMode.ForRead) as BlockTableRecord;
                                string bname = btr?.Name ?? br.Name;
                                Extents3d? ext = TryGetExtents(br);
                                if (ext.HasValue)
                                {
                                    double bw = ext.Value.MaxPoint.X - ext.Value.MinPoint.X;
                                    double bh = ext.Value.MaxPoint.Y - ext.Value.MinPoint.Y;
                                    if (br.Visible && bw > 0 && bh > 0 && bw / bh >= 1.2 && bw / bh <= 1.75)
                                    {
                                        if (!btr.IsFromExternalReference)
                                            titleblockBlocks.Add(new { name = bname, width = bw, height = bh,
                                                handle = id.Handle.ToString(), layout = lay.LayoutName,
                                                evidence = (bw >= 16 || Regex.IsMatch(bname,@"(?i)titleblock|border|ttbl")) ?
                                                    EvidenceFor(tr,ps,br,ext.Value) : Array.Empty<object>() });
                                    }
                                    if (bw >= 17.0 && bh >= 11.0 && bw <= 60.0 && bh <= 48.0)
                                    {
                                        if (bw * bh > paperWidth * paperHeight)
                                        {
                                            paperWidth = Math.Round(bw, 2);
                                            paperHeight = Math.Round(bh, 2);
                                        }
                                        if (btr != null && btr.IsFromExternalReference)
                                        {
                                            titleblockXrefs.Add(new { name = bname, path = btr.PathName, width = Math.Round(bw, 2), height = Math.Round(bh, 2) });
                                        }
                                    }
                                }

                                // Also collect attribute text for sheet number / title anchor detection
                                foreach (ObjectId attId in br.AttributeCollection)
                                {
                                    var att = tr.GetObject(attId, OpenMode.ForRead) as AttributeReference;
                                    if (att == null || string.IsNullOrWhiteSpace(att.TextString)) continue;
                                    string clean = CleanText(att.TextString);
                                    if (clean.Length > 0 && clean.Length <= 80)
                                    {
                                        psTexts.Add((clean, att.Position, att.Height, att.Rotation));
                                    }
                                }
                            }
                            else if (ent is DBText dt && !string.IsNullOrWhiteSpace(dt.TextString))
                            {
                                string clean = CleanText(dt.TextString);
                                if (clean.Length > 0 && clean.Length <= 80)
                                {
                                    psTexts.Add((clean, dt.Position, dt.Height, dt.Rotation));
                                }
                            }
                            else if (ent is MText mt && !string.IsNullOrWhiteSpace(mt.Text))
                            {
                                string clean = CleanText(mt.Text);
                                if (clean.Length > 0 && clean.Length <= 80)
                                {
                                    psTexts.Add((clean, mt.Location, mt.TextHeight, mt.Rotation));
                                }
                            }
                        }

                        if (paperWidth <= 0.0 && lay.PlotPaperSize.X > 0 && lay.PlotPaperSize.Y > 0)
                        {
                            double wIn = Math.Max(lay.PlotPaperSize.X, lay.PlotPaperSize.Y) / 25.4;
                            double hIn = Math.Min(lay.PlotPaperSize.X, lay.PlotPaperSize.Y) / 25.4;
                            paperWidth = Math.Round(wIn, 2);
                            paperHeight = Math.Round(hIn, 2);
                        }

                        // Detect sheet number & sheet title anchors in the title strip
                        if (sheetNumberAnchor == null && paperWidth > 0.0)
                        {
                            var sheetNoCandidate = psTexts
                                .Where(t => ArchSheetCodeRegex.IsMatch(t.Text) && t.Pos.X >= paperWidth - 8.0 && t.Pos.Y >= 0.0 && t.Pos.Y <= 8.0)
                                .OrderByDescending(t => t.Height)
                                .FirstOrDefault();

                            if (!string.IsNullOrEmpty(sheetNoCandidate.Text))
                            {
                                sheetNumberAnchor = new
                                {
                                    text = sheetNoCandidate.Text,
                                    x = Math.Round(sheetNoCandidate.Pos.X, 4),
                                    y = Math.Round(sheetNoCandidate.Pos.Y, 4),
                                    height = Math.Round(sheetNoCandidate.Height, 4),
                                    rotation = Math.Round(sheetNoCandidate.Rotation, 4)
                                };

                                var titleCandidate = psTexts
                                    .Where(t =>
                                        !ArchSheetCodeRegex.IsMatch(t.Text) &&
                                        t.Text.Length >= 4 &&
                                        Math.Abs(t.Pos.X - sheetNoCandidate.Pos.X) <= 3.5 &&
                                        t.Pos.Y > sheetNoCandidate.Pos.Y + 0.3 &&
                                        t.Pos.Y <= paperHeight &&
                                        (t.Pos.Y <= sheetNoCandidate.Pos.Y + 10.0 ||
                                         Math.Abs(Math.Sin(t.Rotation)) > 0.999) &&
                                        (t.Text.IndexOf("PLAN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         t.Text.IndexOf("CEILING", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         t.Text.IndexOf("FLOOR", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         t.Text.IndexOf("ELEVATION", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         t.Height >= 0.15))
                                    .OrderBy(t => Math.Abs(t.Pos.Y - (sheetNoCandidate.Pos.Y + 2.5)))
                                    .FirstOrDefault();

                                if (!string.IsNullOrEmpty(titleCandidate.Text))
                                {
                                    sheetTitleAnchor = new
                                    {
                                        text = titleCandidate.Text,
                                        x = Math.Round(titleCandidate.Pos.X, 4),
                                        y = Math.Round(titleCandidate.Pos.Y, 4),
                                        height = Math.Round(titleCandidate.Height, 4),
                                        rotation = Math.Round(titleCandidate.Rotation, 4)
                                    };
                                }
                            }
                        }

                        // Detect view title bar anchor sitting below the primary viewport
                        if (viewTitleAnchor == null && primaryVp != null)
                        {
                            double vpLeft = primaryVp.CenterPoint.X - primaryVp.Width / 2.0;
                            double vpRight = primaryVp.CenterPoint.X + primaryVp.Width / 2.0;
                            double vpBottom = primaryVp.CenterPoint.Y - primaryVp.Height / 2.0;

                            var vtCandidate = psTexts
                                .Where(t =>
                                    t.Pos.X >= vpLeft - 1.0 &&
                                    t.Pos.X <= vpRight + 1.0 &&
                                    t.Pos.Y <= vpBottom + 0.5 &&
                                    t.Pos.Y >= vpBottom - 2.5 &&
                                    (t.Text.IndexOf("PLAN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     t.Text.IndexOf("SCALE", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     t.Text.IndexOf("CEILING", StringComparison.OrdinalIgnoreCase) >= 0))
                                .OrderBy(t => Math.Abs(t.Pos.Y - (vpBottom - 0.6)))
                                .FirstOrDefault();

                            if (!string.IsNullOrEmpty(vtCandidate.Text))
                            {
                                viewTitleAnchor = new
                                {
                                    text = vtCandidate.Text,
                                    x = Math.Round(vtCandidate.Pos.X, 4),
                                    y = Math.Round(vtCandidate.Pos.Y, 4),
                                    offsetX = Math.Round(vtCandidate.Pos.X - vpLeft, 4),
                                    offsetY = Math.Round(vtCandidate.Pos.Y - vpBottom, 4)
                                };
                            }
                        }
                    }

                    tr.Commit();
                }

                return new
                {
                    file = filePath,
                    planLinks = PlanLinks(sideDb).Values.ToArray(),
                    insunits = (int)sideDb.Insunits,
                    paperWidth,
                    plotSizes, imageFiles,
                    paperHeight,
                    modelExtents,
                    titleblockXrefs,
                    rawModelExtents, frameLines,
                    titleblockBlocks,
                    viewports,
                    sheetNumberAnchor,
                    sheetTitleAnchor,
                    viewTitleAnchor
                };
            }
        }

        // Only reconstruct approved border geometry in a new database. Never import
        // previous project text, definitions, attributes, images, seals or references.
        private static object DrawStandIn(CleanJob job, SetupJobSpec spec)
        {
            double w=spec.SheetWidth, h=spec.SheetHeight, x=spec.TitleStripLeftX;
            if (!(w>=34 && w<=48 && h>=22 && h<=36 && x>w-7 && x<w-2))
                throw new InvalidOperationException("Invalid stand-in size.");
            using (var output = new Database(true,true))
            {
                output.Insunits=UnitsValue.Inches;
                using (var tr=output.TransactionManager.StartTransaction())
                {
                    var bt=(BlockTable)tr.GetObject(output.BlockTableId,OpenMode.ForRead);
                    var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForWrite);
                    void Add(Entity e)
                    {
                        ms.AppendEntity(e);
                        tr.AddNewlyCreatedDBObject(e,true);
                    }
                    foreach (var l in spec.BorderLines)
                        Add(new Line(new Point3d(l[0],l[1],0),new Point3d(l[2],l[3],0)));
                    double span=spec.BorderSpan;
                    void Caption(string value, double y, double height)
                    {
                        var mt=new MText();
                        mt.SetDatabaseDefaults(output);
                        mt.Attachment=AttachmentPoint.MiddleCenter;
                        mt.Width=span-.20;
                        mt.TextHeight=height;
                        mt.Contents=value;
                        mt.Location=new Point3d(x+span/2,y,0);
                        Add(mt);
                    }
                    double bottom=spec.SheetNumberAnchor.Y-.55;
                    Caption("TEMPORARY BORDER",bottom+4.45,.125);
                    Caption("NOT FOR ISSUE",bottom+4.15,.12);
                    Caption(spec.ProjectLabel,bottom+3,.12);
                    var bounds=ComputeRawExtents(tr,ms);
                    if (bounds==null || Math.Abs(bounds.MinX)>.001 || Math.Abs(bounds.MinY)>.001 ||
                        Math.Abs(bounds.MaxX-w)>.001 || Math.Abs(bounds.MaxY-h)>.001)
                        throw new InvalidOperationException("Stand-in frame failed verification.");
                    tr.Commit();
                }
                output.UpdateExt(true);
                output.SaveAs(job.Output,DwgVersion.Current);
                return new { width=w,height=h,normalized=true,titleStripLeftX=x,temporary=true };
            }
        }

        // Only called on a staged prior x-TB. Clean before cloning so removed
        // stamp definitions and their raster links never enter the destination.
        private static void RetargetBorder(Transaction tr, BlockTableRecord model, SetupJobSpec spec,
            Dictionary<ObjectId,string> fields, Extents3d box)
        {

            var replacements = new Dictionary<ObjectId,string>();
            double w=(box.MaxPoint.X-box.MinPoint.X)*spec.TitleblockScale;
            double h=(box.MaxPoint.Y-box.MinPoint.Y)*spec.TitleblockScale;
            var texts=BorderItems(tr,model,null,BorderTransform(box,spec.TitleblockScale),w,h)
                .Where(t=>t.H>0 && t.Text.Length>0).ToList();
            // Some finished Xrefs have their sheet-specific lettering removed entirely.
            // Only rebuild the pair in a known blank Description/Scale stack.
            if (!fields.ContainsValue("NO") && !fields.ContainsValue("TITLE") &&
                spec.PriorOutline != null && spec.TitleblockScale==1)
            {
                var desc=texts.Where(t=>t.Text.Equals("Description",StringComparison.OrdinalIgnoreCase)
                    && t.Y<5 && t.Y>3).ToList();
                var scales=texts.Where(t=>t.Text.Equals("Scale",StringComparison.OrdinalIgnoreCase)
                    && t.Y<3 && t.Y>2).ToList();
                if (desc.Count==1 && scales.Count==1 && Math.Abs(desc[0].X-scales[0].X)<.15 &&
                    texts.Any(t=>t.Text.Equals("Project Number",StringComparison.OrdinalIgnoreCase)) &&
                    !texts.Any(t=>t.X>desc[0].X-.2 && t.Y<desc[0].Y-.15 && t.Y>.65 && t.H>.11 && t!=scales[0]))
                {
                    tr.GetObject(model.ObjectId,OpenMode.ForWrite);
                    void Placeholder(string role,double y,double height)
                    {
                        var m=new MText();
                        m.SetDatabaseDefaults(model.Database);
                        m.Attachment=AttachmentPoint.TopLeft;
                        m.TextHeight=height;
                        m.Width=w-desc[0].X-.8;
                        m.Location=new Point3d(box.MinPoint.X+desc[0].X,box.MinPoint.Y+y,0);
                        m.Contents=role;
                        fields[model.AppendEntity(m)]=role;
                        tr.AddNewlyCreatedDBObject(m,true);
                    }
                    Placeholder("TITLE",desc[0].Y-.24,.16);
                    Placeholder("NO",scales[0].Y*.59,.42);
                }
            }
            if (!fields.ContainsValue("NO") || !fields.ContainsValue("TITLE"))
                throw new InvalidOperationException("Prior sheet lettering is ambiguous.");
            var repeated=new HashSet<ObjectId>(texts.GroupBy(t=>t.Entity.ObjectId)
                .Where(g=>g.Count()>1).Select(g=>g.Key));
            void Set(BorderItem item,string value)
            {
                if (item==null) return;
                if (repeated.Contains(item.Entity.ObjectId))
                    throw new InvalidOperationException("Shared prior project field.");
                replacements[item.Entity.ObjectId]=value ?? "";
            }
            foreach (var t in texts)
            {
                if (Regex.IsMatch(t.Tag,@"^(PROJECT|PROJ|JOB)(NAME|TITLE)$")) Set(t,spec.ProjectLabel);
                if (Regex.IsMatch(t.Tag,@"^(PROJECT|PROJ|JOB)(NUMBER|NO|NUM|ID)$") || t.Text==spec.PriorNumber)
                    Set(t,spec.CurrentNumber);
                if (Regex.IsMatch(t.Tag,@"^(PROJECT|PROJ|JOB|SITE)?(STREET|ADDRESS)1?$")) Set(t,spec.CurrentAddress);
                if (Regex.IsMatch(t.Tag,@"^(PROJECT|PROJ|JOB|SITE)?(CITY|ADDRESS2)$")) Set(t,spec.CurrentCity);
            }
            // Revit exports often separate a caption and the value immediately below it.
            foreach (var label in texts.Where(t=>Regex.IsMatch(t.Text,@"(?i)^(project|job) (name|title):?$")))
            {
                var value=texts.Where(t=>Math.Abs(t.X-label.X)<.4 && label.Y-t.Y>.08 &&
                    label.Y-t.Y<.85 && t.H>label.H && !fields.ContainsKey(t.Entity.ObjectId))
                    .OrderBy(t=>label.Y-t.Y).FirstOrDefault();
                Set(value,spec.ProjectLabel);
            }
            // MBH-style project cell: a heading followed by one combined
            // address line or two separate street and city rows.
            string Caption(string v) => Regex.Replace(v.ToUpperInvariant(),@"[\s.:]+","");
            var projects=texts.Where(t=>Caption(t.Text)=="PROJECT").ToList();
            if (projects.Count==1)
            {
                var caption=projects[0];
                var rows=texts.Where(t=>Math.Abs(t.X-caption.X)<.38 && t.Y<caption.Y-.12 &&
                    t.Y>caption.Y-1.35 && t.H>caption.H && !fields.ContainsKey(t.Entity.ObjectId))
                    .OrderByDescending(t=>t.Y).ToList();
                if (rows.Count>=2 && Regex.IsMatch(rows[1].Text,@"^\d+\s"))
                {
                    Set(rows[0],spec.ProjectLabel);
                    bool separate=rows.Count>=3 && Regex.IsMatch(rows[2].Text,@"(?i),\s*[a-z]{2}\b");
                    Set(rows[1],separate ? spec.CurrentAddress : string.Join(", ",
                        new[]{spec.CurrentAddress,spec.CurrentCity}.Where(v=>!string.IsNullOrWhiteSpace(v))));
                    if (separate) Set(rows[2],spec.CurrentCity);
                }
                foreach (var label in texts.Where(t=>Caption(t.Text)=="PROJECTNO"))
                {
                    var values=texts.Where(t=>t.X>label.X+.5 && Math.Abs(t.Y-label.Y)<.14 &&
                        Regex.IsMatch(t.Text,@"^\d{4,8}$")).ToList();
                    if (values.Count==1)
                    {
                        Set(values[0],spec.CurrentNumber);
                        // Revit can leave the old architect ID on Defpoints.
                        // Reuse the caption layer only for a confirmed new job number.
                        var number=values[0].Entity;
                        if (!string.IsNullOrWhiteSpace(spec.CurrentNumber) &&
                            number.Layer.Equals("Defpoints",StringComparison.OrdinalIgnoreCase))
                        {
                            tr.GetObject(number.ObjectId,OpenMode.ForWrite,false,true);
                            number.LayerId=label.Entity.LayerId;
                        }
                    }
                }
            }
            // A stacked job heading above a street and city/state/ZIP. Restrict
            // this search to the top of the sheet, above consultant cards.
            var city=texts.Where(t=>t.Y>h*.78 && Regex.IsMatch(t.Text,@"(?i)\b[A-Z]{2}\s+\d{5}(-\d{4})?$"))
                .OrderByDescending(t=>t.Y).FirstOrDefault();
            if (city!=null)
            {
                var street=texts.Where(t=>Math.Abs(t.X-city.X)<.6 && t.Y>city.Y+.05 &&
                    t.Y<city.Y+.65 && Regex.IsMatch(t.Text,@"^\d+\s+\S+"))
                    .OrderBy(t=>t.Y).FirstOrDefault();
                if (street!=null)
                {
                    var heading=texts.Where(t=>Math.Abs(t.X-street.X)<.6 && t.Y>street.Y+.08 &&
                        t.Y<street.Y+1.2 && t.H>=street.H*.85 && t.Text.Length>2)
                        .OrderByDescending(t=>t.Y).FirstOrDefault();
                    if (heading!=null)
                    {
                        Set(heading,spec.ProjectLabel);
                        Set(street,spec.CurrentAddress);
                        Set(city,spec.CurrentCity);
                        if (!replacements.ContainsValue(spec.CurrentNumber) && string.IsNullOrEmpty(spec.CurrentAddress))
                            Set(street,spec.CurrentNumber);
                    }
                }
            }
            if (!replacements.ContainsValue(spec.ProjectLabel))
                throw new InvalidOperationException("Cannot locate prior project heading.");

            // Keep office contact rows adjacent to a telephone line. Require
            // recognizable contact syntax so issue and project rows cannot qualify.
            var office=new HashSet<ObjectId>();
            foreach (var phone in texts.Where(t=>Regex.IsMatch(t.Text,@"(?i)^(tel|fax|phone)\b")))
                foreach (var t in texts.Where(t=>Math.Abs(t.Y-phone.Y)<.94 && Math.Abs(t.X-phone.X)<2.5))
                    if (!t.Text.Contains(spec.PriorNumber) && Regex.IsMatch(t.Text,@"(?i)^(?:tel\b|fax\b|phone\b|suite\b|united states$|\d+\s+.*(?:street|st\.?|boulevard|blvd\.?|road|ave\.?|drive|dr\.?)$|[a-z .]+,\s*[a-z]{2}\s+\d{5}$)"))
                        office.Add(t.Entity.ObjectId);
            // Remove the small delta around a revision number only when a
            // dated issue row is on the same baseline, never ordinary border lines.
            var deltas=new HashSet<ObjectId>();
            foreach (var rev in texts.Where(t=>Regex.IsMatch(t.Text,@"^\d{1,2}$") && t.Y>3 &&
                texts.Any(d=>d.X>t.X && Math.Abs(d.Y-t.Y)<.12 &&
                    Regex.IsMatch(d.Text,@"^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}$"))))
            {
                foreach (ObjectId id in model)
                {
                    var edge=tr.GetObject(id,OpenMode.ForRead) as Entity;
                    if (!(edge is Line || edge is Polyline || edge is Polyline2d || edge is Solid)) continue;
                    var bounds=TryGetExtents(edge);
                    if (!bounds.HasValue) continue;
                    var b=bounds.Value;
                    b.TransformBy(BorderTransform(box,spec.TitleblockScale));
                    if (b.MinPoint.X>rev.X-.19 && b.MaxPoint.X<rev.X+.19 &&
                        b.MinPoint.Y>rev.Y-.18 && b.MaxPoint.Y<rev.Y+.18) deltas.Add(id);
                }
            }
            var visited=new HashSet<ObjectId>();
            bool Sensitive(string name) => Regex.IsMatch(name ?? "",
                @"(?i)stamp|signature|seal|(?:^|[^a-z])(?:[a-z]{0,3}sig)(?:[^a-z]|$)");
            void Clean(Entity e, bool logo=false)
            {
                if (e==null || !visited.Add(e.ObjectId)) return;
                var block=e as BlockReference;
                var image=e as RasterImage;
                string file=image==null || image is Wipeout ? "" :
                    ((RasterImageDef)tr.GetObject(image.ImageDefId,OpenMode.ForRead)).SourceFileName;
                if (deltas.Contains(e.ObjectId) || Sensitive(e.Layer) || Sensitive(block?.Name) || Sensitive(file))
                {
                    tr.GetObject(e.ObjectId,OpenMode.ForWrite,false,true).Erase();
                    return;
                }
                if (e is Ole2Frame oleFrame)
                {
                    if (oleFrame.IsLinked || !(oleFrame.Type.ToString().EndsWith("Static",StringComparison.OrdinalIgnoreCase)
                        || Regex.IsMatch(oleFrame.UserType ?? "",@"(?i)^(?:bitmap image|picture|paintbrush picture|device independent bitmap|image)$")))
                        throw new InvalidOperationException("Unsupported prior artwork: "+oleFrame.Type+" "+oleFrame.UserType);
                    return;
                }
                if (e is UnderlayReference || e is Table || e is MLeader || e is ProxyEntity)
                    throw new InvalidOperationException("Prior border contains unaudited embedded content.");
                if (block!=null)
                {
                    var def=(BlockTableRecord)tr.GetObject(block.BlockTableRecord,OpenMode.ForRead);
                    if (def.IsFromExternalReference && Regex.IsMatch(block.Name,@"(?i)^acies[-_ ]?logo"))
                    {
                        // Only embed ACIES's own office logo from the standards drive.
                        var source=def.PathName;
                        if (!Path.IsPathRooted(source) ||
                            !Path.GetFullPath(source).StartsWith(@"P:\Standards\",StringComparison.OrdinalIgnoreCase) ||
                            !Regex.IsMatch(Path.GetFileName(source),@"(?i)^acies[-_ ]?logo.*\.dwg$") || !File.Exists(source))
                        {
                            spec.MissingLogos.Add(block.Name);
                            tr.GetObject(e.ObjectId,OpenMode.ForWrite,false,true).Erase();
                            return;
                        }
                        using (var art=new Database(false,true))
                        {
                            art.ReadDwgFile(source,FileOpenMode.OpenForReadAndAllShare,true,"");
                            art.CloseInput(true);
                            var id=model.Database.Insert("ACIES-LOGO-"+block.Handle.ToString(),art,true);
                            tr.GetObject(e.ObjectId,OpenMode.ForWrite,false,true);
                            block.BlockTableRecord=id;
                            def=(BlockTableRecord)tr.GetObject(id,OpenMode.ForRead);
                        }
                    }
                    if (def.IsFromExternalReference || block.IsDynamicBlock)
                        throw new InvalidOperationException("Unresolved or dynamic prior border: "+block.Name);
                    logo=logo || Regex.IsMatch(block.Name,@"(?i)logo");
                    foreach (ObjectId id in block.AttributeCollection) Clean(tr.GetObject(id,OpenMode.ForRead) as Entity);
                    foreach (ObjectId id in def.Cast<ObjectId>().ToArray()) Clean(tr.GetObject(id,OpenMode.ForRead) as Entity,logo);
                    return;
                }
                if (!(e is MText || e is DBText)) return;
                string old=(e is MText mt ? mt.Text : ((DBText)e).TextString).Trim();
                // Only static captions survive by default. Clear revision history,
                // consultant assignments, hidden attribute defaults and issue dates.
                string value="";
                if (fields.TryGetValue(e.ObjectId,out var field))
                    value=field=="TITLE" ? "SHEET TITLE" : field=="NO" ? "E-1" : "";
                else if (!replacements.TryGetValue(e.ObjectId,out value))
                {
                    if (Regex.IsMatch(Caption(old),@"^(DRAWINGTITLE|DRAWINGNO|PROJECTNO|QA/QC|SCALE|REVNO)$") ||
                        Regex.IsMatch(old,@"(?i)^(Drawings and written material appearing|unpublished work of the Architect|disclosed without written consent)") ||
                        office.Contains(e.ObjectId) || (old.StartsWith("©") && !old.Contains(spec.PriorNumber)) || (logo && !(e is AttributeDefinition || e is AttributeReference)
                        && !old.Contains(spec.PriorNumber) && !Regex.IsMatch(old,@"\d{1,2}[./-]\d{1,2}[./-]\d{2,4}")))
                        value=old;
                    else if (Regex.IsMatch(old,@"(?i)^(?:sheet|drawing|project|job|scale|graphic scale|submittal|description|date|title|revision|rev\.?|no\.?|number|seal / signature|drawn by|checked by|issued for|architect|consultant|address|client|sheet (title|number|no\.?)|drawing (title|number|no\.?)|(?:project|job) (name|title|address|number|no\.?))\s*:?$"))
                        value=old;
                    else value="";
                }
                if (e.HasFields) throw new InvalidOperationException("Linked field in prior border.");
                tr.GetObject(e.ObjectId,OpenMode.ForWrite,false,true);
                if (e is MText m)
                {
                    var pos=m.Location;
                    m.Contents=value.Length==0 ? "" : FieldContents(m,value);
                    if (replacements.ContainsKey(e.ObjectId) && m.ActualWidth>2.45/spec.TitleblockScale)
                        m.TextHeight*=2.45/(m.ActualWidth*spec.TitleblockScale);
                    m.Location=pos;
                }
                else
                {
                    if (e is AttributeReference attr && attr.IsMTextAttribute)
                        throw new InvalidOperationException("Multiline attribute in prior border.");
                    var dt=(DBText)e;
                    dt.TextString=value;
                    if (replacements.ContainsKey(e.ObjectId) && value.Length>0)
                        dt.Height=Math.Min(dt.Height,2.45/(value.Length*.85*spec.TitleblockScale));
                }
            }
            foreach (ObjectId id in model.Cast<ObjectId>().ToArray())
            {
                var e=tr.GetObject(id,OpenMode.ForRead) as Entity;
                if (spec.PriorOutline!=null && e!=null)
                {
                    var ext=TryGetExtents(e);
                    if (ext.HasValue && (ext.Value.MinPoint.X>box.MaxPoint.X+.01 ||
                        ext.Value.MinPoint.Y>box.MaxPoint.Y+.01 || ext.Value.MaxPoint.X<box.MinPoint.X-.01 ||
                        ext.Value.MaxPoint.Y<box.MinPoint.Y-.01))
                    {
                        tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                        continue;
                    }
                }
                Clean(e);
            }
        }

        private static bool FitsStandardSheet(SetupExtentsSpec ext, double scale)
        {
            if (ext == null || !(scale > 0)) return false;
            double w = (ext.MaxX - ext.MinX) * scale;
            double h = (ext.MaxY - ext.MinY) * scale;
            if (double.IsNaN(w) || double.IsNaN(h) || w <= 0 || h <= 0) return false;
            var sizes = new[] { (34.0, 22.0), (36.0, 24.0), (42.0, 30.0), (48.0, 36.0) };
            foreach (var (sw, sh) in sizes)
            {
                double dx = sw - w, dy = sh - h;
                if (dx >= -0.45 && dx <= 2.65 && dy >= -0.45 && dy <= 2.10)
                    return true;
            }
            return false;
        }

        private static object PrepSetupTitleblock(Database db, CleanJob job)
        {
            if (string.IsNullOrWhiteSpace(job.Output))
                throw new InvalidOperationException("Titleblock prep requires an output path.");

            var spec = job.Setup;
            if (spec == null || !(spec.TitleblockScale > 0) || double.IsInfinity(spec.TitleblockScale))
                throw new InvalidOperationException("Missing validated titleblock scale.");

            if (spec.BorderLines != null) return DrawStandIn(job,spec);

            // Cross-database cloning carries nested definitions and attribute values, without
            // bringing the architect's model, layouts and viewports into the new drawing.
            using (var output = new Database(true, true))
            {
                var ids = new ObjectIdCollection();
                Dictionary<ObjectId,string> fields;
                bool useTrimmedExtents = false;
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                    if (!string.IsNullOrEmpty(spec.ExtractHandle))
                    {
                        var id = db.GetObjectId(false, new Handle(Convert.ToInt64(spec.ExtractHandle, 16)), 0);
                        var br = tr.GetObject(id, OpenMode.ForRead) as BlockReference;
                        if (br == null || !((BlockTableRecord)tr.GetObject(br.OwnerId,OpenMode.ForRead)).IsLayout ||
                            !string.Equals(br.Name, spec.ExtractBlockName, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("Titleblock insert changed after inspection.");
                        ids.Add(id);
                        fields = BorderSelection(tr,(BlockTableRecord)tr.GetObject(br.OwnerId, OpenMode.ForRead),
                            br, br.GeometricExtents, spec, ids);
                        // Revit exports the project name/address outside the bound insert.
                        // Preserve the labeled Project cell separately from the hidden sheet fields.
                        var def = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                        var labels = def.Cast<ObjectId>().Select(key => tr.GetObject(key, OpenMode.ForRead))
                            .OfType<MText>().Where(t => t.Text.Trim().Equals("Project", StringComparison.OrdinalIgnoreCase))
                            .ToList();
                        if (labels.Count == 1)
                        {
                            var label = labels[0];
                            var top = label.Location.TransformBy(br.BlockTransform);
                            var unit = label.TextHeight * Math.Abs(br.ScaleFactors.Y);
                            var layout = (BlockTableRecord)tr.GetObject(br.OwnerId, OpenMode.ForRead);
                            foreach (ObjectId key in layout)
                            {
                                var text = tr.GetObject(key, OpenMode.ForRead) as MText;
                                if (text == null || !text.Visible || text.LayerId != br.LayerId) continue;
                                var pos = text.Location;
                                if (Math.Abs(pos.X - top.X) < unit && top.Y - pos.Y > unit &&
                                    top.Y - pos.Y < 9 * unit && text.TextHeight >= unit)
                                    if (!ids.Contains(key)) ids.Add(key);
                            }
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(spec.ExtractBlockName))
                            throw new InvalidOperationException("Missing titleblock insert handle.");
                        var source = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
                        var rawBox = ComputeRawExtents(tr, source);
                        var box = spec.PriorOutline ?? rawBox;
                        if (spec.PriorOutline == null && !FitsStandardSheet(rawBox, spec.TitleblockScale))
                        {
                            var trimmedBox = ComputeTrimmedExtents(tr, source);
                            if (FitsStandardSheet(trimmedBox, spec.TitleblockScale))
                            {
                                box = trimmedBox;
                                useTrimmedExtents = true;
                            }
                        }
                        if (box == null) throw new InvalidOperationException("Empty titleblock.");
                        fields = BorderSelection(tr,source,null,new Extents3d(new Point3d(box.MinX,box.MinY,0),
                            new Point3d(box.MaxX,box.MaxY,0)),spec,ids);
                        if (!string.IsNullOrEmpty(spec.PriorNumber))
                            RetargetBorder(tr,source,spec,fields,new Extents3d(new Point3d(box.MinX,box.MinY,0),
                                new Point3d(box.MaxX,box.MaxY,0)));
                        double pad = 2.0 / Math.Max(spec.TitleblockScale, 1e-6);
                        foreach (ObjectId id in source)
                        {
                            var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                            if (ent == null || ent is ProxyEntity) continue;
                            if (useTrimmedExtents)
                            {
                                var ext = TryGetExtents(ent);
                                if (ext.HasValue && (ext.Value.MaxPoint.X < box.MinX - pad ||
                                                     ext.Value.MinPoint.X > box.MaxX + pad ||
                                                     ext.Value.MaxPoint.Y < box.MinY - pad ||
                                                     ext.Value.MinPoint.Y > box.MaxY + pad))
                                    continue;
                            }
                            if (!ids.Contains(id)) ids.Add(id);
                        }
                    }
                    if (ids.Count == 0) throw new InvalidOperationException("Empty titleblock selection.");
                    tr.Commit();
                }
                output.Insunits = UnitsValue.Inches;
                output.Insbase = Point3d.Origin;
                output.TileMode = true;
                var dest = SymbolUtilityServices.GetBlockModelSpaceId(output);
                var mapping = new IdMapping();
                try
                {
                    db.WblockCloneObjects(ids, dest, mapping, DuplicateRecordCloning.Replace, false);
                }
                catch (Autodesk.AutoCAD.Runtime.Exception ex) when (ex.ErrorStatus == Autodesk.AutoCAD.Runtime.ErrorStatus.NotAllowedForThisProxy)
                {
                    mapping = new IdMapping();
                    foreach (ObjectId id in ids)
                    {
                        var single = new ObjectIdCollection { id };
                        var stepMap = new IdMapping();
                        try
                        {
                            db.WblockCloneObjects(single, dest, stepMap, DuplicateRecordCloning.Replace, false);
                            foreach (IdPair pair in stepMap)
                            {
                                if (pair.IsCloned && !mapping.Contains(pair.Key))
                                    mapping.Add(pair);
                            }
                        }
                        catch (Autodesk.AutoCAD.Runtime.Exception singleEx) when (singleEx.ErrorStatus == Autodesk.AutoCAD.Runtime.ErrorStatus.NotAllowedForThisProxy)
                        {
                            // Skip entities that cannot be cloned due to non-cloneable proxy objects.
                        }
                    }
                }
                var media = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                double width, height, shiftX, shiftY, stripLeftX;
                object sheetNumberAnchor, sheetTitleAnchor;
                using (var tr = output.TransactionManager.StartTransaction())
                {
                    var bt = (BlockTable)tr.GetObject(output.BlockTableId, OpenMode.ForRead);
                    foreach (ObjectId id in bt)
                    {
                        var def = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                        if (def.IsFromExternalReference)
                            throw new InvalidOperationException("Bind dependent titleblock Xrefs before setup.");
                    }
                    var images = RasterImageDef.GetImageDictionary(output);
                    if (!images.IsNull)
                    {
                        foreach (DBDictionaryEntry entry in (DBDictionary)tr.GetObject(images, OpenMode.ForRead))
                        {
                            var image = tr.GetObject(entry.Value, OpenMode.ForRead) as RasterImageDef;
                            if (image == null || string.IsNullOrEmpty(image.SourceFileName)) continue;
                            string leaf = Path.GetFileName(image.SourceFileName);
                            var directory = Path.GetDirectoryName(job.Output);
                            if (File.Exists(Path.Combine(directory, leaf)))
                            {
                                image.UpgradeOpen();
                                // AutoCAD validates even relative raster paths at assignment.
                                string previous = Environment.CurrentDirectory;
                                try
                                {
                                    Environment.CurrentDirectory = directory;
                                    // Both the sheet and border resolve this path from their own folders.
                                    image.SourceFileName = Path.Combine("..", Path.GetFileName(directory), leaf);
                                    if (!image.IsLoaded) image.Load();
                                }
                                finally { Environment.CurrentDirectory = previous; }
                            }
                            media.Add(leaf);
                        }
                    }
                    var ms = (BlockTableRecord)tr.GetObject(dest, OpenMode.ForRead);
                    // Text box widths can extend beyond the border. Measure the insert itself.
                    var border = string.IsNullOrEmpty(spec.ExtractHandle) ? null :
                        ms.Cast<ObjectId>().Select(id => tr.GetObject(id, OpenMode.ForRead)).OfType<BlockReference>().Single();
                    SetupExtentsSpec Measure()
                    {
                        if (border == null) return useTrimmedExtents ? ComputeTrimmedExtents(tr, ms) : ComputeRawExtents(tr, ms);
                        var box = border.GeometricExtents;
                        return new SetupExtentsSpec { MinX = box.MinPoint.X, MinY = box.MinPoint.Y,
                            MaxX = box.MaxPoint.X, MaxY = box.MaxPoint.Y };
                    }
                    var bounds = spec.PriorOutline ?? Measure() ?? throw new InvalidOperationException("No measurable titleblock.");
                    shiftX = -bounds.MinX;
                    shiftY = -bounds.MinY;
                    var transform = Matrix3d.Scaling(spec.TitleblockScale, Point3d.Origin) *
                        Matrix3d.Displacement(new Vector3d(shiftX, shiftY, 0));
                    foreach (ObjectId id in ms)
                        ((Entity)tr.GetObject(id, OpenMode.ForWrite, false, true)).TransformBy(transform);
                    var after = Measure();
                    if (spec.PriorOutline == null && (after == null || Math.Abs(after.MinX) > .001 || Math.Abs(after.MinY) > .001))
                        throw new InvalidOperationException("Titleblock origin verification failed.");
                    width = after != null ? after.MaxX : 0;
                    height = after != null ? after.MaxY : 0;
                    if (spec.PriorOutline!=null)
                    {
                        var paper=spec.PriorOutline;
                        double pw=paper.MaxX-paper.MinX, ph=paper.MaxY-paper.MinY;
                        // Text widths and block extents can run past the paper.
                        // Check the actual perimeter again in the normalized output.
                        var sides=new HashSet<int>();
                        void CheckFrame(BlockTableRecord record,Matrix3d m,int depth)
                        {
                            if (depth>8 || sides.Count==4) return;
                            void Edge(Point3d a,Point3d b)
                            {
                                a=a.TransformBy(m); b=b.TransformBy(m);
                                if (Math.Abs(a.X-b.X)<.005 && Math.Abs(Math.Min(a.Y,b.Y))<.005 &&
                                    Math.Abs(Math.Max(a.Y,b.Y)-ph)<.005)
                                {
                                    if (Math.Abs(a.X)<.005) sides.Add(0);
                                    if (Math.Abs(a.X-pw)<.005) sides.Add(1);
                                }
                                if (Math.Abs(a.Y-b.Y)<.005 && Math.Abs(Math.Min(a.X,b.X))<.005 &&
                                    Math.Abs(Math.Max(a.X,b.X)-pw)<.005)
                                {
                                    if (Math.Abs(a.Y)<.005) sides.Add(2);
                                    if (Math.Abs(a.Y-ph)<.005) sides.Add(3);
                                }
                            }
                            foreach (ObjectId key in record)
                            {
                                if (sides.Count==4) break;
                                var e=tr.GetObject(key,OpenMode.ForRead) as Entity;
                                if (e==null || !e.Visible) continue;
                                if (e is Line l) Edge(l.StartPoint,l.EndPoint);
                                else if (e is Polyline pl)
                                {
                                    int count=pl.NumberOfVertices;
                                    for(int j=0;j<(pl.Closed ? count : count-1);j++)
                                        if(pl.GetBulgeAt(j)==0) Edge(pl.GetPoint3dAt(j),pl.GetPoint3dAt((j+1)%count));
                                }
                                else if (e is BlockReference br)
                                    CheckFrame((BlockTableRecord)tr.GetObject(br.BlockTableRecord,OpenMode.ForRead),
                                        m*br.BlockTransform,depth+1);
                            }
                        }
                        CheckFrame(ms,Matrix3d.Identity,0);
                        if (sides.Count!=4) throw new InvalidOperationException("Prior perimeter verification failed.");
                        width=pw;
                        height=ph;
                    }
                    DetectTitleblockCellAnchors(tr, ms, width, height, out sheetNumberAnchor, out sheetTitleAnchor, out stripLeftX);
                    HideBorderFields(output,tr,mapping,fields);
                    tr.Commit();
                }
                output.UpdateExt(true);
                output.SaveAs(job.Output, DwgVersion.Current);
                return new { missingLogos = spec.MissingLogos, reused = !string.IsNullOrEmpty(spec.PriorNumber), width, height, shiftX, shiftY, titleStripLeftX = stripLeftX,
                    fieldRoles = fields.Values.Distinct().ToArray(), sheetNumberAnchor, sheetTitleAnchor, media = media.ToArray(), normalized = true };
            }
        }

        // Measure architectural content rather than trimming arbitrary percentiles
        // of annotation, key plans and scale samples from the whole database.
        private static SetupExtentsSpec PlanBounds(Transaction tr, BlockTableRecord model, out bool tenant, List<double[]> wallBoxes = null)
        {
            tenant=false;
            var boxes=new List<Extents3d>();
            var work=new List<Extents3d>();
            int walls=0,newWalls=0,rooms=0;
            foreach (ObjectId id in model)
            {
                var e=tr.GetObject(id,OpenMode.ForRead) as Entity;
                if (e==null || !e.Visible) continue;
                var layer=(LayerTableRecord)tr.GetObject(e.LayerId,OpenMode.ForRead);
                if (layer.IsFrozen || layer.IsOff || !layer.IsPlottable) continue;
                var name=e.Layer.ToUpperInvariant().Split('$','|').Last();
                if (!Regex.IsMatch(name,@"(^|[-_ ])(WALLS?|DOORS?|GLAZ(ING)?|FURN|EQPM|STRS|AREA-IDEN|RMNA|RMNM)([-_ ]|$)")) continue;
                var bounds=TryGetExtents(e);
                if (!bounds.HasValue) continue;
                boxes.Add(bounds.Value);
                if (name.Contains("WALL"))
                {
                    walls++;
                    var b = bounds.Value;
                    if (wallBoxes != null && wallBoxes.Count < 20000) wallBoxes.Add(new[] { b.MinPoint.X, b.MinPoint.Y, b.MaxPoint.X, b.MaxPoint.Y });
                }
                if (name.StartsWith("N-"))
                {
                    work.Add(bounds.Value);
                    if(name.Contains("WALL")) newWalls++;
                    if(name=="N-RMNM") rooms++;
                }
            }
            // Never infer a crop from a partial sample on large backgrounds.
            if (wallBoxes != null && walls > wallBoxes.Count) wallBoxes.Clear();
            if (walls<10 || boxes.Count<25) return null;
            Extents3d Union(List<Extents3d> list)
            {
                var value=list[0];
                foreach (var b in list) value.AddExtents(b);
                return value;
            }
            var all=Union(boxes);
            if (rooms>=5 && newWalls>=10 && work.Count>boxes.Count*.7)
            {
                var proposed=Union(work);
                var delta=proposed.MaxPoint-proposed.MinPoint;
                if (delta.X>240 && delta.Y>240 && (all.MaxPoint.X-all.MinPoint.X)>delta.X*1.6)
                {
                    all=proposed;
                    tenant=true;
                }
            }
            if (all.MaxPoint.X-all.MinPoint.X<120 || all.MaxPoint.Y-all.MinPoint.Y<120) return null;
            return new SetupExtentsSpec {MinX=all.MinPoint.X,MinY=all.MinPoint.Y,MaxX=all.MaxPoint.X,MaxY=all.MaxPoint.Y};
        }

        // Some consultant packages separate the floor from its structural shell.
        // Use a unique direct DWG reference, never infer an origin from sheet dimensions.
        private static int AddFloorShell(Database db, SetupJobSpec spec)
        {
            if (string.IsNullOrEmpty(spec?.FloorShell)) return 0;
            using (var shell = new Database(false, true))
            {
                shell.ReadDwgFile(spec.FloorShell, FileOpenMode.OpenForReadAndAllShare, true, "");
                shell.CloseInput(true);
                using (var source = shell.TransactionManager.StartTransaction())
                using (var dest = db.TransactionManager.StartTransaction())
                {
                    var from = (BlockTableRecord)source.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(shell), OpenMode.ForRead);
                    var to = (BlockTableRecord)dest.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                    var tr = spec.ReverseShellLink ? source : dest;
                    var host = spec.ReverseShellLink ? from : to;
                    var transforms = new List<Matrix3d>();
                    foreach (ObjectId id in host)
                    {
                        if (!(tr.GetObject(id, OpenMode.ForRead) is BlockReference br)) continue;
                        var def = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                        if (def.IsFromExternalReference && string.Equals(def.Name, spec.ShellLinkName, StringComparison.OrdinalIgnoreCase))
                            transforms.Add(br.BlockTransform);
                    }
                    if (transforms.Count != 1) return 0;
                    var transform = spec.ReverseShellLink ? transforms[0].Inverse() : transforms[0];
                    var ids = new ObjectIdCollection();
                    foreach (ObjectId id in from)
                    {
                        var e = source.GetObject(id, OpenMode.ForRead) as Entity;
                        if (e == null || !e.Visible || e is DBText || e is MText || e is Hatch || e is Dimension) continue;
                        var layer = (LayerTableRecord)source.GetObject(e.LayerId, OpenMode.ForRead);
                        if (!layer.IsPlottable || layer.IsOff || layer.IsFrozen) continue;
                        if (!Regex.IsMatch(e.Layer, spec.ReverseShellLink ?
                            @"(?i)^(A|I|S)-(WALL|DOOR|GLAZ|COLS)(-|$)" : @"(?i)^ER-(WALLS|DOORS)(-|$)") ||
                            Regex.IsMatch(e.Layer, @"(?i)DEMO|HATCH|PATT")) continue;
                        if (e is BlockReference block && ((BlockTableRecord)source.GetObject(block.BlockTableRecord, OpenMode.ForRead)).IsFromExternalReference) continue;
                        ids.Add(id);
                    }
                    if (ids.Count == 0) return 0;
                    var map = new IdMapping();
                    shell.WblockCloneObjects(ids, to.ObjectId, map, DuplicateRecordCloning.MangleName, false);
                    int count = 0;
                    foreach (IdPair pair in map)
                    {
                        if (!pair.IsPrimary || !pair.IsCloned) continue;
                        var entity = (Entity)dest.GetObject(pair.Value, OpenMode.ForWrite, false, true);
                        entity.TransformBy(transform);
                        entity.Color = Color.FromRgb(145,145,145);
                        count++;
                    }
                    source.Commit();
                    dest.Commit();
                    return count;
                }
            }
        }

        private static readonly Regex BackgroundAnnotation = new Regex(
            @"(?i)(?:^|[-_$ .&/])(?:DIMS?|DIMENSIONS?|NOTES?|GNOTES?|KEY[-_ ]?N(?:OTES?)?|KNOTES?|ANNO(?:TATION)?S?|TEXT|TXT|DTLS?|DETLS?|DTAILS?|DTL[-_ ]?SYMS?|DETL[-_ ]?SYMS?|DETAILS?|CALLOUTS?|(?:SECT(?:ION)?|ELEV)[-_ ]?(?:MARK|TAG|SYMB?)S?|REV(?:ISION)?[-_ ]?CLOUDS?|MATCHLINES?)(?:$|[-_$ .&/])");
        private static readonly Regex BackgroundHatch = new Regex(
            @"(?i)(?:^|[-_$ .&/])(?:HATCH(?:ES)?|HATC|PATT(?:ERN)?S?|POCHE?)(?:$|[-_$ .&/])");

        private static object StylePlanBackground(Database db, Transaction tr)
        {
            var frozen = new List<string>();
            var visible = new HashSet<ObjectId>();
            int hatches = 0, green = 0, gray = 0;
            var layers = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            foreach (ObjectId id in layers)
            {
                var layer = (LayerTableRecord)tr.GetObject(id, OpenMode.ForRead);
                if (layer.IsDependent || !layer.IsPlottable || layer.IsFrozen) continue;
                if (BackgroundAnnotation.IsMatch(layer.Name))
                {
                    if (id == db.Clayer) db.Clayer = layers["0"];
                    layer.UpgradeOpen();
                    layer.IsFrozen = true;
                    frozen.Add(layer.Name);
                    continue;
                }
                if (layer.IsOff) continue;
                short index = (short)(BackgroundHatch.IsMatch(layer.Name) ? 9 : 3);
                layer.UpgradeOpen();
                layer.Color = Color.FromColorIndex(ColorMethod.ByAci, index);
                visible.Add(id);
                if (index == 9) gray++; else green++;
            }
            // Mixed layers need an explicit hatch override. Include local block definitions.
            var blocks = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            foreach (ObjectId id in blocks)
            {
                var block = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                if (block.IsDependent || block.IsFromExternalReference || block.IsFromOverlayReference ||
                    (block.IsLayout && id != blocks[BlockTableRecord.ModelSpace])) continue;
                foreach (ObjectId key in block)
                {
                    var entity = tr.GetObject(key, OpenMode.ForRead) as Entity;
                    if (entity == null || !visible.Contains(entity.LayerId) || entity is Wipeout ||
                        entity is RasterImage || entity is ProxyEntity) continue;
                    int desired = entity is Hatch ? 9 : 256;
                    if (entity is Hatch) hatches++;
                    if (entity.ColorIndex == desired && entity.Color.ColorMethod != ColorMethod.ByColor) continue;
                    tr.GetObject(key, OpenMode.ForWrite, false, true);
                    entity.ColorIndex = desired;
                }
            }
            return new { green, gray, hatches, frozen };
        }

        // Only direct, inserted, loaded-by-design references. Dependent records
        // belong to another DWG and must never be rebound by block name alone.
        private static Dictionary<ObjectId,string> PlanLinks(Database db)
        {
            var links = new Dictionary<ObjectId,string>();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var table = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                foreach (ObjectId id in table)
                {
                    var b = (BlockTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    if (!b.IsFromExternalReference || b.IsDependent || b.IsUnloaded || b.IsFromOverlayReference ||
                        string.IsNullOrWhiteSpace(b.PathName) || b.GetBlockReferenceIds(true,false).Count == 0) continue;
                    links[id] = b.PathName;
                }
                tr.Commit();
            }
            return links;
        }

        private static List<string> BindPlanLinks(Database db, SetupJobSpec spec, int shellEntities)
        {
            var warnings = new List<string>();
            if (spec?.PlanDependencies == null) return warnings;
            foreach (var link in PlanLinks(db))
            {
                if (link.Key.IsErased) continue;
                var leaf = Path.GetFileName(link.Value);
                if (!leaf.EndsWith(".dwg",StringComparison.OrdinalIgnoreCase)) leaf += ".dwg";
                try
                {
                    if (shellEntities > 0 && !spec.ReverseShellLink &&
                        string.Equals(leaf,Path.GetFileName(spec.FloorShell),StringComparison.OrdinalIgnoreCase))
                    {
                        // AddFloorShell has already copied the visible shell at its insert transform.
                        db.DetachXref(link.Key);
                        continue;
                    }
                    if (!spec.PlanDependencies.TryGetValue(link.Value, out var path) || !File.Exists(path))
                    {
                        warnings.Add("Missing or ambiguous nested Xref: " + leaf);
                        continue;
                    }
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var record = (BlockTableRecord)tr.GetObject(link.Key,OpenMode.ForWrite);
                        record.PathName = path;
                        tr.Commit();
                    }
                    var ids = new ObjectIdCollection(new[] {link.Key});
                    db.ReloadXrefs(ids);
                    db.BindXrefs(ids,false);
                    if (!link.Key.IsErased && PlanLinks(db).ContainsKey(link.Key))
                        throw new InvalidOperationException("DWG remained external after binding. Check dependent drawings.");
                }
                catch (System.Exception ex)
                {
                    // Never publish a link to a transient workspace after a failed bind.
                    if (!link.Key.IsErased)
                    {
                        using (var restore = db.TransactionManager.StartTransaction())
                        {
                            var record = (BlockTableRecord)restore.GetObject(link.Key,OpenMode.ForWrite);
                            if (record.IsFromExternalReference) record.PathName = link.Value;
                            restore.Commit();
                        }
                    }
                    warnings.Add("Could not bind nested Xref " + leaf + ": " + ex.Message);
                }
            }
            return warnings;
        }

        private static object PrepSetupXref(Database db, CleanJob job)
        {
            if (string.IsNullOrWhiteSpace(job.Output))
                throw new InvalidOperationException("Xref prep requires an output path.");

            if (db.Insunits == UnitsValue.Undefined)
            {
                db.Insunits = UnitsValue.Inches;
            }

            SetupExtentsSpec modelExtents = null, planExtents = null;
            // Measure the leased space before adding the connected building shell.
            SetupExtentsSpec suite = null;
            if (job.Setup?.ReverseShellLink == true)
            {
                using (var read = db.TransactionManager.StartTransaction())
                {
                    var model = (BlockTableRecord)read.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
                    suite = PlanBounds(read, model, out _);
                    read.Commit();
                }
            }
            int shellEntities = AddFloorShell(db, job.Setup);
            var nestedWarnings = BindPlanLinks(db, job.Setup, shellEntities);
            var wallBoxes = new List<double[]>();
            var equipment = new List<double[]>();
            var detailHints = new List<double[]>();
            object backgroundStyle = null;
            var sketch = job.Setup?.RegionPreview == true ? new List<double[]>() : null;
            void Segment(Point3d a, Point3d b)
            {
                if (sketch.Count < 60000)
                    sketch.Add(new[] { Math.Round(a.X, 2), Math.Round(a.Y, 2), Math.Round(b.X, 2), Math.Round(b.Y, 2) });
            }
            bool tenant=false;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                if (job.Setup?.StyleBackground == true)
                    backgroundStyle = StylePlanBackground(db, tr);
                else
                {
                    // Preserve the architect's hidden layers. Screen the visible underlay
                    // and suppress dimensions on the staged background only.
                    var layers = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                    foreach (ObjectId id in layers)
                    {
                        var layer = (LayerTableRecord)tr.GetObject(id, OpenMode.ForRead);
                        if (layer.IsDependent || layer.Name == "0" || layer.IsOff || layer.IsFrozen) continue;
                        layer.UpgradeOpen();
                        if (Regex.IsMatch(layer.Name, @"(?i)(^|[-_$])DIM(S|ENSION|ENSIONS)?($|[-_$])"))
                            layer.IsOff = true;
                        else
                            layer.Color = Color.FromRgb(140, 140, 140);
                    }
                }
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
                modelExtents = ComputeTrimmedExtents(tr, ms);
                planExtents = PlanBounds(tr, ms, out tenant, wallBoxes);
                foreach (ObjectId key in ms)
                {
                    var e=tr.GetObject(key,OpenMode.ForRead) as Entity;
                    if (e == null || !e.Visible || e is RasterImage) continue;
                    // Only emit coordinates and hint type, never the drawing text.
                    // Room tags can be on deliberately suppressed annotation layers.
                    if (detailHints.Count < 2000)
                    {
                        var layerName = e.Layer.ToUpperInvariant().Split('|', '$').Last();
                        var text = e is MText mt ? mt.Text : e is DBText dt ? dt.TextString : null;
                        if (!string.IsNullOrWhiteSpace(text) &&
                            (layerName == "EQUIP-TAG" || layerName.StartsWith("TAG-ROOM")))
                        {
                            var point = e is MText label ? label.Location : ((DBText)e).Position;
                            if (layerName == "EQUIP-TAG")
                                detailHints.Add(new[] {point.X,point.Y,1d});
                            else if (Regex.IsMatch(text.Trim(),@"(?i)^(?:KITCHEN|COOKLINE|PREP|PIZZA PREP|DISHWASHING|DINING|BAR)$"))
                                detailHints.Add(new[] {point.X,point.Y,2d});
                        }
                        else if (e is BlockReference outlet && layerName.StartsWith("A-ELEC") &&
                                 outlet.Name.IndexOf("Receptacle",StringComparison.OrdinalIgnoreCase)>=0)
                            detailHints.Add(new[] {outlet.Position.X,outlet.Position.Y,3d});
                    }
                    if (sketch != null || e is BlockReference)
                    {
                        var layer = (LayerTableRecord)tr.GetObject(e.LayerId, OpenMode.ForRead);
                        if (layer.IsOff || layer.IsFrozen || !layer.IsPlottable) continue;
                        if (e is BlockReference insert && equipment.Count < 5000)
                        {
                            var tag = e.Layer.ToUpperInvariant().Split('|', '$').Last();
                            if (tag == "ER-EQUIPMENT" || tag == "ER-DRAINS")
                                equipment.Add(new[] { insert.Position.X, insert.Position.Y, tag == "ER-DRAINS" ? 1d : 0d });
                        }
                        if (sketch != null && sketch.Count < 60000 && !(e is Hatch || e is Wipeout))
                        {
                            if (e is Line ln) Segment(ln.StartPoint, ln.EndPoint);
                            else if (e is Polyline poly)
                            {
                                int n = poly.NumberOfVertices;
                                for (int j = 1; j < n && sketch.Count < 60000; j++)
                                    Segment(poly.GetPoint3dAt(j-1), poly.GetPoint3dAt(j));
                                if (poly.Closed && n > 1) Segment(poly.GetPoint3dAt(n-1), poly.GetPoint3dAt(0));
                            }
                            else if (TryGetExtents(e) is Extents3d box)
                            {
                                var a = box.MinPoint;
                                var b = box.MaxPoint;
                                var c = new Point3d(a.X, b.Y, 0);
                                var d = new Point3d(b.X, a.Y, 0);
                                Segment(a,c); Segment(c,b); Segment(b,d); Segment(d,a);
                            }
                        }
                    }
                    if (e is BlockReference) continue;
                    if (!Regex.IsMatch(e.Layer,@"(?i)(^|[-_$ ])(wall|glaz|door|patt|poch|furn)")) continue;
                    tr.GetObject(key,OpenMode.ForWrite,false,true);
                    e.Color=Color.FromRgb(145,145,145);
                }
                tr.Commit();
            }

            db.SaveAs(job.Output, DwgVersion.Current);
            return new { insunits = (int)db.Insunits, modelExtents, planExtents, tenant, wallBoxes, equipment, detailHints, sketch, shellEntities, suite, backgroundStyle, nestedWarnings };
        }

        // The Novi power file also contains other plans. Produce a standalone E2.1
        // in staging, never edit the multi-layout donor or the project's own Xrefs.
        // Infer existing areas only for corroborated HHDA ceiling conventions.
        // Bounds are in model inches. Never classify a whole floor from E-WALL alone.
        private static List<double[]> ExistingAreas(SetupJobSpec spec)
        {
            var polygons=new List<double[]>();
            if(string.IsNullOrEmpty(spec.ScopeBase)||string.IsNullOrEmpty(spec.ScopeRcp))return polygons;
            var layers=new Dictionary<string,List<Extents3d>>();
            foreach(var path in new[]{spec.ScopeBase,spec.ScopeRcp})
            using(var side=new Database(false,true)){
                side.ReadDwgFile(path,FileOpenMode.OpenForReadAndAllShare,true,"");
                using(var tr=side.TransactionManager.StartTransaction()){
                    var bt=(BlockTable)tr.GetObject(side.BlockTableId,OpenMode.ForRead);
                    var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForRead);
                    foreach(ObjectId id in ms){
                        var e=tr.GetObject(id,OpenMode.ForRead) as Entity;
                        if(e==null)continue;
                        var layer=e.Layer.ToUpperInvariant();
                        if(layer.StartsWith("CL-")!=(path==spec.ScopeRcp))continue;
                        if(!Regex.IsMatch(layer,"^(CL-E-HATCH|CL-NGRID|CL-NHARDLID|CL-EXIST|N-WALL|E-WALL|N-MILL|A-GLAZ|E-POCHE)$"))continue;
                        if((layer=="CL-E-HATCH"||layer=="E-POCHE"||layer=="CL-NHARDLID")&&!(e is Hatch))continue;
                        var box=TryGetExtents(e);
                        if(!box.HasValue)continue;
                        if(!layers.ContainsKey(layer))layers[layer]=new List<Extents3d>();
                        layers[layer].Add(box.Value);
                    }
                }
            }
            List<Extents3d> Get(string key)=>layers.TryGetValue(key,out var list)?list:new List<Extents3d>();
            double X(Extents3d b)=>b.MinPoint.X;
            double Y(Extents3d b)=>b.MinPoint.Y;
            double R(Extents3d b)=>b.MaxPoint.X;
            double T(Extents3d b)=>b.MaxPoint.Y;
            var grid=Get("CL-NGRID");
            var walls=Get("E-WALL");
            bool ceiling=spec.SheetNumber=="MEP1.1" || spec.SheetNumber=="E1.1";
            var existing=Get("CL-E-HATCH");
            var added=Get("N-WALL");
            if(grid.Count<10||walls.Count<20||added.Count<5)return polygons;
            if(existing.Count>=4 && spec.ScopeEvidence=="remain"){
                double top=existing.Max(T),bottom=existing.Min(Y),left=existing.Min(X),right=existing.Max(R);
                if(Math.Abs(grid.Min(Y)-top)>18 || added.Min(Y)<top-12 || !Get("CL-EXIST").Any(b=>X(b)>left&&R(b)<=right&&Y(b)<top))return polygons;
                // Follow the lower office wing, leaving the recessed entry clear.
                var low=existing.Where(b=>Y(b)<bottom+12).ToList();
                double step=low.Max(T),corner=low.Min(X);
                var wing=existing.Where(b=>X(b)<corner-24).ToList();
                if(wing.Count==0||corner<=left||corner>=right||step>=top)return polygons;
                step=Math.Min(step,wing.Min(Y));
                var mill=Get("N-MILL").Where(b=>Y(b)>step && T(b)<top && X(b)>=left && R(b)<corner).ToList();
                var outline=new List<double>{left,step,corner,step,corner,bottom,right,bottom,right,top,left,top};
                if(!ceiling && mill.Count>0 && mill.Min(X)-left<12 && mill.Max(R)-left>24){
                    double end=mill.Max(R)+5;
                    double hi=mill.Max(T)+4,lo=mill.Min(Y)-4;
                    if(hi>=top || lo<=step || end>=corner)return polygons;
                    outline.AddRange(new[]{left,hi,end,hi,end,lo,left,lo});
                }
                polygons.Add(outline.ToArray());
            }
            else if(existing.Count==0 && spec.ScopeEvidence=="no-work"){
                // A perimeter office strip and two retained wings alongside a new grid.
                double x=grid.Min(X),y=grid.Max(T);
                var upper=walls.Where(b=>Y(b)>y+100&&R(b)-X(b)>500&&Math.Abs(R(b)-x)<24).ToList();
                var lower=walls.Where(b=>T(b)<y-200&&R(b)-X(b)>400&&R(b)<x).ToList();
                var hard=Get("CL-NHARDLID").Where(b=>R(b)<x-100&&T(b)-Y(b)>60).ToList();
                if(upper.Count!=1||lower.Count!=1||hard.Count!=1)return polygons;
                var u=upper[0];var l=lower[0];var h=hard[0];
                var island=walls.Where(b=>Math.Abs(Y(b)-Y(h))<10&&Math.Abs(R(b)-x)<32&&R(b)-X(b)>120).ToList();
                var jambs=added.Where(b=>T(b)-Y(b)>80&&T(b)<Y(h)&&Y(b)>Y(l)&&X(b)<R(h)).ToList();
                if(island.Count<1||jambs.Count<2||Math.Abs(R(l)-R(h))>36||Math.Abs(X(u)-X(l))>36)return polygons;
                double cut=jambs.Min(X),sill=jambs.Min(Y),head=island.Min(Y),east=R(h),west=X(u),baseY=Y(l);
                if(!(west<cut&&cut<east&&east<island.Min(X)&&island.Min(X)<x&&baseY<sill&&sill<head&&head<y&&y<T(u)))return polygons;
                if(ceiling){
                    // Continue to the lobby glazing only when the new grid stops at its side.
                    var lobby=Get("A-GLAZ").Where(b=>Math.Abs(X(b)-east)<24 && Math.Abs(R(b)-x)<36 &&
                        Y(b)<baseY-36 && T(b)-Y(b)<2).ToList();
                    if(lobby.Count==0 || grid.Min(Y)<baseY-24)return polygons;
                    double floor=lobby.Min(Y);
                    polygons.Add(new[]{west,baseY,east,baseY,east,floor,x,floor,x,T(u),west,T(u)});
                } else polygons.Add(new[]{west,baseY,east,baseY,east,sill,cut,sill,cut,head,east,head,east,y,island.Min(X),y,island.Min(X),head,x,head,x,T(u),west,T(u)});
            }
            return polygons;
        }

        private static int ShadeExisting(Database db,SetupJobSpec spec)
        {
            var polygons=ExistingAreas(spec);
            if(polygons.Count==0)return 0;
            using(var tr=db.TransactionManager.StartTransaction()){
                const string layer="E-EXISTING-REVIEW";
                EnsureLayerExists(db,tr,layer,9);
                var bt=(BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead);
                var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForWrite);
                foreach(var points in polygons){
                    var hatch=new Hatch();
                    ms.AppendEntity(hatch);tr.AddNewlyCreatedDBObject(hatch,true);
                    hatch.Layer=layer;
                    hatch.Color=Color.FromRgb(220,220,220);
                    hatch.SetHatchPattern(HatchPatternType.PreDefined,"SOLID");
                    var loop=new Point2dCollection();
                    var bulges=new DoubleCollection();
                    for(int i=0;i<points.Length;i+=2){
                        loop.Add(new Point2d(points[i],points[i+1]));bulges.Add(0);
                    }
                    loop.Add(loop[0]);bulges.Add(0);
                    hatch.AppendLoop(HatchLoopTypes.External,loop,bulges);
                    hatch.EvaluateHatch(true);
                    var order=(DrawOrderTable)tr.GetObject(ms.DrawOrderTableId,OpenMode.ForWrite);
                    order.MoveToBottom(new ObjectIdCollection(new[]{hatch.ObjectId}));
                }
                tr.Commit();
            }
            return polygons.Count;
        }

        private static object BranchSheet(Database db,CleanJob job)
        {
            var spec=job.Setup;
            string code=spec.SheetNumber;
            string source=spec.TargetLayoutName;
            var manager=LayoutManager.Current;
            manager.CurrentLayout=source;
            var others=new List<string>();
            var refs=new List<ObjectId>();
            using(var tr=db.TransactionManager.StartTransaction())
            {
                foreach(DBDictionaryEntry pair in (DBDictionary)tr.GetObject(db.LayoutDictionaryId,OpenMode.ForRead)){
                    var l=(Layout)tr.GetObject(pair.Value,OpenMode.ForRead);
                    if(!l.ModelType && l.LayoutName!=source)others.Add(l.LayoutName);
                }
                foreach(ObjectId id in (BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead)){
                    var b=(BlockTableRecord)tr.GetObject(id,OpenMode.ForRead);
                    if(b.IsFromExternalReference && !b.IsDependent)refs.Add(id);
                }
                tr.Commit();
            }
            foreach(string name in others)manager.DeleteLayout(name);
            foreach(var id in refs)if(!id.IsErased)db.DetachXref(id);
            if(source!=code)manager.RenameLayout(source,code);
            var root=Path.GetDirectoryName(job.Output);
            bool demo=code=="E1.0", roof=code=="E2.4", energy=code=="E6.1";
            bool telecom=code=="E5.3" && spec.ViewTitle=="prototype";
            bool detail=telecom||code=="E5.4"||code=="E5.5";
            bool found=false,framed=false;
            using(var tr=db.TransactionManager.StartTransaction())
            {
                var bt=(BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead);
                var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForRead);
                var l=(Layout)tr.GetObject(manager.GetLayoutId(code),OpenMode.ForRead);
                var ps=(BlockTableRecord)tr.GetObject(l.BlockTableRecordId,OpenMode.ForWrite);
                if(telecom){
                    // Retain prototype rack and wall elevations, exclude the site IDF plan.
                    foreach(ObjectId id in ms.Cast<ObjectId>().ToArray()){
                        var ext=TryGetExtents((Entity)tr.GetObject(id,OpenMode.ForRead));
                        if(ext.HasValue){
                            var lo=ext.Value.MinPoint;var hi=ext.Value.MaxPoint;
                            if((lo.X>134 && hi.X<427 && lo.Y>209 && hi.Y<342) ||
                               (lo.X>487 && hi.X<556 && lo.Y>77 && hi.Y<215))continue;
                        }
                        tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                    }
                }
                if(!detail)foreach(ObjectId id in ms.Cast<ObjectId>().ToArray())tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                foreach(ObjectId id in ps.Cast<ObjectId>().ToArray())
                {
                    var e=(Entity)tr.GetObject(id,OpenMode.ForRead);
                    if(e is Viewport v && v.Number==1)continue;
                    var box=TryGetExtents(e);
                    var a=box?.MinPoint??Point3d.Origin;
                    var b=box?.MaxPoint??Point3d.Origin;
                    string layer=e.Layer.ToUpperInvariant();
                    if((code=="MEP1.1"||code=="E1.1") && a.Y>1.4 && b.Y<2.35 && a.X>9 && a.X<10)
                    {
                        tr.GetObject(id,OpenMode.ForWrite,false,true);
                        if(e is Line rule){
                            if(rule.StartPoint.X<rule.EndPoint.X)rule.StartPoint=new Point3d(3,rule.StartPoint.Y,0);
                            else rule.EndPoint=new Point3d(3,rule.EndPoint.Y,0);
                        }
                        else e.TransformBy(Matrix3d.Displacement(new Vector3d(-6.82,0,0)));
                    }
                    if(e is BlockReference br && (br.Name=="SheetNo"||br.Name=="TITLE") && a.X>0 && a.X<42 && a.Y>0 && a.Y<30){
                        bool sheet=br.Name=="SheetNo";
                        if(sheet)found=true;
                        int index=0;
                        foreach(ObjectId key in br.AttributeCollection){
                            var attr=(AttributeReference)tr.GetObject(key,OpenMode.ForWrite);
                            if(sheet && attr.Tag=="TI.X.X")attr.TextString=code;
                            else if(sheet && code=="E5.6")attr.TextString=index++==0?"GREETER DESK":index==2?"DETAILS":"";
                            else if(sheet && (demo||roof))attr.TextString=index++==0?(demo?"ELECTRICAL":"ROOF PLAN"):index==2&&demo?"DEMOLITION PLAN":"";
                            else if(!sheet && demo && attr.TextString.Contains("PLAN"))attr.TextString="ELECTRICAL DEMOLITION PLAN";
                            else if(!sheet && roof)attr.TextString=attr.TextString.Contains("PLAN")?"ROOF PLAN":"NOT TO SCALE";
                        }
                        continue;
                    }
                    if(e is Viewport vp && job.Files.Length>1 && vp.Width>12 && a.X>0){
                        vp.UpgradeOpen();vp.Locked=false;
                        vp.ViewTarget=new Point3d(spec.ExactViewport.ViewTargetX,spec.ExactViewport.ViewTargetY,0);
                        vp.ViewCenter=Point2d.Origin;
                        double w=Math.Max(16.7,Math.Min(28,spec.ExactViewport.Width));
                        vp.Width=w;vp.Height=18.4;
                        vp.CenterPoint=new Point3d(Math.Max(11.3,2.4+w/2),Math.Max(2.55,a.Y)+9.2,0);
                        vp.CustomScale=1.0/64;vp.Locked=true;framed=true;
                        continue;
                    }
                    bool drop=energy||code=="E5.6"||a.X>42||b.X<0||a.Y>30||b.Y<0||layer.StartsWith("REV")||
                        e is RasterImage||e is PdfReference||(!detail && e is Viewport)||
                        (a.X>38.3 && a.Y>3)|| (demo && a.Y>4) ||
                        (roof && a.Y>4 && a.Y<23.4)||
                        (code=="E3.1" && !(layer=="BORDER" || (a.X<7.5 && a.Y>4 && a.Y<17 && layer=="ATB_TITLES" || a.X>1.8 && b.X<12.55 && a.Y>17.5 && b.Y<29.2)))||
                        (!telecom && code=="E5.3" && a.X<26);
                    if(!telecom && code=="E5.3" && a.X>11 && b.X<25 && a.Y>13 && b.Y<29.1 && layer=="ATB_TITLES"){
                            tr.GetObject(id,OpenMode.ForWrite,false,true);
                            e.TransformBy(Matrix3d.Displacement(new Vector3d(14.2,0,0)));
                            drop=false;
                    } else if(!telecom && code=="E5.3")drop=true;
                    if(code=="E2.3" && spec.ViewTitle!="prototype" && a.X<38 && a.X>0 && a.Y>0){
                        bool top=a.Y>=19.5, middle=a.Y>=11.95 && !top, left=a.X<11.5 && a.Y<11.95;
                        if(top||middle||left){
                            bool band=top?a.Y<21.65&&b.Y<21.7:middle?a.Y<13.7&&b.Y<13.8:a.Y<3.2&&b.Y<3.3;
                            if(!band || layer!="ATB_TITLES" || (top && a.Y>20.8))drop=true;
                            else if(e is MText mt){
                                tr.GetObject(id,OpenMode.ForWrite,false,true);
                                mt.Contents="NOT USED";
                                mt.Location=new Point3d(mt.Location.X,top?(a.X>20?20.9:20.6):middle?12.94:2.45,0);
                            }
                        }
                    }
                    if(code=="E2.3" && layer=="EL-N-PWR" && a.X>29 && a.Y>13 && a.Y<19)drop=true;
                    if(drop)tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                }
                if(!found||(!framed && job.Files.Length>1))throw new InvalidOperationException("Unexpected layout "+code);
                if(code=="E5.6"){
                    for(int j=0;j<4;j++){
                        var rel=Path.Combine("Xrefs","Greeter"+(j+1)+".png");
                        var def=new RasterImageDef{SourceFileName=Path.Combine(root,rel)};
                        def.Load();
                        var dictId=RasterImageDef.GetImageDictionary(db);
                        if(dictId.IsNull)dictId=RasterImageDef.CreateImageDictionary(db);
                        var dict=(DBDictionary)tr.GetObject(dictId,OpenMode.ForWrite);
                        var key=dict.SetAt("Desk"+j,def);tr.AddNewlyCreatedDBObject(def,true);
                        var img=new RasterImage{ImageDefId=key,ShowImage=true,Layer="0"};
                        img.Orientation=new CoordinateSystem3d(new Point3d(3.5+17*(j%2),15.7-11.6*(j/2),0),new Vector3d(16.6,0,0),new Vector3d(0,16.6*def.Size.Y/def.Size.X,0));
                        ps.AppendEntity(img);tr.AddNewlyCreatedDBObject(img,true);
                        RasterImage.EnableReactors(true);img.AssociateRasterDef(def);def.SourceFileName=rel;def.Load();
                    }
                    foreach(var element in new Entity[]{
                        new Circle(new Point3d(3.32,2.5,0),Vector3d.ZAxis,.32),
                        new Line(new Point3d(3.64,2.5,0),new Point3d(37,2.5,0)),
                        new DBText{Position=new Point3d(3.2,2.34,0),Height=.32,TextString="1"},
                        new DBText{Position=new Point3d(3.74,2.23,0),Height=.14,TextString="NOT TO SCALE"}}){
                        element.Layer="0";ps.AppendEntity(element);tr.AddNewlyCreatedDBObject(element,true);
                    }
                    var caption=new DBText{Layer="0",Position=new Point3d(3.74,2.6,0),Height=.36,TextString="DUAL GREETER DESK DETAILS"};
                    ps.AppendEntity(caption);tr.AddNewlyCreatedDBObject(caption,true);
                }
                if(roof){
                    var def=new RasterImageDef{SourceFileName=Path.Combine(root,"Xrefs","roof plan.png")};
                    def.Load();
                    var dictId=RasterImageDef.GetImageDictionary(db);
                    if(dictId.IsNull)dictId=RasterImageDef.CreateImageDictionary(db);
                    var dict=(DBDictionary)tr.GetObject(dictId,OpenMode.ForWrite);
                    var key=dict.SetAt("BranchRoof",def);tr.AddNewlyCreatedDBObject(def,true);
                    var img=new RasterImage{ImageDefId=key,ShowImage=true,Layer="0"};
                    img.Orientation=new CoordinateSystem3d(new Point3d(3,3.4,0),new Vector3d(16,0,0),new Vector3d(0,16*def.Size.Y/def.Size.X,0));
                    ps.AppendEntity(img);tr.AddNewlyCreatedDBObject(img,true);
                    RasterImage.EnableReactors(true);
                    img.AssociateRasterDef(def);
                    def.SourceFileName=Path.Combine("Xrefs","roof plan.png");
                    def.Load();
                }
                if(energy||code=="E3.1"||demo){
                    var text=new DBText{Position=new Point3d(3,27,0),Height=.18,TextString=energy?"ENERGY REPORTS PENDING":demo?"DEMOLITION SCOPE AND NOTES PENDING":"SITE ONE-LINE AND SCHEDULES PENDING"};
                    ps.AppendEntity(text);tr.AddNewlyCreatedDBObject(text,true);
                }
                tr.Commit();
            }
            foreach(string path in job.Files){
                var id=db.OverlayXref(Path.Combine(root,path),Path.GetFileNameWithoutExtension(path));
                using(var tr=db.TransactionManager.StartTransaction()){
                    ((BlockTableRecord)tr.GetObject(id,OpenMode.ForWrite)).PathName=path;
                    var bt=(BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead);
                    var l=(Layout)tr.GetObject(manager.GetLayoutId(code),OpenMode.ForRead);
                    var target=(BlockTableRecord)tr.GetObject(path==job.Files[0]?l.BlockTableRecordId:bt[BlockTableRecord.ModelSpace],OpenMode.ForWrite);
                    var br=new BlockReference(Point3d.Origin,id){Layer="0"};
                    target.AppendEntity(br);tr.AddNewlyCreatedDBObject(br,true);tr.Commit();
                }
            }
            int shaded=ShadeExisting(db,job.Setup);
            db.SaveAs(job.Output,DwgVersion.Current);
            return new {shaded,layout=code};
        }

        private static object SchwabPower(Database db, CleanJob job)
        {
            const string layout="E2.1";
            var folder=Path.Combine(Path.GetDirectoryName(job.Output),"Xrefs");
            Directory.CreateDirectory(folder);
            string plan=Path.Combine(folder,"Branch-Base.dwg"), border=Path.Combine(folder,"Branch-TB.dwg");
            if (File.Exists(job.Output)||File.Exists(plan)||File.Exists(border))
                throw new IOException("Branch staging must be empty.");
            SetupExtentsSpec bounds;
            using (var source=new Database(false,true))
            {
                source.ReadDwgFile(job.Files[0],FileOpenMode.OpenForReadAndAllShare,true,"");
                source.CloseInput(true);
                using(var tr=source.TransactionManager.StartTransaction())
                {
                    var bt=(BlockTable)tr.GetObject(source.BlockTableId,OpenMode.ForRead);
                    bounds=PlanBounds(tr,(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForRead),out _);
                    if(bounds==null || (int)source.Insunits>1) throw new InvalidOperationException("Check branch base units and footprint.");
                }
                using(var tr=source.TransactionManager.StartTransaction()){
                    var layers=(LayerTable)tr.GetObject(source.LayerTableId,OpenMode.ForRead);
                    if(layers.Has("BORDER"))((LayerTableRecord)tr.GetObject(layers["BORDER"],OpenMode.ForWrite)).IsOff=true;
                    tr.Commit();
                }
                PrepSetupXref(source,new CleanJob{Output=plan});
            }
            using(var tb=new Database(false,true))
            {
                tb.ReadDwgFile(job.Files[1],FileOpenMode.OpenForReadAndAllShare,true,"");
                tb.CloseInput(true);
                using(var tr=tb.TransactionManager.StartTransaction())
                {
                    bool client=false,project=false;
                    var bt=(BlockTable)tr.GetObject(tb.BlockTableId,OpenMode.ForRead);
                    var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForRead);
                    foreach(ObjectId id in ms.Cast<ObjectId>().ToArray())
                    {
                        var e=(Entity)tr.GetObject(id,OpenMode.ForRead);
                        string text=e is MText m?m.Text:e is DBText t?t.TextString:"";
                        if(text.Trim()==job.Setup.CurrentNumber)project=true;
                        if(text.Trim().Equals("CHARLES SCHWAB",StringComparison.OrdinalIgnoreCase))client=true;
                        bool remove=Regex.IsMatch(e.Layer,@"(?i)stamp|seal|sig(nature)?$")||
                            Regex.IsMatch(text.Trim(),@"^[0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4}$");
                        if(e is RasterImage image)
                        {
                            var def=(RasterImageDef)tr.GetObject(image.ImageDefId,OpenMode.ForWrite);
                            string leaf=Path.GetFileName(def.SourceFileName);
                            if (!leaf.Equals("acies_engineering_logo.jpeg",StringComparison.OrdinalIgnoreCase))remove=true;
                            else def.SourceFileName=Path.Combine("Xrefs",leaf);
                        }
                        if(remove)tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                    }
                    var images=RasterImageDef.GetImageDictionary(tb);
                    if(!images.IsNull)
                    {
                        var dict=(DBDictionary)tr.GetObject(images,OpenMode.ForRead);
                        var imageKeys=new List<ObjectId>();
                        foreach(DBDictionaryEntry pair in dict)imageKeys.Add(pair.Value);
                        foreach(var key in imageKeys)
                        {
                            var image=(RasterImageDef)tr.GetObject(key,OpenMode.ForRead);
                            if(Regex.IsMatch(image.SourceFileName,"(?i)sig|stamp|seal"))
                                tr.GetObject(key,OpenMode.ForWrite).Erase();
                        }
                    }
                    if(!client||!project)throw new InvalidOperationException("Target titleblock must identify Schwab and the current project number.");
                    tr.Commit();
                }
                tb.SaveAs(border,DwgVersion.Current);
            }
            var manager=LayoutManager.Current;
            manager.CurrentLayout=layout;
            var others=new List<string>();
            var refs=new List<ObjectId>();
            using(var tr=db.TransactionManager.StartTransaction())
            {
                foreach(DBDictionaryEntry pair in (DBDictionary)tr.GetObject(db.LayoutDictionaryId,OpenMode.ForRead))
                {
                    var l=(Layout)tr.GetObject(pair.Value,OpenMode.ForRead);
                    if(!l.ModelType && l.LayoutName!=layout)others.Add(l.LayoutName);
                }
                foreach(ObjectId id in (BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead))
                {
                    var b=(BlockTableRecord)tr.GetObject(id,OpenMode.ForRead);
                    if(b.IsFromExternalReference && !b.IsDependent)refs.Add(id);
                }
                tr.Commit();
            }
            foreach(string name in others)manager.DeleteLayout(name);
            foreach(var id in refs)db.DetachXref(id);
            int erased=0,kept=0;
            using(var tr=db.TransactionManager.StartTransaction())
            {
                var bt=(BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead);
                var ms=(BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace],OpenMode.ForRead);
                var l=(Layout)tr.GetObject(manager.GetLayoutId(layout),OpenMode.ForRead);
                var ps=(BlockTableRecord)tr.GetObject(l.BlockTableRecordId,OpenMode.ForRead);
                Viewport main=null,detail=null;
                bool notes=false,title=false,beverage=false;
                foreach(ObjectId id in ps.Cast<ObjectId>().ToArray())
                {
                    var e=(Entity)tr.GetObject(id,OpenMode.ForRead);
                    if(e is Viewport v && v.Number==1)continue;
                    var box=TryGetExtents(e);
                    if(!box.HasValue)continue;
                    var a=box.Value.MinPoint;
                    var b=box.Value.MaxPoint;
                    if(b.X<0||b.Y<0||a.X>42||a.Y>30||e.Layer.StartsWith("REV-",StringComparison.OrdinalIgnoreCase))
                    {
                        tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();
                        continue;
                    }
                    if(e is Viewport vp)
                    {
                        if(a.X<4 && a.Y>2 && b.X<25 && b.Y<21 && vp.Width>20 && Math.Abs(vp.CustomScale-1.0/64)<.00001)main=vp;
                        else if(a.X>25 && b.X<32 && b.Y<10 && Math.Abs(vp.CustomScale-1.0/24)<.00001)detail=vp;
                        else throw new InvalidOperationException("Unexpected branch viewport.");
                    }
                    if(e is MText m && m.Text.Contains("KEYED NOTES"))notes=true;
                    if(e is MText label && label.Text.Contains("BEVERAGE") && a.Y<4)beverage=true;
                    if(e is BlockReference br && br.Name=="TITLE" && a.Y<2.5)
                    {
                        foreach(ObjectId att in br.AttributeCollection)
                        {
                            var ar=(AttributeReference)tr.GetObject(att,OpenMode.ForRead);
                            if(ar.TextString.Trim()=="POWER AND SYSTEM PLAN")
                            {
                                ar.UpgradeOpen();
                                ar.TextString="POWER AND SYSTEMS PLAN";
                            }
                            if(ar.TextString.Contains("3/16"))title=true;
                        }
                    }
                }
                if(main==null||detail==null||!notes||!title||!beverage||Math.Abs(detail.TwistAngle)>.00001)
                    throw new InvalidOperationException("Expected Novi E2.1 layout, title and detail were not found.");
                var dx=detail.ViewTarget.X+detail.ViewCenter.X;
                var dy=detail.ViewTarget.Y+detail.ViewCenter.Y;
                double halfW=detail.Width/detail.CustomScale/2,halfH=detail.Height/detail.CustomScale/2;
                double cx=(bounds.MinX+bounds.MaxX)/2,cy=(bounds.MinY+bounds.MaxY)/2;
                double required=(bounds.MaxX-bounds.MinX)/64;
                if(required>28.0 || bounds.MaxY-bounds.MinY>main.Height*64-24)
                    throw new InvalidOperationException("Plan exceeds available 3/16 inch space.");
                bool shift=
                    (Math.Abs(cx-dx)<760+halfW && Math.Abs(cy-dy)<main.Height*32+halfH);
                if(shift){
                    detail.UpgradeOpen();detail.Locked=false;
                    detail.ViewCenter=new Point2d(detail.ViewCenter.X+5000,detail.ViewCenter.Y);
                    detail.Locked=true;
                }
                main.UpgradeOpen();
                main.Locked=false;
                // Fit the tenant with room for perimeter labels, anchored above title 1.
                if(required>22.0){
                    foreach(ObjectId id in ps.Cast<ObjectId>().ToArray()){
                        if(id.IsErased)continue;
                        var entity=(Entity)tr.GetObject(id,OpenMode.ForRead);
                        var ext=TryGetExtents(entity);
                        if(!ext.HasValue)continue;
                        var pt=ext.Value.MinPoint;
                        if(pt.X>=25 && pt.X<32 && pt.Y>1 && pt.Y<11)
                            ((Entity)tr.GetObject(id,OpenMode.ForWrite,false,true)).TransformBy(Matrix3d.Displacement(new Vector3d(0,18.5,0)));
                    }
                }
                double width=Math.Min(required>22?29:23.1,required+1);
                double left=Math.Min(Math.Max(1.86,main.CenterPoint.X+main.Width/2-width),main.CenterPoint.X-main.Width/2+.55);
                main.Width=width;
                main.CenterPoint=new Point3d(left+width/2,main.CenterPoint.Y,0);
                main.ViewTarget=new Point3d(cx,cy,0);
                main.ViewCenter=Point2d.Origin;
                main.CustomScale=1.0/64;
                main.Locked=true;
                foreach(ObjectId id in ms.Cast<ObjectId>().ToArray())
                {
                    var e=(Entity)tr.GetObject(id,OpenMode.ForRead);
                    var box=TryGetExtents(e);
                    if(box.HasValue && box.Value.MinPoint.X>=dx-halfW && box.Value.MaxPoint.X<=dx+halfW &&
                       box.Value.MinPoint.Y>=dy-halfH && box.Value.MaxPoint.Y<=dy+halfH &&
                       Regex.IsMatch(e.Layer,@"(?i)^(afi_furniture-owner-inf|EPV_WALL-MOUNTED|eed_electrical-details|abg_background)$"))
                    {
                        if(shift)((Entity)tr.GetObject(id,OpenMode.ForWrite,false,true)).TransformBy(Matrix3d.Displacement(new Vector3d(5000,0,0)));
                        kept++;
                    }
                    else {tr.GetObject(id,OpenMode.ForWrite,false,true).Erase();erased++;}
                }
                if(kept==0)throw new InvalidOperationException("Missing reusable beverage detail.");
                tr.Commit();
            }
            foreach(var file in new[]{plan,border})
            {
                var id=db.OverlayXref(file,Path.GetFileNameWithoutExtension(file));
                using(var tr=db.TransactionManager.StartTransaction())
                {
                    ((BlockTableRecord)tr.GetObject(id,OpenMode.ForWrite)).PathName=Path.Combine("Xrefs",Path.GetFileName(file));
                    var bt=(BlockTable)tr.GetObject(db.BlockTableId,OpenMode.ForRead);
                    var l=(Layout)tr.GetObject(manager.GetLayoutId(layout),OpenMode.ForRead);
                    var target=(BlockTableRecord)tr.GetObject(file==plan?bt[BlockTableRecord.ModelSpace]:l.BlockTableRecordId,OpenMode.ForWrite);
                    using(var br=new BlockReference(Point3d.Origin,id))
                    {
                        br.Layer="0";
                        target.AppendEntity(br);
                        tr.AddNewlyCreatedDBObject(br,true);
                    }
                    tr.Commit();
                }
            }
            int shaded=ShadeExisting(db,job.Setup);
            db.SaveAs(job.Output,DwgVersion.Current);
            return new {shaded,layout,erased,kept,scale=1.0/64,width=(bounds.MaxX-bounds.MinX)/64+1,center=new[]{(bounds.MinX+bounds.MaxX)/2,(bounds.MinY+bounds.MaxY)/2}};
        }

        private static object ApplySetupToSheet(Database db, CleanJob job)
        {
            var spec = job.Setup ?? throw new InvalidOperationException("Missing Setup payload.");
            if (string.IsNullOrWhiteSpace(job.Output))
                throw new InvalidOperationException("Setup apply requires an output path.");

            if(spec.ViewNumber=="shade-review"){
                if(File.Exists(job.Output))throw new IOException("Output exists");
                var shaded=ShadeExisting(db,spec);
                db.SaveAs(job.Output,DwgVersion.Current);
                return new {shaded};
            }
            if (spec.SchwabPowerOnly && spec.SheetNumber!=null) return BranchSheet(db,job);
            if (spec.SchwabPowerOnly) return SchwabPower(db,job);
            string primaryLayoutName = null;
            string appliedScaleLabel = null;
            double appliedCustomScale = 0.0;
            int attachedXrefs = 0;
            bool viewportCreated = false;
            bool sheetNoUpdated = false;
            bool sheetTitleUpdated = false;
            bool viewTitleUpdated = false;

            // 1. Rename primary Paper Space layout if requested, and apply named Page Setup
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var layoutDict = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                Layout primary = null;
                foreach (DBDictionaryEntry entry in layoutDict)
                {
                    var lay = tr.GetObject(entry.Value, OpenMode.ForRead) as Layout;
                    if (lay != null && !lay.ModelType)
                    {
                        if (primary == null || lay.TabOrder < primary.TabOrder)
                        {
                            primary = lay;
                        }
                    }
                }
                if (primary == null)
                    throw new InvalidOperationException("No Paper Space layout found in template sheet.");

                primaryLayoutName = primary.LayoutName;

                if (!string.IsNullOrWhiteSpace(spec.PageSetupName))
                {
                    var psDict = tr.GetObject(db.PlotSettingsDictionaryId, OpenMode.ForRead) as DBDictionary;
                    // Older templates omit ANSI D. Add it only to the working sheet.
                    if (!psDict.Contains(spec.PageSetupName) && spec.PageSetupName == "ACIES-22x34")
                    {
                        using (var setup = new PlotSettings(false))
                        {
                            setup.CopyFrom(primary);
                            setup.PlotSettingsName = spec.PageSetupName;
                            var validator = PlotSettingsValidator.Current;
                            validator.SetPlotConfigurationName(setup, "DWG To PDF.pc3", null);
                            validator.RefreshLists(setup);
                            var media = validator.GetCanonicalMediaNameList(setup).Cast<string>()
                                .Where(n => n.EndsWith("(22.00_x_34.00_Inches)", StringComparison.OrdinalIgnoreCase))
                                .OrderByDescending(n => n.IndexOf("full_bleed", StringComparison.OrdinalIgnoreCase) >= 0)
                                .FirstOrDefault();
                            if (media == null) throw new InvalidOperationException("PDF driver lacks ANSI D media.");
                            validator.SetCanonicalMediaName(setup, media);
                            validator.SetPlotPaperUnits(setup, PlotPaperUnit.Inches);
                            validator.SetPlotRotation(setup, PlotRotation.Degrees090);
                            validator.SetPlotType(setup, Autodesk.AutoCAD.DatabaseServices.PlotType.Layout);
                            validator.SetUseStandardScale(setup, true);
                            validator.SetStdScaleType(setup, StdScaleType.StdScale1To1);
                            validator.SetPlotOrigin(setup, Point2d.Origin);
                            setup.AddToPlotSettingsDictionary(db);
                            tr.AddNewlyCreatedDBObject(setup, true);
                        }
                    }
                    if (!psDict.Contains(spec.PageSetupName))
                        throw new InvalidOperationException("Template is missing page setup " + spec.PageSetupName);
                    var namedPs = (PlotSettings)tr.GetObject(psDict.GetAt(spec.PageSetupName), OpenMode.ForRead);
                    primary.UpgradeOpen();
                    primary.CopyFrom(namedPs);
                }

                tr.Commit();
            }

            if (!string.IsNullOrWhiteSpace(spec.TargetLayoutName) &&
                !string.Equals(primaryLayoutName, spec.TargetLayoutName, StringComparison.OrdinalIgnoreCase))
            {
                LayoutManager.Current.RenameLayout(primaryLayoutName, spec.TargetLayoutName);
                primaryLayoutName = spec.TargetLayoutName;
            }

            // 2. Attach mapped Arch Xrefs into Model Space as Overlay
            if (spec.Xrefs != null && spec.Xrefs.Count > 0)
            {
                foreach (var xref in spec.Xrefs)
                {
                    if (string.IsNullOrWhiteSpace(xref.Path)) continue;
                    string xrefName = string.IsNullOrWhiteSpace(xref.Name)
                        ? Path.GetFileNameWithoutExtension(xref.Path)
                        : xref.Name;
                    string targetLayer = string.IsNullOrWhiteSpace(xref.Layer) ? "E-XREF-ARCH" : xref.Layer;

                    // Commas and other invalid symbol characters are legal in DWG filenames.
                    xrefName=Regex.Replace(xrefName,@"[<>/\\:"";?*|,=]", "_");
                    var full=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(job.Output),xref.Path));
                    ObjectId xrefBtrId = db.OverlayXref(full, xrefName);
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        ((BlockTableRecord)tr.GetObject(xrefBtrId,OpenMode.ForWrite)).PathName=xref.Path;
                        EnsureLayerExists(db, tr, targetLayer, 8);
                        var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                        var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
                        // Keep the template's model-space symbol library available but
                        // outside the new viewport. Do not move the architect's coordinates.
                        var existing=ms.Cast<ObjectId>().ToArray();
                        if (attachedXrefs==0 && existing.Length>0)
                        {
                            var markers=existing.Select(key=>tr.GetObject(key,OpenMode.ForRead))
                                .Select(e=>e is MText m?m.Text:e is DBText t?t.TextString:"")
                                .Count(t=>Regex.IsMatch(t ?? "",@"(?i)\d+/\d+""\s*scale"));
                            if (markers>=2)
                            {
                                var bounds=ComputeRawExtents(tr,ms);
                                var ev=spec.ExactViewport;
                                var left=ev!=null ? ev.ViewTargetX+ev.ViewCenterX-ev.Width/(2*ev.CustomScale)
                                    : spec.RegionExtents?.MinX;
                                var extra = spec.SecondViewport;
                                if (extra != null && left.HasValue && extra.CustomScale > 0)
                                    left = Math.Min(left.Value,extra.ViewTargetX+extra.ViewCenterX-extra.Width/(2*extra.CustomScale));
                                if (bounds!=null && left.HasValue && bounds.MaxX>left.Value-120)
                                {
                                    var delta=Matrix3d.Displacement(new Vector3d(left.Value-240-bounds.MaxX,0,0));
                                    foreach (var key in existing)
                                        ((Entity)tr.GetObject(key,OpenMode.ForWrite,false,true)).TransformBy(delta);
                                }
                            }
                        }
                        using (var br = new BlockReference(Point3d.Origin, xrefBtrId))
                        {
                            br.Layer = targetLayer;
                            br.ScaleFactors = new Scale3d(1.0);
                            br.Rotation = 0.0;
                            ms.AppendEntity(br);
                            tr.AddNewlyCreatedDBObject(br, true);
                        }
                        tr.Commit();
                    }
                    attachedXrefs++;
                }
            }

            // 3. Create Viewport via shared ViewportCreationHelper (exact Arch mirror OR left-aligned auto-fit VPFROMREG)
            double vpLeft = 0.0;
            double vpRight = 0.0;
            double vpBottom = 0.0;
            double sheetW = spec.SheetWidth > 10.0 ? spec.SheetWidth : 42.0;
            double sheetH = spec.SheetHeight > 10.0 ? spec.SheetHeight : 30.0;
            double stripLeft = spec.TitleStripLeftX > 10.0 ? spec.TitleStripLeftX : (sheetW - 4.0);
            if (spec.TitleStripLeftX <= 10 && spec.SheetNumberAnchor != null &&
                spec.SheetNumberAnchor.X > sheetW - 8 && spec.SheetNumberAnchor.X < sheetW - 2)
                stripLeft = spec.SheetNumberAnchor.X - .16;
            string vpLayer = string.IsNullOrWhiteSpace(spec.ViewportLayer) ? "E-VPORT" : spec.ViewportLayer;

            var second = spec.SecondViewport;
            if (second != null)
            {
                var first = spec.ExactViewport;
                bool Fits(SetupViewportSpec v, double left, double right) =>
                    v != null && v.Width > .5 && v.Height > .5 && v.CustomScale > 0 &&
                    v.CenterX - v.Width/2 >= left && v.CenterX + v.Width/2 <= right &&
                    v.CenterY - v.Height/2 >= 1.25 && v.CenterY + v.Height/2 <= sheetH-.55;
                bool columns = spec.ColumnBreak > 0;
                if (spec.PlanDivider > stripLeft-5.5 ||
                    !Fits(first, .78, columns ? spec.ColumnBreak : spec.PlanDivider) ||
                    !Fits(second, columns ? spec.ColumnBreak : .78, spec.PlanDivider) ||
                    (!columns && second.CenterY-second.Height/2 < first.CenterY+first.Height/2+.9))
                    throw new InvalidOperationException("Power viewport pair does not clear the sheet margins or title bars.");
            }
            if (spec.ExactViewport != null && spec.ExactViewport.Width > 0.5 && spec.ExactViewport.Height > 0.5 && spec.ExactViewport.CustomScale > 0.0)
            {
                var ev = spec.ExactViewport;
                ViewportCreationHelper.CreateViewportExact(
                    db,
                    primaryLayoutName,
                    new Point3d(ev.CenterX, ev.CenterY, 0.0),
                    ev.Width,
                    ev.Height,
                    new Point3d(ev.ViewTargetX, ev.ViewTargetY, 0.0),
                    new Point2d(ev.ViewCenterX, ev.ViewCenterY),
                    ev.ViewHeight,
                    ev.CustomScale,
                    ev.TwistAngle,
                    vpLayer
                );
                if (second != null)
                {
                    ViewportCreationHelper.CreateViewportExact(db, primaryLayoutName,
                        new Point3d(second.CenterX, second.CenterY, 0), second.Width, second.Height,
                        new Point3d(second.ViewTargetX, second.ViewTargetY, 0),
                        new Point2d(second.ViewCenterX, second.ViewCenterY),
                        second.ViewHeight, second.CustomScale, second.TwistAngle, vpLayer);
                }
                vpLeft = ev.CenterX - ev.Width / 2.0;
                vpRight = ev.CenterX + ev.Width / 2.0;
                vpBottom = ev.CenterY - ev.Height / 2.0;
                appliedCustomScale = ev.CustomScale;
                appliedScaleLabel = ViewportCreationHelper.FormatScaleLabel(ev.CustomScale, compact: true);
                viewportCreated = true;
            }
            else if (spec.RegionExtents != null)
            {
                double rw = spec.RegionExtents.MaxX - spec.RegionExtents.MinX;
                double rh = spec.RegionExtents.MaxY - spec.RegionExtents.MinY;
                if (rw > 1.0 && rh > 1.0)
                {
                    double leftMargin = 1.25;
                    double bottomMargin = 2.0;
                    double topMargin = 1.25;
                    double notesReserve = 6.5;
                    double usableWWithNotes = Math.Max(12.0, stripLeft - leftMargin - notesReserve);
                    double usableWFull = Math.Max(12.0, stripLeft - leftMargin - 0.75);
                    double usableH = Math.Max(10.0, sheetH - bottomMargin - topMargin);
                    double maxW = spec.MaxViewportWidth > 4.0 ? Math.Min(spec.MaxViewportWidth, usableWFull) : usableWWithNotes;
                    double maxH = spec.MaxViewportHeight > 4.0 ? Math.Min(spec.MaxViewportHeight, usableH) : usableH;

                    var options = ViewportCreationHelper.CreateStandardScaleOptions();
                    var resolved = ViewportCreationHelper.ResolveScaleOption(
                        ViewportScaleOption.AutoFit(),
                        options,
                        rw,
                        rh,
                        maxW,
                        maxH
                    );
                    if (resolved == null && maxW < usableWFull)
                    {
                        resolved = ViewportCreationHelper.ResolveScaleOption(
                            ViewportScaleOption.AutoFit(),
                            options,
                            rw,
                            rh,
                            usableWFull,
                            maxH
                        );
                    }
                    if (resolved != null)
                    {
                        double vpW = rw * resolved.CustomScale;
                        double vpH = rh * resolved.CustomScale;
                        // Default layout: viewport anchored on the LEFT, leaving the RIGHT column open for Notes
                        double centerY = bottomMargin + usableH / 2.0;
                        var topRight = new Point3d(
                            leftMargin + vpW,
                            centerY + vpH / 2.0,
                            0.0
                        );
                        ViewportCreationHelper.CreateViewportFromRegion(
                            db,
                            primaryLayoutName,
                            topRight,
                            new Extents3d(
                                new Point3d(spec.RegionExtents.MinX, spec.RegionExtents.MinY, 0.0),
                                new Point3d(spec.RegionExtents.MaxX, spec.RegionExtents.MaxY, 0.0)
                            ),
                            resolved.CustomScale,
                            vpLayer,
                            0.0
                        );
                        vpLeft = leftMargin;
                        vpRight = leftMargin + vpW;
                        vpBottom = topRight.Y - vpH;
                        appliedCustomScale = resolved.CustomScale;
                        appliedScaleLabel = ViewportCreationHelper.FormatScaleLabel(resolved.CustomScale, compact: true);
                        viewportCreated = true;
                    }
                }
            }

            // 4. Update & align Sheet Number (E-TTLB-NO), Sheet Title (E-TTLB-TITLE), and View Title Bars (Anno-Title-R)
            string sheetNoLayer = string.IsNullOrWhiteSpace(spec.SheetNumberLayer) ? "E-TTLB-NO" : spec.SheetNumberLayer;
            string sheetTitleLayer = string.IsNullOrWhiteSpace(spec.SheetTitleLayer) ? "E-TTLB-TITLE" : spec.SheetTitleLayer;
            string viewTitleBlock = string.IsNullOrWhiteSpace(spec.ViewTitleBlockName) ? "Anno-Title-R" : spec.ViewTitleBlockName;

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var layoutDict = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                var lay = (Layout)tr.GetObject(layoutDict.GetAt(primaryLayoutName), OpenMode.ForRead);
                var ps = (BlockTableRecord)tr.GetObject(lay.BlockTableRecordId, OpenMode.ForWrite);

                // The 42-inch power template parks sample notes to the right of the paper.
                // Keep the library together when a wider page would expose its first column.
                if (sheetW > 42 && ps.Cast<ObjectId>().Any(id =>
                    tr.GetObject(id, OpenMode.ForRead) is DBText t &&
                    t.Layer == "G-ANNO-TTLB" && t.TextString.Trim() == "KEYED NOTES" &&
                    t.Position.X > 42 && t.Position.X < sheetW && t.Position.Y > 0))
                {
                    var shift = Matrix3d.Displacement(new Vector3d(sheetW - 42, 0, 0));
                    foreach (ObjectId id in ps)
                    {
                        var e = tr.GetObject(id, OpenMode.ForRead) as Entity;
                        if (e == null || e is Viewport || e.Layer == sheetNoLayer || e.Layer == sheetTitleLayer)
                            continue;
                        var box = TryGetExtents(e);
                        if (!box.HasValue || box.Value.MinPoint.X < 42) continue;
                        tr.GetObject(id, OpenMode.ForWrite, false, true);
                        e.TransformBy(shift);
                    }
                }

                var placed = CopyBorderText(db,tr,ps,spec,sheetNoLayer,sheetTitleLayer);
                if (!string.IsNullOrEmpty(spec.FieldSource) && placed.Count == 0)
                    throw new InvalidOperationException("The saved titleblock no longer contains the selected lettering.");
                sheetNoUpdated = placed.ContainsKey(sheetNoLayer);
                sheetTitleUpdated = placed.ContainsKey(sheetTitleLayer);
                BlockReference notesTitleBar = null;
                BlockReference planTitleBar = null;

                foreach (ObjectId id in ps)
                {
                    var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                    if (ent == null) continue;

                    if ((ent is DBText || ent is MText) && placed.TryGetValue(ent.Layer,out ObjectId replacement))
                    {
                        if (id != replacement) { ent.UpgradeOpen(); ent.Erase(); }
                        continue;
                    }
                    if (string.Equals(ent.Layer, sheetNoLayer, StringComparison.OrdinalIgnoreCase) &&
                        (ent is MText || ent is DBText))
                    {
                        ent.UpgradeOpen();
                        UpdateTextEntity(ent, spec.SheetNumber, spec.SheetNumberAnchor, true);
                        sheetNoUpdated = true;
                    }
                    else if (string.Equals(ent.Layer, sheetTitleLayer, StringComparison.OrdinalIgnoreCase) &&
                             (ent is MText || ent is DBText))
                    {
                        ent.UpgradeOpen();
                        UpdateTextEntity(ent, spec.SheetTitle, spec.SheetTitleAnchor);
                        sheetTitleUpdated = true;
                    }
                    else if (ent is BlockReference br &&
                             string.Equals(br.Name, viewTitleBlock, StringComparison.OrdinalIgnoreCase))
                    {
                        bool isNotesBar = false;
                        foreach (ObjectId attId in br.AttributeCollection)
                        {
                            var att = tr.GetObject(attId, OpenMode.ForRead) as AttributeReference;
                            if (att != null &&
                                string.Equals(att.Tag, "DETAILTITLE", StringComparison.OrdinalIgnoreCase) &&
                                string.Equals(att.TextString?.Trim(), "NOTES", StringComparison.OrdinalIgnoreCase))
                            {
                                isNotesBar = true;
                                break;
                            }
                        }
                        if (isNotesBar && notesTitleBar == null) notesTitleBar = br;
                        else if (!isNotesBar && planTitleBar == null) planTitleBar = br;
                    }
                }

                // Place Notes section (#1) in the right-hand column when there is room (>= 5.5" right of viewport)
                double rightColumnSpace = stripLeft - vpRight;
                bool placeNotesSection = viewportCreated && notesTitleBar != null && rightColumnSpace >= 5.5;
                double baselineY = viewportCreated ? Math.Max(0.85, vpBottom - 0.65) : 1.5;

                bool rightBars = viewportCreated && planTitleBar != null &&
                    viewTitleBlock.EndsWith("-R", StringComparison.OrdinalIgnoreCase);
                double divider = placeNotesSection ? Math.Min(stripLeft - 5.5, Math.Max(vpRight + .1, stripLeft - 7.6)) : stripLeft;
                double notesBase = .55;
                double ruleLeft = sheetW>=36 ? 1.55 : .78;
                BlockReference secondBar = null;
                double secondBase = 0;
                if (second != null)
                {
                    if (!rightBars || notesTitleBar == null)
                        throw new InvalidOperationException("Two plan views require the template plan and notes bars.");
                    divider = spec.PlanDivider;
                    secondBase = spec.ColumnBreak > 0 ? notesBase : second.CenterY-second.Height/2-.75;
                    var mapping = new IdMapping();
                    db.DeepCloneObjects(new ObjectIdCollection(new[] {planTitleBar.ObjectId}), ps.ObjectId, mapping, false);
                    secondBar = (BlockReference)tr.GetObject(mapping[planTitleBar.ObjectId].Value, OpenMode.ForWrite);
                    foreach (ObjectId id in secondBar.AttributeCollection)
                    {
                        var att = (AttributeReference)tr.GetObject(id, OpenMode.ForWrite);
                        switch (att.Tag.ToUpperInvariant())
                        {
                            case "NO": att.TextString = "3"; break;
                            case "SCALE2": att.TextString = ViewportCreationHelper.FormatScaleLabel(second.CustomScale, compact:true); break;
                            case "DETAILTITLE": att.TextString = spec.SecondViewTitle; break;
                        }
                    }
                    secondBar.TransformBy(Matrix3d.Displacement(new Point3d(divider,secondBase,0)-secondBar.Position));
                }
                if (rightBars)
                {
                    // Anno-Title-R inserts at the lower RIGHT corner. XTITLE lines
                    // are separate geometry, not part of the attribute block.
                    // Use one continuous row when there is no usable space below the plan.
                    baselineY = !placeNotesSection && vpBottom > 3.5 ? vpBottom - .7 : notesBase;
                    EnsureLayerExists(db, tr, "XTITLE", 8);
                    void Rule(double x1, double y1, double x2, double y2)
                    {
                        using (var line = new Line(new Point3d(x1,y1,0), new Point3d(x2,y2,0)))
                        {
                            line.Layer = "XTITLE";
                            ps.AppendEntity(line);
                            tr.AddNewlyCreatedDBObject(line, true);
                        }
                    }
                    if (second != null)
                    {
                        if (spec.ColumnBreak > 0)
                            Rule(spec.ColumnBreak, notesBase, spec.ColumnBreak, sheetH-.55);
                        else
                        {
                            Rule(ruleLeft, secondBase, divider, secondBase);
                            Rule(ruleLeft, secondBase+.5, divider, secondBase+.5);
                        }
                    }
                    Rule(ruleLeft, baselineY, divider, baselineY);
                    Rule(ruleLeft, baselineY + .5, divider, baselineY + .5);
                    Rule(stripLeft, notesBase, stripLeft, sheetH - .55);
                    if (placeNotesSection)
                    {
                        Rule(divider, baselineY, divider, sheetH - .55);
                        double start = baselineY == notesBase ? divider : ruleLeft;
                        Rule(start, notesBase, stripLeft, notesBase);
                        Rule(start, notesBase + .5, stripLeft, notesBase + .5);
                    }
                }

                bool notesBelow = rightBars && !placeNotesSection && notesTitleBar!=null && baselineY>notesBase+.7;
                if (notesBelow)
                {
                    {
                        foreach(double y in new[]{notesBase,notesBase+.5})
                        {
                            var line=new Line(new Point3d(ruleLeft,y,0),new Point3d(stripLeft,y,0));
                            line.Layer="XTITLE";
                            ps.AppendEntity(line);
                            tr.AddNewlyCreatedDBObject(line,true);
                        }

                    }
                }
                if (viewportCreated && notesTitleBar!=null && !placeNotesSection && !notesBelow)
                {
                    notesTitleBar.UpgradeOpen();
                    notesTitleBar.Erase();
                    notesTitleBar = null;
                }
                bool clampNoViewportBars = !viewportCreated && planTitleBar != null &&
                    viewTitleBlock.EndsWith("-R", StringComparison.OrdinalIgnoreCase) &&
                    (planTitleBar.Position.X > stripLeft + 0.05 || (notesTitleBar != null && notesTitleBar.Position.X > stripLeft + 0.05));
                if (clampNoViewportBars)
                {
                    double noVpDivider = notesTitleBar != null ? Math.Max(ruleLeft + 6.5, stripLeft - 7.6) : stripLeft;
                    EnsureLayerExists(db, tr, "XTITLE", 8);
                    void NoVpRule(double x1, double y1, double x2, double y2)
                    {
                        using (var line = new Line(new Point3d(x1, y1, 0), new Point3d(x2, y2, 0)))
                        {
                            line.Layer = "XTITLE";
                            ps.AppendEntity(line);
                            tr.AddNewlyCreatedDBObject(line, true);
                        }
                    }
                    NoVpRule(ruleLeft, notesBase, stripLeft, notesBase);
                    NoVpRule(ruleLeft, notesBase + .5, stripLeft, notesBase + .5);
                    if (notesTitleBar != null)
                    {
                        notesTitleBar.UpgradeOpen();
                        var nd = new Point3d(stripLeft, notesBase, 0.0) - notesTitleBar.Position;
                        if (nd.Length > 1e-4) notesTitleBar.TransformBy(Matrix3d.Displacement(nd));
                    }
                    divider = noVpDivider;
                    baselineY = notesBase;
                }
                if (placeNotesSection || notesBelow)
                {
                    notesTitleBar.UpgradeOpen();
                    foreach (ObjectId attId in notesTitleBar.AttributeCollection)
                    {
                        var att = tr.GetObject(attId, OpenMode.ForWrite) as AttributeReference;
                        if (att == null) continue;
                        if (string.Equals(att.Tag, "NO", StringComparison.OrdinalIgnoreCase)) att.TextString = "1";
                        else if (string.Equals(att.Tag, "SCALE2", StringComparison.OrdinalIgnoreCase)) att.TextString = "NTS";
                    }
                    double notesPosX = rightBars ? stripLeft : Math.Max(vpRight + 5.5, stripLeft - 0.75);
                    var notesDelta = new Point3d(notesPosX, rightBars ? notesBase : baselineY, 0.0) - notesTitleBar.Position;
                    if (notesDelta.Length > 1e-4)
                    {
                        notesTitleBar.TransformBy(Matrix3d.Displacement(notesDelta));
                    }
                }

                if (planTitleBar != null)
                {
                    planTitleBar.UpgradeOpen();
                    string planSectionNo = !string.IsNullOrWhiteSpace(spec.ViewNumber)
                        ? spec.ViewNumber
                        : (placeNotesSection || notesBelow ? "2" : "1");
                    foreach (ObjectId attId in planTitleBar.AttributeCollection)
                    {
                        var att = tr.GetObject(attId, OpenMode.ForWrite) as AttributeReference;
                        if (att == null) continue;
                        if (string.Equals(att.Tag, "SCALE2", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(appliedScaleLabel))
                        {
                            att.TextString = appliedScaleLabel;
                        }
                        else if (string.Equals(att.Tag, "DETAILTITLE", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(spec.ViewTitle))
                        {
                            att.TextString = spec.ViewTitle;
                        }
                        else if (string.Equals(att.Tag, "NO", StringComparison.OrdinalIgnoreCase))
                        {
                            att.TextString = planSectionNo;
                        }
                    }

                    Point3d? targetPos = null;
                    if (rightBars || clampNoViewportBars) targetPos = new Point3d(spec.ColumnBreak > 0 ? spec.ColumnBreak : divider, baselineY, 0);
                    else if (spec.ViewTitlePosition != null)
                    {
                        targetPos = new Point3d(spec.ViewTitlePosition.X, spec.ViewTitlePosition.Y, 0.0);
                    }
                    else if (viewportCreated)
                    {
                        double offsetX = viewTitleBlock.EndsWith("-R", StringComparison.OrdinalIgnoreCase) ? 6.5 : 0.5;
                        targetPos = new Point3d(vpLeft + offsetX, baselineY, 0.0);
                    }

                    if (targetPos.HasValue)
                    {
                        var delta = targetPos.Value - planTitleBar.Position;
                        if (delta.Length > 1e-4)
                        {
                            planTitleBar.TransformBy(Matrix3d.Displacement(delta));
                        }
                    }

                    viewTitleUpdated = true;
                }

                var placedBars = new List<object>();
                foreach (var bar in new[] { notesTitleBar, planTitleBar, secondBar })
                {
                    if (bar == null || bar.IsErased) continue;
                    string bNo = "", bTitle = "", bScale = "";
                    foreach (ObjectId attId in bar.AttributeCollection)
                    {
                        var att = tr.GetObject(attId, OpenMode.ForRead) as AttributeReference;
                        if (att == null) continue;
                        if (string.Equals(att.Tag, "NO", StringComparison.OrdinalIgnoreCase)) bNo = att.TextString?.Trim() ?? "";
                        else if (string.Equals(att.Tag, "DETAILTITLE", StringComparison.OrdinalIgnoreCase)) bTitle = att.TextString?.Trim() ?? "";
                        else if (string.Equals(att.Tag, "SCALE2", StringComparison.OrdinalIgnoreCase)) bScale = att.TextString?.Trim() ?? "";
                    }
                    placedBars.Add(new
                    {
                        no = bNo,
                        title = bTitle,
                        scale = bScale,
                        x = Math.Round(bar.Position.X, 4),
                        y = Math.Round(bar.Position.Y, 4)
                    });
                }

                tr.Commit();

                db.SaveAs(job.Output, DwgVersion.Current);
                return new
                {
                    layout = primaryLayoutName,
                    attachedXrefs,
                    viewportCreated,
                    viewportCount = second != null ? 2 : viewportCreated ? 1 : 0,
                    scaleLabel = appliedScaleLabel,
                    customScale = appliedCustomScale,
                    sheetNoUpdated,
                    sheetTitleUpdated,
                    viewTitleUpdated,
                    viewTitleBars = placedBars
                };
            }
        }

        private static void UpdateTextEntity(Entity ent, string newText, SetupAnchorSpec anchor, bool number = false)
        {
            if (ent is MText mt)
            {
                if (!string.IsNullOrWhiteSpace(newText))
                {
                    mt.Contents = number && Regex.IsMatch(newText, @"^[A-Za-z0-9.-]+$")
                        ? @"{\fArial Black|b0|i0|c0|p34;" + newText + "}" : newText;
                }
                if (anchor != null)
                {
                    if (anchor.BoxWidth > 0.5)
                    {
                        mt.Attachment = AttachmentPoint.MiddleCenter;
                        mt.Width = anchor.BoxWidth;
                    }
                    mt.Rotation = anchor.Rotation;
                    mt.Location = new Point3d(anchor.X, anchor.Y, 0.0);
                    if (anchor.Height > 0.02) mt.TextHeight = anchor.Height;
                }
            }
            else if (ent is DBText dt)
            {
                if (!string.IsNullOrWhiteSpace(newText))
                {
                    dt.TextString = newText;
                }
                if (anchor != null)
                {
                    dt.Rotation = anchor.Rotation;
                    dt.Position = new Point3d(anchor.X, anchor.Y, 0.0);
                    if (anchor.Height > 0.02) dt.Height = anchor.Height;
                }
            }
        }

        private static void DetectTitleblockCellAnchors(
            Transaction tr,
            BlockTableRecord ms,
            double totalWidth,
            double totalHeight,
            out object sheetNoAnchor,
            out object sheetTitleAnchor,
            out double detectedStripLeft
        )
        {
            sheetNoAnchor = null;
            sheetTitleAnchor = null;
            detectedStripLeft = 0.0;
            if (totalWidth < 18.0 || totalHeight < 12.0) return;

            // Collect vertical & horizontal segment coordinates and text labels in the right-hand title strip
            double stripSearchLeft = Math.Max(0.0, totalWidth - 6.5);
            var vertXs = new List<double>();
            var horizYs = new List<double>();
            var labels = new List<(string Text, double X, double Y)>();

            Action<BlockTableRecord, Matrix3d, int> walk = null;
            walk = (btr, xform, depth) =>
            {
                if (depth > 4) return;
                foreach (ObjectId id in btr)
                {
                    var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                    if (ent == null || !ent.Visible) continue;
                    if (ent is Line ln)
                    {
                        var p1 = ln.StartPoint.TransformBy(xform);
                        var p2 = ln.EndPoint.TransformBy(xform);
                        if (Math.Abs(p1.X - p2.X) < 0.05 && Math.Abs(p1.Y - p2.Y) >= 2.0 && p1.X >= stripSearchLeft)
                            vertXs.Add(p1.X);
                        else if (Math.Abs(p1.Y - p2.Y) < 0.05 && Math.Abs(p1.X - p2.X) >= 1.5 && Math.Min(p1.X, p2.X) >= stripSearchLeft - 0.5)
                            horizYs.Add(p1.Y);
                    }
                    else if (ent is Polyline pl)
                    {
                        for (int i = 0; i < pl.NumberOfVertices; i++)
                        {
                            int next = (i + 1) % pl.NumberOfVertices;
                            if (!pl.Closed && next == 0) break;
                            var p1 = pl.GetPoint3dAt(i).TransformBy(xform);
                            var p2 = pl.GetPoint3dAt(next).TransformBy(xform);
                            if (Math.Abs(p1.X - p2.X) < 0.05 && Math.Abs(p1.Y - p2.Y) >= 1.0 && p1.X >= stripSearchLeft)
                                vertXs.Add(p1.X);
                            else if (Math.Abs(p1.Y - p2.Y) < 0.05 && Math.Abs(p1.X - p2.X) >= 1.5 && Math.Min(p1.X, p2.X) >= stripSearchLeft - 0.5)
                                horizYs.Add(p1.Y);
                        }
                    }
                    else if (ent is Polyline2d pl2d)
                    {
                        var pts = new List<Point3d>();
                        foreach (ObjectId vid in pl2d)
                        {
                            var v = tr.GetObject(vid, OpenMode.ForRead) as Vertex2d;
                            if (v != null) pts.Add(v.Position.TransformBy(xform));
                        }
                        for (int i = 0; i < pts.Count; i++)
                        {
                            int next = (i + 1) % pts.Count;
                            if (!pl2d.Closed && next == 0) break;
                            var p1 = pts[i];
                            var p2 = pts[next];
                            if (Math.Abs(p1.X - p2.X) < 0.05 && Math.Abs(p1.Y - p2.Y) >= 1.0 && p1.X >= stripSearchLeft)
                                vertXs.Add(p1.X);
                            else if (Math.Abs(p1.Y - p2.Y) < 0.05 && Math.Abs(p1.X - p2.X) >= 1.5 && Math.Min(p1.X, p2.X) >= stripSearchLeft - 0.5)
                                horizYs.Add(p1.Y);
                        }
                    }
                    else if (ent is DBText dt && !string.IsNullOrWhiteSpace(dt.TextString))
                    {
                        var p = dt.Position.TransformBy(xform);
                        if (p.X >= stripSearchLeft) labels.Add((CleanText(dt.TextString), p.X, p.Y));
                    }
                    else if (ent is MText mt && !string.IsNullOrWhiteSpace(mt.Text))
                    {
                        var p = mt.Location.TransformBy(xform);
                        if (p.X >= stripSearchLeft) labels.Add((CleanText(mt.Text), p.X, p.Y));
                    }
                    else if (ent is BlockReference br)
                    {
                        var childBtr = tr.GetObject(br.BlockTableRecord, OpenMode.ForRead) as BlockTableRecord;
                        if (childBtr != null && !childBtr.IsFromExternalReference)
                        {
                            walk(childBtr, xform * br.BlockTransform, depth + 1);
                        }
                    }
                }
            };

            walk(ms, Matrix3d.Identity, 0);

            // Locate SHEET / SHEET NO label near bottom of title strip first (works even if border uses non-standard geometry)
            var sheetLabel = labels
                .Where(l => l.X >= stripSearchLeft && l.Y >= 0.2 && l.Y <= 6.0 &&
                            (l.Text.IndexOf("SHEET", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             l.Text.IndexOf("DWG NO", StringComparison.OrdinalIgnoreCase) >= 0))
                .OrderBy(l => l.Y)
                .FirstOrDefault();

            vertXs.Sort();
            var uniqueXs = new List<double>();
            foreach (double x in vertXs)
            {
                if (uniqueXs.Count == 0 || x - uniqueXs[uniqueXs.Count - 1] > 0.25)
                    uniqueXs.Add(x);
            }

            double stripRight = uniqueXs.Count >= 2 ? uniqueXs[uniqueXs.Count - 1] : (totalWidth - 0.5);
            double stripLeft = uniqueXs.Count >= 2
                ? uniqueXs.Where(x => stripRight - x >= 1.6 && stripRight - x <= 5.5).OrderByDescending(x => x).FirstOrDefault()
                : 0.0;

            if (stripLeft <= 0.0)
            {
                if (string.IsNullOrEmpty(sheetLabel.Text)) return;
                // Fallback: infer right-hand strip symmetrically around the SHEET label
                double halfW = Math.Max(1.0, Math.Min(2.2, stripRight - sheetLabel.X));
                stripLeft = stripRight - halfW * 2.0;
            }

            double stripWidth = stripRight - stripLeft;
            detectedStripLeft = stripLeft;
            double stripCenterX = (stripLeft + stripRight) / 2.0;
            double boxWidth = Math.Max(1.4, stripWidth - 0.35);

            // Some unruled title strips end with a file/scale/drafter stack.
            // Keep both sheet fields inside the open space below that stack.
            var drafter=labels.Where(l=>l.Y>2.7 && l.Y<5 && Regex.IsMatch(l.Text,@"(?i)^DRAWN BY\s*:?$")).ToList();
            if (drafter.Count==1 && string.IsNullOrEmpty(sheetLabel.Text))
            {
                var row=drafter[0];
                bool Above(string pattern) => labels.Any(l=>Math.Abs(l.X-row.X)<.3 &&
                    l.Y>row.Y && l.Y<row.Y+1.6 && Regex.IsMatch(l.Text,pattern));
                if (Above(@"(?i)^FILE (NUMBER|NO\.?)\s*:?$") && Above(@"(?i)^SCALE\s*:?$") &&
                    !labels.Any(l=>l.X>=row.X-.1 && l.Y>0 && l.Y<row.Y-.3) &&
                    !horizYs.Any(y=>y>.55 && y<row.Y-.2))
                {
                    var left=vertXs.Where(x=>x<=row.X && x>row.X-.65).DefaultIfEmpty(row.X-.25).Max();
                    detectedStripLeft=left;
                    double cx=(left+totalWidth-.15)*.5;
                    double span=Math.Max(1.5,totalWidth-left-.45);
                    sheetNoAnchor=new {x=cx,y=row.Y*.34,height=.35,rotation=0.0,boxWidth=span};
                    sheetTitleAnchor=new {x=cx,y=row.Y*.70,height=.18,rotation=0.0,boxWidth=span};
                    return;
                }
            }

            // Cluster horizontal divider Y coordinates inside the lower 14" of the title strip
            horizYs.Sort();
            var uniqueYs = new List<double>();
            foreach (double y in horizYs.Where(y => y >= 0.0 && y <= 14.0))
            {
                if (uniqueYs.Count == 0 || y - uniqueYs[uniqueYs.Count - 1] > 0.25)
                    uniqueYs.Add(y);
            }

            double sheetBoxBottom = uniqueYs.Count > 0 ? uniqueYs[0] : 0.5;
            double sheetBoxTop = uniqueYs.FirstOrDefault(y => y > sheetBoxBottom + 0.9);
            if (sheetBoxTop <= 0.0) sheetBoxTop = sheetBoxBottom + 2.0;
            double sheetNoY = !string.IsNullOrEmpty(sheetLabel.Text)
                ? (sheetBoxBottom + Math.Min(sheetBoxTop, sheetLabel.Y)) / 2.0
                : (sheetBoxBottom + sheetBoxTop) / 2.0;
            double sheetNoHeight = Math.Round(Math.Min(0.32, Math.Max(0.18, boxWidth / 6.5)), 3);

            sheetNoAnchor = new
            {
                x = Math.Round(stripCenterX, 4),
                y = Math.Round(sheetNoY, 4),
                height = sheetNoHeight,
                rotation = 0.0,
                boxWidth = Math.Round(boxWidth, 3)
            };

            // Locate SHEET TITLE box: first tall cell (>= 2.0" tall) above the SHEET / JOB NO boxes
            double titleY = sheetBoxTop + 3.2;
            for (int i = 0; i + 1 < uniqueYs.Count; i++)
            {
                double y0 = uniqueYs[i];
                double y1 = uniqueYs[i + 1];
                if (y0 >= sheetBoxTop - 0.1 && (y1 - y0) >= 2.0 && y1 <= 12.5)
                {
                    titleY = (y0 + y1) / 2.0;
                    break;
                }
            }
            double titleHeight = Math.Round(Math.Min(0.18, Math.Max(0.13, boxWidth / 12.0)), 3);

            sheetTitleAnchor = new
            {
                x = Math.Round(stripCenterX, 4),
                y = Math.Round(titleY, 4),
                height = titleHeight,
                rotation = 0.0,
                boxWidth = Math.Round(boxWidth, 3)
            };
        }

        private static void UnlockAllLayers(Database db, Transaction tr)
        {
            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            foreach (ObjectId lid in lt)
            {
                var ltr = tr.GetObject(lid, OpenMode.ForWrite) as LayerTableRecord;
                if (ltr == null) continue;
                ltr.IsLocked = false;
                if (lid != db.Clayer) ltr.IsFrozen = false;
                ltr.IsOff = false;
            }
        }

        private static void EnsureLayerExists(Database db, Transaction tr, string name, short colorIndex)
        {
            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            if (lt.Has(name)) return;
            lt.UpgradeOpen();
            using (var ltr = new LayerTableRecord
            {
                Name = name,
                Color = Color.FromColorIndex(ColorMethod.ByAci, colorIndex)
            })
            {
                lt.Add(ltr);
                tr.AddNewlyCreatedDBObject(ltr, true);
            }
        }

        private static Extents3d? TryGetExtents(Entity ent)
        {
            try
            {
                var ext = ent.GeometricExtents;
                if (double.IsNaN(ext.MinPoint.X) || double.IsInfinity(ext.MinPoint.X) ||
                    double.IsNaN(ext.MaxPoint.X) || double.IsInfinity(ext.MaxPoint.X))
                    return null;
                return ext;
            }
            catch
            {
                return null;
            }
        }

        private static SetupExtentsSpec ComputeRawExtents(Transaction tr, BlockTableRecord btr)
        {
            double minX = double.PositiveInfinity, minY = double.PositiveInfinity;
            double maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
            bool any = false;
            foreach (ObjectId id in btr)
            {
                var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                if (ent == null) continue;
                var ext = TryGetExtents(ent);
                if (!ext.HasValue) continue;
                if (ext.Value.MinPoint.X < minX) minX = ext.Value.MinPoint.X;
                if (ext.Value.MinPoint.Y < minY) minY = ext.Value.MinPoint.Y;
                if (ext.Value.MaxPoint.X > maxX) maxX = ext.Value.MaxPoint.X;
                if (ext.Value.MaxPoint.Y > maxY) maxY = ext.Value.MaxPoint.Y;
                any = true;
            }
            return any ? new SetupExtentsSpec { MinX = minX, MinY = minY, MaxX = maxX, MaxY = maxY } : null;
        }

        private static SetupExtentsSpec ComputeTrimmedExtents(Transaction tr, BlockTableRecord btr)
        {
            var boxes = new List<Extents3d>();
            foreach (ObjectId id in btr)
            {
                var ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                if (ent == null || !ent.Visible) continue;
                var ext = TryGetExtents(ent);
                if (!ext.HasValue) continue;
                double w = ext.Value.MaxPoint.X - ext.Value.MinPoint.X;
                double h = ext.Value.MaxPoint.Y - ext.Value.MinPoint.Y;
                if (w > 1e7 || h > 1e7) continue;
                boxes.Add(ext.Value);
            }
            if (boxes.Count == 0) return null;
            if (boxes.Count < 20)
            {
                return new SetupExtentsSpec
                {
                    MinX = Math.Round(boxes.Min(b => b.MinPoint.X), 3),
                    MinY = Math.Round(boxes.Min(b => b.MinPoint.Y), 3),
                    MaxX = Math.Round(boxes.Max(b => b.MaxPoint.X), 3),
                    MaxY = Math.Round(boxes.Max(b => b.MaxPoint.Y), 3)
                };
            }

            // Trim extreme 1% stray-entity outliers so far-away scratch geometry doesn't shrink the auto-fit scale
            var xsMin = boxes.Select(b => b.MinPoint.X).OrderBy(v => v).ToList();
            var xsMax = boxes.Select(b => b.MaxPoint.X).OrderBy(v => v).ToList();
            var ysMin = boxes.Select(b => b.MinPoint.Y).OrderBy(v => v).ToList();
            var ysMax = boxes.Select(b => b.MaxPoint.Y).OrderBy(v => v).ToList();
            int lo = Math.Max(0, (int)(boxes.Count * 0.01));
            int hi = Math.Min(boxes.Count - 1, (int)(boxes.Count * 0.99));

            return new SetupExtentsSpec
            {
                MinX = Math.Round(xsMin[lo], 3),
                MinY = Math.Round(ysMin[lo], 3),
                MaxX = Math.Round(xsMax[hi], 3),
                MaxY = Math.Round(ysMax[hi], 3)
            };
        }

        private static string CleanText(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string s = Regex.Replace(raw, @"\\P", " ");
            s = Regex.Replace(s, @"\\[A-Za-z][^;]*;", "");
            s = s.Replace("{", "").Replace("}", "");
            return Regex.Replace(s, @"\s+", " ").Trim();
        }
    }
}
