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
        private const string FieldLayer = "A-TBLK-NPLT-";

        private sealed class BorderItem
        {
            public Entity Entity;
            public Matrix3d Transform;
            public double X, Y, H, Right, Top;
            public string Text, Tag;
            public bool Loose;
        }

        // Flatten coordinates, not the drawing. Attributes are in the insert owner's space.
        private static List<BorderItem> BorderItems(Transaction tr, BlockTableRecord space,
            BlockReference selected, Matrix3d transform, double width, double height)
        {
            var items = new List<BorderItem>();
            void Visit(Entity e, Matrix3d m, int depth)
            {
                if (e == null || !e.Visible || depth > 12 || e is Viewport) return;
                bool loose = depth == 0 && selected != null && e.ObjectId != selected.ObjectId;
                if (e is BlockReference br)
                {
                    if (loose) return;
                    var def = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                    if (def.IsFromExternalReference) return;
                    foreach (ObjectId id in br.AttributeCollection)
                        Visit(tr.GetObject(id, OpenMode.ForRead) as Entity, m, depth+1);
                    var next = m * br.BlockTransform;
                    foreach (ObjectId id in def)
                        Visit(tr.GetObject(id, OpenMode.ForRead) as Entity, next, depth+1);
                    return;
                }
                if (e is AttributeDefinition ad && !ad.Constant || e is AttributeReference ar && ar.Invisible) return;
                var item = new BorderItem { Entity = e, Transform = m, Loose = loose, Tag = "", Text = "" };
                Point3d pos;
                if (e is MText mt)
                {
                    item.Text = mt.Text;
                    item.H = mt.TextHeight;
                    pos = mt.Location;
                }
                else if (e is DBText dt)
                {
                    item.Text = dt.TextString;
                    item.H = dt.Height;
                    item.Tag = (dt as AttributeReference)?.Tag ?? (dt as AttributeDefinition)?.Tag ?? "";
                    pos = dt.Justify == AttachmentPoint.BaseLeft ? dt.Position : dt.AlignmentPoint;
                }
                else
                {
                    if (!(e is Line || e is Polyline || e is Hatch || e is Solid)) return;
                    var box = TryGetExtents(e);
                    if (!box.HasValue) return;
                    var bounds = box.Value;
                    bounds.TransformBy(m);
                    pos = bounds.MinPoint;
                    item.Right = bounds.MaxPoint.X;
                    item.Top = bounds.MaxPoint.Y;
                }
                if (item.H > 0)
                {
                    pos = pos.TransformBy(m);
                    item.H *= Vector3d.YAxis.TransformBy(m).Length;
                    item.Text = Regex.Replace(item.Text ?? "", @"\s+", " ").Trim();
                    item.Tag = Regex.Replace(item.Tag.ToUpperInvariant(), @"[^A-Z0-9]", "");
                }
                item.X = pos.X;
                item.Y = pos.Y;
                if (pos.X >= width - Math.Min(width*.23, 8) && pos.X <= width+.1 &&
                    pos.Y >= -.1 && pos.Y <= height+.1) items.Add(item);
            }
            // Model Space may contain thousands of unrelated symbols. Inspect the insert
            // alone for PDF corroboration, without rescanning the whole drawing for each one.
            if (space == null) Visit(selected, transform, 0);
            else foreach (ObjectId id in space) Visit(tr.GetObject(id, OpenMode.ForRead) as Entity, transform, 0);
            return items;
        }

        private static Dictionary<ObjectId,string> SelectBorderFields(List<BorderItem> items, double width, double height, List<BorderEvidence> evidence)
        {
            var result = new Dictionary<ObjectId,string>();
            var texts = items.Where(i => i.H > 0 && i.Text.Length > 0).ToList();
            var repeated = new HashSet<ObjectId>(items.GroupBy(i => i.Entity.ObjectId)
                .Where(g => g.Count() > 1).Select(g => g.Key));
            void Mark(BorderItem i, string kind)
            {
                if (!repeated.Contains(i.Entity.ObjectId)) result[i.Entity.ObjectId] = kind;
            }
            bool NearLabel(BorderItem i, string pattern) => texts.Any(t => t != i &&
                Math.Abs(t.X-i.X) < 1.5 && t.Y > i.Y && t.Y-i.Y < 1.75 &&
                Regex.IsMatch(t.Text, pattern, RegexOptions.IgnoreCase));
            // Rank the two fields jointly. A sheet code in the lower corner, a large
            // aligned title, explicit attribute tags and nearby labels reinforce each other.
            int ScoreNumber(BorderItem i)
            {
                if (Regex.IsMatch(i.Tag, @"^(SHEET|SHT|DWG|DRAWING)(NO|NUM|NUMBER|ID)$")) return 14;
                if (i.Y > 8 || i.H < .08 || i.Text.Length > 15) return 0;
                bool corroborated = BorderCode.IsMatch(i.Text) && evidence != null && evidence.Any(e =>
                    !string.IsNullOrWhiteSpace(e.Code) && BorderCode.IsMatch(e.Code) &&
                    !string.Equals(e.Code,i.Text,StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(Regex.Match(e.Code,@"^[A-Za-z]+").Value,Regex.Match(i.Text,@"^[A-Za-z]+").Value,StringComparison.OrdinalIgnoreCase) &&
                    e.Height > 0 && Math.Abs(e.Width/e.Height-width/height)<.025 &&
                    Math.Abs(e.X*width-i.X)<.35 && Math.Abs(e.Y*height-i.Y)<.25);
                // File names provide a weaker vote than a neighboring DWG.
                string Pattern(string code) => Regex.Replace(code.ToUpperInvariant(), @"\d+", "#");
                bool named = evidence != null && evidence.Any(e => e.Width == 0 && !string.IsNullOrEmpty(e.Code) &&
                    (string.Equals(e.Code,i.Text,StringComparison.OrdinalIgnoreCase) ||
                     (Pattern(e.Code) == Pattern(i.Text) && evidence.Count(f => f.Width==0 && !string.IsNullOrEmpty(f.Code) &&
                         Pattern(f.Code)==Pattern(i.Text)) >= 2)));
                if (!corroborated && !named && i.H < .12) return 0;
                bool label = NearLabel(i, @"^(SHEET|DRAWING|DWG)\s*(NO\.?|NUMBER|#)$");
                if (!BorderCode.IsMatch(i.Text) && !(label && Regex.IsMatch(i.Text, @"^\d+([.-]\d+)?$"))) return 0;
                if (NearLabel(i, @"^(PROJECT|JOB)\s*(NO\.?|NUMBER|#)$")) return 0;
                return 4 + (corroborated ? 8 : named ? 5 : 0) + (label ? 5 : 0) + (i.H >= .25 ? 3 : 0) + (i.Y < 3 ? 2 : 0) + (i.X > width-5 ? 1 : 0);
            }
            int ScoreTitle(BorderItem i)
            {
                if (Regex.IsMatch(i.Tag, @"^(SHEET|SHT|DWG|DRAWING)(TITLE|NAME|DESC)$")) return 14;
                if (i.Y > 10 || i.H < .10 || i.Text.Length > 110 || i.Text.Length < 3) return 0;
                if (Regex.IsMatch(i.Text, @"(?i)^(DRAWING TITLE|SHEET TITLE|DESCRIPTION|SHEET NUMBER|SCALE|NORTH|NOT FOR CONSTRUCTION)$")) return 0;
                bool label = NearLabel(i, @"^(DRAWING TITLE|SHEET TITLE|DESCRIPTION|TITLE)$");
                bool subject = Regex.IsMatch(i.Text, @"(?i)\b(PLANS?|ELEVATIONS?|SECTIONS?|DETAILS?|SCHEDULES?|SPECIFICATIONS?|DEMOLITION|CEILING|COVER SHEET|GENERAL INFORMATION)\b");
                if (!subject && !label) return 0;
                return (subject ? 5 : 0) + (label ? 5 : 0) + (i.H >= .15 ? 2 : 0) + (i.X > width-5 ? 1 : 0);
            }
            var numbers = texts.Where(i => ScoreNumber(i) >= 6).ToList();
            var titles = texts.Where(i => ScoreTitle(i) >= 6).ToList();
            var pairs = (from n in numbers from t in titles where n != t
                         let dx = Math.Abs(n.X-t.X)
                         let score = ScoreNumber(n) + ScoreTitle(t) + (dx < .25 ? 5 : dx < 2 ? 2 : -5)
                                     + (t.Y > n.Y && t.Y-n.Y < 6 ? 3 : 0)
                         orderby score descending select new { n,t,score }).ToList();
            if (pairs.Count > 0 && pairs[0].score >= 17)
            {
                var contenders = pairs.Where(pair => pair.score >= pairs[0].score - 1).ToList();
                if (contenders.All(pair => pair.n == pairs[0].n)) Mark(pairs[0].n,"NO");
                if (contenders.All(pair => pair.t == pairs[0].t)) Mark(pairs[0].t,"TITLE");
            }
            else
            {
                if (numbers.Count == 1 && ScoreNumber(numbers[0]) >= 9) Mark(numbers[0],"NO");
                if (titles.Count == 1 && ScoreTitle(titles[0]) >= 10) Mark(titles[0],"TITLE");
            }

            foreach (var t in texts)
            {
                if (Regex.IsMatch(t.Tag, @"^(SHEET|DWG|DRAWING)?SCALE$") ||
                    (t.Y < 8 && Regex.IsMatch(t.Text, @"(?i)^(SCALE\s*:?\s*)?(N\.?T\.?S\.?|AS (NOTED|SHOWN|INDICATED)|\d+\s*:\s*\d+|[\d ./]+[""″]\s*=\s*\d+['’].*)$")))
                    Mark(t,"SCALE");
            }
            // Require an actual graduated run under a Scale caption before hiding
            // short strokes and fills. Keep cell borders, north arrows and legends.
            foreach (var label in texts.Where(t => t.Y < 8 && Regex.IsMatch(t.Text, @"(?i)^(GRAPHIC )?SCALE:?$")))
            {
                var ticks = texts.Where(t => t.X >= label.X-.2 && t.X < label.X+4 &&
                    t.Y < label.Y && t.Y > label.Y-1.6 && Regex.IsMatch(t.Text, @"^\d{1,3}'?$")).ToList();
                var zero = ticks.FirstOrDefault(t => t.Text.TrimEnd('\'') == "0");
                if (zero == null) continue;
                var run = ticks.Where(t => Math.Abs(t.Y-zero.Y) < .08).OrderBy(t => t.X).ToList();
                if (run.Count < 3 || run[0] != zero) continue;
                double end = run.Last().X + .18;
                var bars = items.Where(i => i.H == 0 && i.X >= zero.X-.15 && i.Right <= end &&
                    i.Y >= zero.Y-.02 && i.Top <= Math.Min(zero.Y+.52,label.Y) && i.Top-i.Y <= .35).ToList();
                if (bars.Count < 3) continue;
                foreach (var part in run.Concat(bars)) Mark(part,"SCALE");
                Mark(label,"SCALE");
            }
            return result;
        }

        // Only use another drawing as corroboration when its size, position and
        // discipline prefix agree, but the sheet-specific portion changes.
        internal sealed class BorderEvidence
        {
            public string Code { get; set; }
            public double X { get; set; }
            public double Y { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
        }

        private static readonly Regex BorderCode = new Regex(
            @"^[A-Z]{1,3}[-. ]?\d{1,4}(?:[-.]\d{1,3}){0,2}[A-Z]?$", RegexOptions.IgnoreCase);

        private static Matrix3d BorderTransform(Extents3d box, double scale) =>
            Matrix3d.Scaling(scale, Point3d.Origin) * Matrix3d.Displacement(
                new Vector3d(-box.MinPoint.X, -box.MinPoint.Y, 0));

        private static object[] EvidenceFor(Transaction tr, BlockTableRecord ps, BlockReference br, Extents3d box)
        {
            double w = box.MaxPoint.X-box.MinPoint.X, h = box.MaxPoint.Y-box.MinPoint.Y;
            if (w < 1 || h < 1) return Array.Empty<object>();
            double scale = 42/w;
            return BorderItems(tr,ps,br,BorderTransform(box,scale),42,h*scale)
                .Where(i => i.Y <= 10 && i.H >= .08 && BorderCode.IsMatch(i.Text))
                .Select(i => (object)new { Code=i.Text, X=i.X/42, Y=i.Y/(h*scale), Width=w, Height=h })
                .Take(40).ToArray();
        }

        private static Dictionary<ObjectId,string> BorderSelection(Transaction tr, BlockTableRecord space,
            BlockReference br, Extents3d box, SetupJobSpec spec, ObjectIdCollection ids)
        {
            var scale = spec.TitleblockScale;
            double w = (box.MaxPoint.X-box.MinPoint.X)*scale, h = (box.MaxPoint.Y-box.MinPoint.Y)*scale;
            var items = BorderItems(tr,space,br,BorderTransform(box,scale),w,h);
            var fields = SelectBorderFields(items,w,h,spec.SheetEvidence);
            foreach (var item in items.Where(i => i.Loose && fields.ContainsKey(i.Entity.ObjectId)))
                if (!ids.Contains(item.Entity.ObjectId)) ids.Add(item.Entity.ObjectId);
            return fields;
        }

        private static void HideBorderFields(Database db, Transaction tr, IdMapping mapping,
            Dictionary<ObjectId,string> fields)
        {
            foreach (var group in fields.GroupBy(kv => kv.Value))
            {
                var layerName = FieldLayer + group.Key;
                EnsureLayerExists(db,tr,layerName,8);
                var table = (LayerTable)tr.GetObject(db.LayerTableId,OpenMode.ForRead);
                var layer = (LayerTableRecord)tr.GetObject(table[layerName],OpenMode.ForWrite);
                layer.IsPlottable = false;
                layer.IsOff = true;
                foreach (var field in group)
                {
                    if (!mapping.Contains(field.Key) || mapping[field.Key].Value.IsNull)
                        throw new InvalidOperationException("Could not transfer the architect's " + group.Key + " field.");
                    var entity = (Entity)tr.GetObject(mapping[field.Key].Value,OpenMode.ForWrite,false,true);
                    entity.LayerId = layer.ObjectId;
                }
            }
        }

        private static string FieldContents(MText original, string value)
        {
            // Preserve leading font, tracking, height and width overrides. Keep
            // deliberate line breaks by wrapping the replacement at word boundaries.
            var prefix = Regex.Match(original.Contents, @"^(?:\{|\\[fFHWTCQAcp][^;]*;|\\[LO])+").Value;
            if (original.Contents.Contains(@"\P") && value.Contains(" "))
            {
                var words = value.Split(' ');
                int split = Enumerable.Range(1,words.Length-1)
                    .OrderBy(i => Math.Abs(string.Join(" ",words.Take(i)).Length - value.Length*.5)).First();
                value = string.Join(" ",words.Take(split)) + @"\P" + string.Join(" ",words.Skip(split));
            }
            return prefix + value + new string('}',prefix.Count(c => c=='{'));
        }

        private static Dictionary<string,ObjectId> CopyBorderText(Database db, Transaction tr, BlockTableRecord ps,
            SetupJobSpec spec, string noLayer, string titleLayer)
        {
            var placed = new Dictionary<string,ObjectId>();
            if (string.IsNullOrWhiteSpace(spec.FieldSource)) return placed;
            using (var src = new Database(false,true))
            {
                src.ReadDwgFile(spec.FieldSource, FileOpenMode.OpenForReadAndAllShare,true,"");
                src.CloseInput(true);
                using (var read = src.TransactionManager.StartTransaction())
                {
                    var model = (BlockTableRecord)read.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(src),OpenMode.ForRead);
                    var fields = BorderItems(read,model,null,Matrix3d.Identity,spec.SheetWidth,spec.SheetHeight)
                        .Where(i => i.H>0 && (i.Entity.Layer == FieldLayer+"NO" || i.Entity.Layer == FieldLayer+"TITLE")).ToList();
                    var styles = new Dictionary<ObjectId,ObjectId>();
                    foreach (var item in fields)
                    {
                        bool number = item.Entity.Layer == FieldLayer+"NO";
                        string layer = number ? noLayer : titleLayer;
                        string value = number ? spec.SheetNumber : spec.SheetTitle;
                        if (string.IsNullOrWhiteSpace(value) || placed.ContainsKey(layer)) continue;
                        var source = item.Entity;
                        ObjectId style = source is MText m ? m.TextStyleId : ((DBText)source).TextStyleId;
                        if (!styles.TryGetValue(style,out ObjectId imported))
                        {
                            var map = new IdMapping();
                            var table = (TextStyleTable)tr.GetObject(db.TextStyleTableId,OpenMode.ForRead);
                            var record = (TextStyleTableRecord)read.GetObject(style,OpenMode.ForRead);
                            src.WblockCloneObjects(new ObjectIdCollection(new[]{style}),db.TextStyleTableId,map,
                                table.Has(record.Name) ? DuplicateRecordCloning.MangleName : DuplicateRecordCloning.Ignore,false);
                            imported = styles[style] = map[style].Value;
                        }
                        EnsureLayerExists(db,tr,layer,7);
                        Entity copy;
                        if (source is MText mt)
                        {
                            var text = new MText();
                            text.SetDatabaseDefaults(db);
                            text.TextStyleId = imported;
                            text.Normal = mt.Normal;
                            text.Direction = mt.Direction;
                            text.TextHeight = mt.TextHeight;
                            text.Width = mt.Width;
                            text.Attachment = mt.Attachment;
                            text.LineSpacingStyle = mt.LineSpacingStyle;
                            text.LineSpacingFactor = mt.LineSpacingFactor;
                            text.Contents = FieldContents(mt,value);
                            text.Location = mt.Location;
                            copy = text;
                        }
                        else
                        {
                            var dt = (DBText)source;
                            var text = new DBText();
                            text.SetDatabaseDefaults(db);
                            text.TextStyleId = imported;
                            text.Normal = dt.Normal;
                            text.TextString = value;
                            text.Height = dt.Height;
                            text.WidthFactor = dt.WidthFactor;
                            text.Oblique = dt.Oblique;
                            text.Rotation = dt.Rotation;
                            text.Position = dt.Position;
                            text.Justify = dt.Justify;
                            if (dt.Justify != AttachmentPoint.BaseLeft) text.AlignmentPoint = dt.AlignmentPoint;
                            copy = text;
                        }
                        using (copy)
                        {
                            copy.Layer = layer;
                            copy.Color = source.Color;
                            copy.LineWeight = source.LineWeight;
                            copy.TransformBy(item.Transform);
                            placed[layer] = ps.AppendEntity(copy);
                            tr.AddNewlyCreatedDBObject(copy,true);
                            if (copy is DBText dt) dt.AdjustAlignment(db);
                        }
                    }
                    read.Commit();
                }
            }
            return placed;
        }
    }
}
