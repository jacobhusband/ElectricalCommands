using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;
﻿using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Runtime.InteropServices;
using AutoCADApp = Autodesk.AutoCAD.ApplicationServices.Application;
using Spire.Pdf;
using Spire.Pdf.Graphics;

namespace AutoCADCleanupTool
{
    public partial class SimplerCommands
    {
        /// <summary>
        /// Utility: explode local block references in Model Space. XREF/dependent
        /// block references are preserved so their contents are only handled by bind.
        /// </summary>
        public static void ExplodeAllBlockReferences()
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            var db = doc.Database;
            var ed = doc.Editor;

            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                    var modelSpace = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
                    var drawOrder = new ExplodedDrawOrder(tr, modelSpace);

                    int explodedCount;
                    int totalExploded = 0;
                    int totalSkippedExternalOrDependent = 0;
                    int totalLayerFallbacks = 0;

                    do
                    {
                        explodedCount = 0;
                        int skippedExternalOrDependent = 0;
                        int layerFallbacks = 0;
                        var blockReferenceIds = new List<ObjectId>();

                        foreach (ObjectId id in modelSpace)
                        {
                            if (id.ObjectClass.DxfName.Equals("INSERT", StringComparison.OrdinalIgnoreCase))
                            {
                                blockReferenceIds.Add(id);
                            }
                        }

                        if (blockReferenceIds.Count > 0)
                        {
                            ed.WriteMessage($"\nFound {blockReferenceIds.Count} block references to evaluate for explosion...");
                            foreach (var id in blockReferenceIds)
                            {
                                var br = tr.GetObject(id, OpenMode.ForRead, false) as BlockReference;
                                if (br == null || br.IsErased) continue;

                                if (!CanExplodeBlockReference(
                                    tr,
                                    br,
                                    skipAttributedBlocks: false,
                                    out bool skippedAttributed,
                                    out bool skippedXrefOrDependent))
                                {
                                    if (skippedXrefOrDependent) skippedExternalOrDependent++;
                                    continue;
                                }

                                if (TryExplodeBlockReference(
                                    tr,
                                    db,
                                    modelSpace,
                                    br,
                                    drawOrder,
                                    out int repairedLayers,
                                    out string failureReason))
                                {
                                    layerFallbacks += repairedLayers;
                                    explodedCount++;
                                }
                                else if (!string.IsNullOrWhiteSpace(failureReason))
                                {
                                    ed.WriteMessage($"\nSkipped block reference {id}: {failureReason}");
                                }
                            }

                            totalExploded += explodedCount;
                            totalSkippedExternalOrDependent += skippedExternalOrDependent;
                            totalLayerFallbacks += layerFallbacks;
                            ed.WriteMessage($"\nExploded {explodedCount} local block reference(s); skipped {skippedExternalOrDependent} XREF/dependent block reference(s).");
                        }

                    } while (explodedCount > 0);

                    ed.WriteMessage($"\nFull pre-explode summary: exploded {totalExploded} local block reference(s); skipped {totalSkippedExternalOrDependent} XREF/dependent block reference(s); repaired {totalLayerFallbacks} invalid layer assignment(s).");
                    drawOrder.Apply();
                    tr.Commit();
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nError while exploding block references: {ex.Message}");
            }
        }

        /// <summary>
        /// Utility for the CLEANCAD workflow: explode non-attributed block references in Model Space.
        /// Attributed blocks are preserved to avoid losing instance attribute values.
        /// </summary>
        private static void ExplodeAllBlockReferencesSkippingAttributed()
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            var db = doc.Database;
            var ed = doc.Editor;

            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                    var modelSpace = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
                    var drawOrder = new ExplodedDrawOrder(tr, modelSpace);

                    int explodedCount;
                    int totalExploded = 0;
                    int totalSkippedAttributed = 0;
                    int totalSkippedExternalOrDependent = 0;
                    int totalLayerFallbacks = 0;

                    do
                    {
                        explodedCount = 0;
                        int skippedAttributed = 0;
                        int skippedExternalOrDependent = 0;
                        int layerFallbacks = 0;
                        var blockReferenceIds = new List<ObjectId>();

                        foreach (ObjectId id in modelSpace)
                        {
                            if (id.ObjectClass.DxfName.Equals("INSERT", StringComparison.OrdinalIgnoreCase))
                            {
                                blockReferenceIds.Add(id);
                            }
                        }

                        if (blockReferenceIds.Count > 0)
                        {
                            ed.WriteMessage($"\nFound {blockReferenceIds.Count} block references to evaluate for explosion...");
                            foreach (var id in blockReferenceIds)
                            {
                                var br = tr.GetObject(id, OpenMode.ForRead, false) as BlockReference;
                                if (br == null || br.IsErased) continue;

                                if (!CanExplodeBlockReference(
                                    tr,
                                    br,
                                    skipAttributedBlocks: true,
                                    out bool skippedByAttribute,
                                    out bool skippedXrefOrDependent))
                                {
                                    if (skippedByAttribute) skippedAttributed++;
                                    if (skippedXrefOrDependent) skippedExternalOrDependent++;
                                    continue;
                                }

                                if (TryExplodeBlockReference(
                                    tr,
                                    db,
                                    modelSpace,
                                    br,
                                    drawOrder,
                                    out int repairedLayers,
                                    out string failureReason))
                                {
                                    layerFallbacks += repairedLayers;
                                    explodedCount++;
                                }
                                else if (!string.IsNullOrWhiteSpace(failureReason))
                                {
                                    ed.WriteMessage($"\nSkipped block reference {id}: {failureReason}");
                                }
                            }

                            totalExploded += explodedCount;
                            totalSkippedAttributed += skippedAttributed;
                            totalSkippedExternalOrDependent += skippedExternalOrDependent;
                            totalLayerFallbacks += layerFallbacks;
                            ed.WriteMessage($"\nExploded {explodedCount} local block reference(s); skipped {skippedAttributed} attributed and {skippedExternalOrDependent} XREF/dependent block reference(s).");
                        }

                    } while (explodedCount > 0);

                    ed.WriteMessage($"\nCLEANCAD pre-explode summary: exploded {totalExploded} local block reference(s); skipped {totalSkippedAttributed} attributed block reference(s), {totalSkippedExternalOrDependent} XREF/dependent block reference(s); repaired {totalLayerFallbacks} invalid layer assignment(s).");
                    drawOrder.Apply();
                    tr.Commit();
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nError while exploding block references for CLEANCAD: {ex.Message}");
            }
        }

        private static bool CanExplodeBlockReference(
            Transaction tr,
            BlockReference br,
            bool skipAttributedBlocks,
            out bool skippedAttributed,
            out bool skippedXrefOrDependent)
        {
            skippedAttributed = false;
            skippedXrefOrDependent = false;

            if (br == null || br.IsErased) return false;

            BlockTableRecord definition = null;
            try
            {
                definition = tr.GetObject(br.BlockTableRecord, OpenMode.ForRead, false) as BlockTableRecord;
            }
            catch
            {
                return false;
            }

            if (definition == null || definition.IsErased) return false;

            if (definition.IsFromExternalReference ||
                definition.IsFromOverlayReference ||
                definition.IsDependent)
            {
                skippedXrefOrDependent = true;
                return false;
            }

            if (skipAttributedBlocks &&
                br.AttributeCollection != null &&
                br.AttributeCollection.Count > 0)
            {
                skippedAttributed = true;
                return false;
            }

            // Exploding an unevenly scaled block turns circles into ellipses and cannot
            // carry text faithfully, and arcs from a mirrored block plot differently from
            // the block itself; the sheet workflow keeps such blocks intact.
            if (skipAttributedBlocks && (GetUniformScale(br) == 0 || IsMirrored(br))) return false;

            return true;
        }

        private static bool TryExplodeBlockReference(
            Transaction tr,
            Database db,
            BlockTableRecord targetSpace,
            BlockReference br,
            ExplodedDrawOrder drawOrder,
            out int repairedLayerCount,
            out string failureReason)
        {
            repairedLayerCount = 0;
            failureReason = string.Empty;
            var explodedObjects = new DBObjectCollection();

            try
            {
                br.UpgradeOpen();
                br.Explode(explodedObjects);
                explodedObjects = ReplaceAttributesWithText(tr, db, br, explodedObjects);
                var displayedTextPositions = GetDisplayedJustifiedTextPositions(tr, br);
                double uniformScale = GetUniformScale(br);

                foreach (DBObject obj in explodedObjects)
                {
                    if (obj is Entity ent)
                    {
                        PreserveInsertAppearance(tr, db, br, ent, uniformScale, displayedTextPositions);
                        if (!EnsureEntityHasHostLayer(db, tr, ent, out bool repairedLayer))
                        {
                            failureReason = "exploded entity did not have a valid host layer and no fallback layer was available";
                            DisposeUnappendedObjects(explodedObjects);
                            return false;
                        }

                        if (repairedLayer) repairedLayerCount++;
                    }
                    else
                    {
                        obj.Dispose();
                    }
                }
            }
            catch (System.Exception ex)
            {
                failureReason = ex.Message;
                DisposeUnappendedObjects(explodedObjects);
                return false;
            }

            var appended = new List<ObjectId>();
            foreach (DBObject obj in explodedObjects)
            {
                if (obj is Entity ent)
                {
                    appended.Add(targetSpace.AppendEntity(ent));
                    tr.AddNewlyCreatedDBObject(ent, true);
                }
            }

            drawOrder.Replace(br.ObjectId, appended);
            br.Erase();
            return true;
        }

        /// <summary>
        /// Exploded entities are appended last, so they would draw over everything that
        /// used to cover the block. Put them back in the block's place in the draw order.
        /// </summary>
        private sealed class ExplodedDrawOrder
        {
            private readonly Transaction _tr;
            private readonly BlockTableRecord _space;
            private readonly ObjectIdCollection _initial;
            private readonly Dictionary<ObjectId, List<ObjectId>> _replacements = new Dictionary<ObjectId, List<ObjectId>>();

            internal ExplodedDrawOrder(Transaction tr, BlockTableRecord space)
            {
                _tr = tr;
                _space = space;
                _initial = ((DrawOrderTable)tr.GetObject(space.DrawOrderTableId, OpenMode.ForRead)).GetFullDrawOrder(0);
            }

            internal void Replace(ObjectId block, List<ObjectId> contents) => _replacements[block] = contents;

            internal void Apply()
            {
                if (_replacements.Count == 0) return;
                var order = new ObjectIdCollection();
                var pending = new Stack<ObjectId>();
                for (int i = _initial.Count - 1; i >= 0; i--) pending.Push(_initial[i]);
                // Nested blocks exploded in later passes expand in place, recursively.
                while (pending.Count > 0)
                {
                    ObjectId id = pending.Pop();
                    if (_replacements.TryGetValue(id, out var contents))
                    {
                        for (int i = contents.Count - 1; i >= 0; i--) pending.Push(contents[i]);
                    }
                    else if (!id.IsErased)
                    {
                        order.Add(id);
                    }
                }
                ((DrawOrderTable)_tr.GetObject(_space.DrawOrderTableId, OpenMode.ForWrite)).SetRelativeDrawOrder(order);
            }
        }

        /// <summary>
        /// BlockReference.Explode returns transformed copies but drops what the insert
        /// lent its contents when drawn: layer-0 entities take the insert's layer and
        /// BYBLOCK properties take the insert's. Exploded copies would fall back to
        /// layer 0 and the defaults, changing plotted colors and lineweights.
        /// Explode also leaves MText inline distances unscaled and re-justifies text
        /// with local font metrics, moving labels away from where they were drawn.
        /// </summary>
        private static void PreserveInsertAppearance(
            Transaction tr,
            Database db,
            BlockReference br,
            Entity ent,
            double uniformScale,
            List<Tuple<string, Point3d, Point3d>> displayedTextPositions)
        {
            if (ent.LayerId == db.LayerZero && br.LayerId != db.LayerZero)
                ent.LayerId = br.LayerId;

            // A BYLAYER insert lends the insert layer's value, which BYLAYER on the
            // exploded entity reproduces only when it sits on that same layer.
            bool sameLayer = ent.LayerId == br.LayerId;
            LayerTableRecord insertLayer = null;
            Func<LayerTableRecord> layer = () =>
                insertLayer ?? (insertLayer = (LayerTableRecord)tr.GetObject(br.LayerId, OpenMode.ForRead));

            if (ent.Color.IsByBlock)
                ent.Color = br.Color.IsByLayer && !sameLayer ? layer().Color : br.Color;
            if (ent.LinetypeId == db.ByBlockLinetype)
                ent.LinetypeId = br.LinetypeId == db.ByLayerLinetype && !sameLayer ? layer().LinetypeObjectId : br.LinetypeId;
            if (ent.LineWeight == LineWeight.ByBlock)
                ent.LineWeight = br.LineWeight == LineWeight.ByLayer && !sameLayer ? layer().LineWeight : br.LineWeight;
            if (ent.Transparency.IsByBlock)
                ent.Transparency = br.Transparency.IsByLayer && !sameLayer ? layer().Transparency : br.Transparency;

            if (ent is MText mtext && uniformScale > 0 && Math.Abs(uniformScale - 1.0) > 1e-12)
            {
                string scaled = ScaleMTextInlineDistances(mtext.Contents, uniformScale);
                if (!string.Equals(scaled, mtext.Contents, StringComparison.Ordinal))
                    mtext.Contents = scaled;
            }
            else if (ent is DBText text && !(text is AttributeDefinition) && HasComputedPosition(text))
            {
                foreach (var displayed in displayedTextPositions)
                {
                    if (displayed.Item1 == text.TextString &&
                        displayed.Item3.DistanceTo(text.AlignmentPoint) <= 1e-6)
                    {
                        // AutoCAD re-justifies the copy when it is saved; compute that now.
                        text.AdjustAlignment(db);
                        if (IsAwayFromPlottedPosition(text, displayed.Item2))
                            AnchorAtPlottedPosition(text, displayed.Item2);
                        displayedTextPositions.Remove(displayed);
                        break;
                    }
                }
            }
        }

        // Inserts and XREFs draw justified text at its saved position. Explode and bind
        // recompute that position with this computer's font metrics, which can disagree.
        private static bool IsAwayFromPlottedPosition(DBText text, Point3d plotted) =>
            plotted.DistanceTo(text.Position) > 1e-8;

        // AutoCAD re-justifies modified text from its alignment point, so a restored
        // position would not stick: anchor the text at its plotted baseline start instead.
        private static void AnchorAtPlottedPosition(DBText text, Point3d plotted)
        {
            text.Justify = AttachmentPoint.BaseLeft;
            text.Position = plotted;
        }

        /// <summary>
        /// Explode returns the block's attribute definitions, not the insert's values: the
        /// definitions would show tags (or nothing) where the values plotted. Keep what the
        /// insert displayed instead: each visible attribute's value, and constant attributes,
        /// as plain text. Other definitions never display on an insert and are dropped.
        /// </summary>
        private static DBObjectCollection ReplaceAttributesWithText(
            Transaction tr, Database db, BlockReference br, DBObjectCollection exploded)
        {
            var contents = new DBObjectCollection();
            foreach (DBObject obj in exploded)
            {
                if (!(obj is AttributeDefinition definition))
                {
                    contents.Add(obj);
                    continue;
                }
                if (definition.Constant && !definition.Invisible && definition.Visible)
                    contents.Add(AttributeAsText(db, definition, definition.IsMTextAttributeDefinition ? definition.MTextAttributeDefinition : null));
                definition.Dispose();
            }
            foreach (ObjectId id in br.AttributeCollection)
            {
                if (id.IsErased || !(tr.GetObject(id, OpenMode.ForRead) is AttributeReference attribute)) continue;
                if (attribute.Invisible || !attribute.Visible || string.IsNullOrEmpty(attribute.TextString)) continue;
                contents.Add(AttributeAsText(db, attribute, attribute.IsMTextAttribute ? attribute.MTextAttribute : null));
            }
            return contents;
        }

        private static Entity AttributeAsText(Database db, DBText source, MText multiline)
        {
            if (multiline != null)
            {
                var copy = (MText)multiline.Clone();
                copy.SetPropertiesFrom(source);
                return copy;
            }
            var text = new DBText();
            text.SetDatabaseDefaults(db);
            text.SetPropertiesFrom(source);
            text.Normal = source.Normal;
            text.Thickness = source.Thickness;
            text.TextStyleId = source.TextStyleId;
            text.Height = source.Height;
            text.WidthFactor = source.WidthFactor;
            text.Oblique = source.Oblique;
            text.Rotation = source.Rotation;
            text.IsMirroredInX = source.IsMirroredInX;
            text.IsMirroredInY = source.IsMirroredInY;
            text.TextString = source.TextString;
            text.HorizontalMode = source.HorizontalMode;
            text.VerticalMode = source.VerticalMode;
            text.Position = source.Position;
            if (HasComputedPosition(source))
            {
                text.AlignmentPoint = source.AlignmentPoint;
                text.AdjustAlignment(db);
                if (IsAwayFromPlottedPosition(text, source.Position))
                    AnchorAtPlottedPosition(text, source.Position);
            }
            return text;
        }

        private static bool HasComputedPosition(DBText text)
        {
            if (text.HorizontalMode == TextHorizontalMode.TextAlign ||
                text.HorizontalMode == TextHorizontalMode.TextFit)
                return false;
            return text.HorizontalMode != TextHorizontalMode.TextLeft ||
                   text.VerticalMode != TextVerticalMode.TextBase;
        }

        // Saved position and alignment point of each justified text in the block,
        // in the insert's coordinates, to pair with the exploded copies.
        private static List<Tuple<string, Point3d, Point3d>> GetDisplayedJustifiedTextPositions(
            Transaction tr,
            BlockReference br)
        {
            var positions = new List<Tuple<string, Point3d, Point3d>>();
            var definition = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
            Matrix3d transform = br.BlockTransform;
            foreach (ObjectId id in definition)
            {
                if (!(tr.GetObject(id, OpenMode.ForRead) is DBText text) ||
                    text is AttributeDefinition ||
                    !HasComputedPosition(text))
                    continue;
                positions.Add(Tuple.Create(
                    text.TextString,
                    text.Position.TransformBy(transform),
                    text.AlignmentPoint.TransformBy(transform)));
            }
            return positions;
        }

        private static bool IsMirrored(BlockReference br)
        {
            CoordinateSystem3d axes = br.BlockTransform.CoordinateSystem3d;
            return axes.Xaxis.CrossProduct(axes.Yaxis).DotProduct(axes.Zaxis) < 0;
        }

        private static double GetUniformScale(BlockReference br)
        {
            Scale3d factors = br.ScaleFactors;
            double x = Math.Abs(factors.X), y = Math.Abs(factors.Y);
            return Math.Abs(x - y) <= 1e-9 * Math.Max(x, y) ? x : 0;
        }

        /// <summary>
        /// Scales the absolute distances embedded in MText contents: \H heights without
        /// the relative 'x' suffix, and \p indents, paragraph spacing and tab stops.
        /// Relative factors, fonts, colors and stacked fractions are left untouched.
        /// </summary>
        internal static string ScaleMTextInlineDistances(string contents, double scale)
        {
            if (string.IsNullOrEmpty(contents) || contents.IndexOf('\\') < 0) return contents;

            var result = new StringBuilder(contents.Length + 16);
            int i = 0;
            while (i < contents.Length)
            {
                char c = contents[i];
                if (c != '\\' || i + 1 >= contents.Length)
                {
                    result.Append(c);
                    i++;
                    continue;
                }

                char code = contents[i + 1];
                if (code == 'H' || code == 'p' || code == 'S')
                {
                    int end = i + 2;
                    while (end < contents.Length && contents[end] != ';')
                        end += code == 'S' && contents[end] == '\\' ? 2 : 1;
                    if (end >= contents.Length)
                    {
                        result.Append(contents, i, contents.Length - i);
                        break;
                    }

                    string argument = contents.Substring(i + 2, end - i - 2);
                    if (code == 'H') argument = ScaleHeightArgument(argument, scale);
                    else if (code == 'p') argument = ScaleParagraphArgument(argument, scale);
                    result.Append('\\').Append(code).Append(argument).Append(';');
                    i = end + 1;
                    continue;
                }

                // \\, \{, \}, \P and codes such as \f...; whose argument holds no
                // backslash: keep the pair and let the argument pass through as text.
                result.Append(c).Append(code);
                i += 2;
            }
            return result.ToString();
        }

        private static string ScaleHeightArgument(string argument, double scale)
        {
            if (argument.EndsWith("x", StringComparison.OrdinalIgnoreCase)) return argument;
            return ScaleNumber(argument, scale);
        }

        private static string ScaleParagraphArgument(string argument, double scale)
        {
            string[] items = argument.Split(',');
            bool inTabs = false;
            for (int k = 0; k < items.Length; k++)
            {
                string item = items[k];
                string prefix = string.Empty;
                if (item.Length > 1 && item[0] == 'x' && char.IsLetter(item[1]))
                {
                    prefix = "x";
                    item = item.Substring(1);
                }
                if (item.Length == 0) continue;

                char key = item[0];
                if (inTabs && (char.IsDigit(key) || key == '.' || key == '-'))
                {
                    items[k] = prefix + ScaleNumber(item, scale);
                }
                else if (inTabs && (key == 'c' || key == 'r' || key == 'd') && item.Length > 1 && !char.IsLetter(item[1]))
                {
                    items[k] = prefix + key + ScaleNumber(item.Substring(1), scale);
                }
                else if (key == 't')
                {
                    inTabs = true;
                    string rest = item.Substring(1);
                    string tabType = rest.Length > 1 && (rest[0] == 'c' || rest[0] == 'r' || rest[0] == 'd') ? rest.Substring(0, 1) : string.Empty;
                    items[k] = prefix + "t" + tabType + ScaleNumber(rest.Substring(tabType.Length), scale);
                }
                else
                {
                    inTabs = false;
                    if (key == 'i' || key == 'l' || key == 'r' || key == 'b' || key == 'a')
                        items[k] = prefix + key + ScaleNumber(item.Substring(1), scale);
                }
            }
            return string.Join(",", items);
        }

        private static string ScaleNumber(string value, double scale)
        {
            if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
                return value;
            return (number * scale).ToString("0.############", CultureInfo.InvariantCulture);
        }

        private static bool EnsureEntityHasHostLayer(
            Database db,
            Transaction tr,
            Entity ent,
            out bool repairedLayer)
        {
            repairedLayer = false;
            if (ent == null) return false;

            if (IsValidLayerId(tr, ent.LayerId)) return true;

            try
            {
                ent.SetDatabaseDefaults(db);
            }
            catch { }

            if (IsValidLayerId(tr, ent.LayerId))
            {
                repairedLayer = true;
                return true;
            }

            ObjectId fallbackLayerId = GetFallbackLayerId(db, tr);
            if (fallbackLayerId.IsNull) return false;

            ent.LayerId = fallbackLayerId;
            repairedLayer = true;
            return true;
        }

        private static bool IsValidLayerId(Transaction tr, ObjectId layerId)
        {
            if (layerId.IsNull || !layerId.IsValid || layerId.IsErased) return false;

            try
            {
                var layer = tr.GetObject(layerId, OpenMode.ForRead, false) as LayerTableRecord;
                return layer != null && !layer.IsErased;
            }
            catch
            {
                return false;
            }
        }

        private static ObjectId GetFallbackLayerId(Database db, Transaction tr)
        {
            try
            {
                var layerTable = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                if (layerTable.Has("0") && IsValidLayerId(tr, layerTable["0"]))
                {
                    return layerTable["0"];
                }

                if (IsValidLayerId(tr, db.Clayer))
                {
                    return db.Clayer;
                }

                foreach (ObjectId layerId in layerTable)
                {
                    if (IsValidLayerId(tr, layerId))
                    {
                        return layerId;
                    }
                }
            }
            catch { }

            return ObjectId.Null;
        }

        private static void DisposeUnappendedObjects(DBObjectCollection objects)
        {
            if (objects == null) return;

            foreach (DBObject obj in objects)
            {
                if (obj != null && obj.ObjectId.IsNull)
                {
                    obj.Dispose();
                }
            }
        }

        /// <summary>
        /// EMBEDIMAGES:
        /// - Collects all raster images (including from XREFs) across layouts.
        /// - Pre-rotates each image to match its orientation.
        /// - Uses PowerPoint as an OLE source and pastes into the correct layout.
        /// - Transforms the pasted OLE to align with the original image's oriented rectangle.
        /// - Records XREFs for detaching and image defs for purging.
        /// This implementation mirrors your previously working rotated-raster behavior.
        /// </summary>
        [CommandMethod("EMBEDIMAGES", CommandFlags.Modal)]
        public static void EmbedImages()
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            var db = doc.Database;
            var ed = doc.Editor;

            ed.WriteMessage("\n--- Starting EMBEDIMAGES ---");

            _pendingXref.Clear();
            _lastPastedOle = ObjectId.Null;
            _isEmbeddingProcessActive = false;
            _finalPastedOleForZoom = ObjectId.Null;
            _xrefsToDetach.Clear(); // Ensure clean slate
            ResetProtectedEmbeddedOles();

            try
            {
                DeleteOldEmbedTemps(7);
            }
            catch { /* Ignore temp clean errors */ }

            ObjectId originalClayer = db.Clayer;
            Matrix3d originalUcs = ed.CurrentUserCoordinateSystem;
            string originalLayout = LayoutManager.Current.CurrentLayout;

            try
            {
                ed.CurrentUserCoordinateSystem = Matrix3d.Identity;

                bool preserveLayerStates = CleanupCommands.StrictTitleBlockProtectionActive;
                if (_savedClayer.IsNull) _savedClayer = originalClayer;
                EnsureSafeCurrentLayerForEmbedding(db, ed, preserveLayerStates);

                RemoveInvalidRasterImages(db, ed);

                // 2. PRE-SCAN STRATEGY
                // CLEANCAD continues to pre-explode (skipping attributed blocks) to expose nested images.
                // Standalone EMBEDIMAGES preserves every block reference and discovers images by recursing
                // into XREF definitions during the collection phase below.
                if (_isCleanSheetWorkflowActive)
                {
                    ed.WriteMessage("\nCLEANCAD mode: preserving attributed block references.");
                    ExplodeAllBlockReferencesSkippingAttributed();
                }
                else
                {
                    ed.WriteMessage("\nStandalone mode: preserving all block references; images will be discovered by recursing into XREF definitions.");
                }

                // 3. COLLECT IMAGES
                try
                {
                    ed.WriteMessage("\nScanning all layouts for raster images...");
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);

                        // Scan Model
                        CollectAndPreflightImagesInLayoutForXrefs(doc, bt[BlockTableRecord.ModelSpace]);

                        // Scan Layouts
                        var layoutDict = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
                        foreach (DBDictionaryEntry entry in layoutDict)
                        {
                            if (entry.Key.Equals("Model", StringComparison.OrdinalIgnoreCase)) continue;
                            var layout = (Layout)tr.GetObject(entry.Value, OpenMode.ForRead);
                            CollectAndPreflightImagesInLayoutForXrefs(doc, layout.BlockTableRecordId);
                        }
                        tr.Commit();
                    }
                }
                catch (System.Exception ex)
                {
                    ed.WriteMessage($"\n[!] Critical error during collection: {ex.Message}");
                    return;
                }

                if (_pendingXref.Count == 0)
                {
                    ed.WriteMessage("\nNo valid raster images found to embed.");
                    FinishEmbeddingRun(doc, ed, db);
                    return;
                }

                ed.WriteMessage($"\nSuccessfully queued {_pendingXref.Count} raster image(s).");

                if (!EnsurePowerPoint(ed)) return;

                if (WindowOrchestrator.TryGetPowerPointHwnd(out var pptHwnd))
                    WindowOrchestrator.EnsureSeparationOrSafeOverlap(ed, pptHwnd, preferDifferentMonitor: true);

                AttachHandlersForXrefs(db, doc);
                _isEmbeddingProcessActive = true;
                ProcessNextPasteForXrefs(doc, ed);
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\n[!] Error: {ex.Message}");
                FinishEmbeddingRun(doc, ed, db); // Ensure cleanup happens even on crash
            }
        }

        /// <summary>
        /// Collect and preflight RasterImage entities for the XREF pipeline.
        /// Top-level images in the given space are queued directly. Block references whose
        /// BTR is an XREF are recursed into so nested images can be queued with a world
        /// transform (and the XREF marked for detach). Regular (non-XREF) block references
        /// that contain images are reported and left alone — the block stays intact.
        /// Uses XREF-specific ImagePlacementXref and queues into _pendingXref.
        /// </summary>
        private static void CollectAndPreflightImagesInLayoutForXrefs(Document doc, ObjectId spaceId)
        {
            var db = doc.Database;
            var ed = doc.Editor;

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var space = (BlockTableRecord)tr.GetObject(spaceId, OpenMode.ForRead);

                foreach (ObjectId id in space)
                {
                    try
                    {
                        if (!id.IsValid || id.IsErased) continue;

                        var dxf = id.ObjectClass.DxfName;
                        if (dxf.Equals("IMAGE", StringComparison.OrdinalIgnoreCase))
                        {
                            TryQueueRasterImage(
                                tr, db, doc, ed,
                                id, spaceId,
                                extraTransform: null,
                                skipOriginalErase: false);
                            continue;
                        }

                        if (!dxf.Equals("INSERT", StringComparison.OrdinalIgnoreCase))
                            continue;

                        var br = tr.GetObject(id, OpenMode.ForRead, false) as BlockReference;
                        if (br == null) continue;

                        var btr = tr.GetObject(br.BlockTableRecord, OpenMode.ForRead, false) as BlockTableRecord;
                        if (btr == null) continue;

                        if (btr.IsFromExternalReference || btr.IsFromOverlayReference)
                        {
                            // XREF — recurse into its definition and queue any images we find,
                            // using the BlockReference transform to project them into the outer space.
                            var visited = new HashSet<ObjectId>();
                            int countBefore = _pendingXref.Count;
                            CollectImagesFromBlockDefForXrefs(
                                tr, db, doc, ed,
                                br.BlockTableRecord, br.BlockTransform,
                                spaceId, visited);
                            int countAfter = _pendingXref.Count;
                            if (countAfter > countBefore)
                            {
                                // Mark this XREF for detach now that we've harvested its images.
                                _xrefsToDetach.Add(br.BlockTableRecord);
                            }
                        }
                        else
                        {
                            // Regular block — preserve it. Just log if it contains an image so the user knows.
                            var visited = new HashSet<ObjectId>();
                            if (BlockDefContainsRasterImage(tr, br.BlockTableRecord, visited))
                            {
                                string btrName = string.Empty;
                                try { btrName = btr.Name ?? string.Empty; } catch { }
                                ed.WriteMessage($"\n[Skipped] Image inside block '{btrName}' — block preserved; embed images manually if needed.");
                            }
                        }
                    }
                    catch (Autodesk.AutoCAD.Runtime.Exception ex) when (ex.ErrorStatus == ErrorStatus.WasErased)
                    {
                        // Entity was erased while scanning; skip and continue processing.
                        continue;
                    }
                    catch (System.Exception ex)
                    {
                        ed.WriteMessage($"\n[Warning] Skipping candidate {id}: {ex.Message}");
                    }
                }
                tr.Commit();
            }
        }

        /// <summary>
        /// Preflight a single RasterImage and enqueue it as an ImagePlacementXref.
        /// If extraTransform is provided (image lives inside a block/XREF), the image's
        /// orientation is projected into world space via that transform.
        /// </summary>
        private static void TryQueueRasterImage(
            Transaction tr,
            Database db,
            Document doc,
            Editor ed,
            ObjectId imageId,
            ObjectId outerSpaceId,
            Matrix3d? extraTransform,
            bool skipOriginalErase)
        {
            var img = tr.GetObject(imageId, OpenMode.ForRead, false) as RasterImage;
            if (img == null || img.IsErased || img.ImageDefId.IsNull || !img.ImageDefId.IsValid || img.ImageDefId.IsErased)
                return;

            var def = tr.GetObject(img.ImageDefId, OpenMode.ForRead, false) as RasterImageDef;
            if (def == null || def.IsErased) return;

            string resolved = ResolveImagePath(db, def.SourceFileName);
            if (string.IsNullOrWhiteSpace(resolved) || !File.Exists(resolved))
            {
                string localAttempt = Path.Combine(Path.GetDirectoryName(doc.Name), Path.GetFileName(def.SourceFileName));
                if (File.Exists(localAttempt))
                {
                    resolved = localAttempt;
                }
                else
                {
                    ed.WriteMessage($"\n[Skipping] Missing image file: {def.SourceFileName}");
                    return;
                }
            }

            var cs = img.Orientation;
            Point3d worldOrigin = cs.Origin;
            Vector3d worldU = cs.Xaxis;
            Vector3d worldV = cs.Yaxis;

            if (extraTransform.HasValue)
            {
                var xform = extraTransform.Value;
                worldOrigin = worldOrigin.TransformBy(xform);
                worldU = worldU.TransformBy(xform);
                worldV = worldV.TransformBy(xform);
            }

            string safePath = resolved;
            try
            {
                double rotationDeg = Math.Atan2(worldU.Y, worldU.X) * (180.0 / Math.PI);
                string preflightPath = PreflightRasterForPpt(resolved, -rotationDeg);
                if (!string.IsNullOrEmpty(preflightPath))
                    safePath = preflightPath;
            }
            catch (System.Exception pex)
            {
                ed.WriteMessage($"\n[Warning] Preflight check failed for '{Path.GetFileName(resolved)}' (likely CMYK or locked). Attempting raw embed.");
                ed.WriteMessage($"\nDetails: {pex.Message}");
                safePath = resolved;
            }

            var placement = new ImagePlacementXref
            {
                Path = safePath,
                Pos = worldOrigin,
                U = worldU,
                V = worldV,
                OriginalEntityId = img.ObjectId,
                TargetBtrId = outerSpaceId,
                SkipOriginalErase = skipOriginalErase,
            };

            _pendingXref.Enqueue(placement);
            ed.WriteMessage($"\nQueued: {Path.GetFileName(safePath)}");
        }

        /// <summary>
        /// Walk a BlockTableRecord (usually an XREF definition) and queue any RasterImage
        /// entities found, accumulating BlockReference transforms so the image's orientation
        /// is expressed in the outer space's coordinate system. Visited BTRs are tracked to
        /// avoid infinite loops on self-referencing nests.
        /// </summary>
        private static void CollectImagesFromBlockDefForXrefs(
            Transaction tr,
            Database db,
            Document doc,
            Editor ed,
            ObjectId btrId,
            Matrix3d accumulatedTransform,
            ObjectId outerSpaceId,
            HashSet<ObjectId> visited)
        {
            if (btrId.IsNull || !btrId.IsValid || btrId.IsErased) return;
            if (!visited.Add(btrId)) return;

            BlockTableRecord btr;
            try
            {
                btr = tr.GetObject(btrId, OpenMode.ForRead, false) as BlockTableRecord;
            }
            catch
            {
                return;
            }
            if (btr == null) return;

            foreach (ObjectId childId in btr)
            {
                try
                {
                    if (!childId.IsValid || childId.IsErased) continue;

                    var dxf = childId.ObjectClass.DxfName;
                    if (dxf.Equals("IMAGE", StringComparison.OrdinalIgnoreCase))
                    {
                        TryQueueRasterImage(
                            tr, db, doc, ed,
                            childId, outerSpaceId,
                            extraTransform: accumulatedTransform,
                            skipOriginalErase: true);
                    }
                    else if (dxf.Equals("INSERT", StringComparison.OrdinalIgnoreCase))
                    {
                        var nestedRef = tr.GetObject(childId, OpenMode.ForRead, false) as BlockReference;
                        if (nestedRef == null) continue;
                        var nextTransform = accumulatedTransform * nestedRef.BlockTransform;
                        CollectImagesFromBlockDefForXrefs(
                            tr, db, doc, ed,
                            nestedRef.BlockTableRecord, nextTransform,
                            outerSpaceId, visited);
                    }
                }
                catch (Autodesk.AutoCAD.Runtime.Exception ex) when (ex.ErrorStatus == ErrorStatus.WasErased)
                {
                    continue;
                }
                catch (System.Exception ex)
                {
                    ed.WriteMessage($"\n[Warning] Skipping nested candidate {childId}: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Recursively check whether a BlockTableRecord (or any nested block reference within it)
        /// contains a RasterImage entity. Used to decide whether to log "image inside block".
        /// </summary>
        private static bool BlockDefContainsRasterImage(Transaction tr, ObjectId btrId, HashSet<ObjectId> visited)
        {
            if (btrId.IsNull || !btrId.IsValid || btrId.IsErased) return false;
            if (!visited.Add(btrId)) return false;

            BlockTableRecord btr;
            try
            {
                btr = tr.GetObject(btrId, OpenMode.ForRead, false) as BlockTableRecord;
            }
            catch
            {
                return false;
            }
            if (btr == null) return false;

            foreach (ObjectId childId in btr)
            {
                try
                {
                    if (!childId.IsValid || childId.IsErased) continue;
                    var dxf = childId.ObjectClass.DxfName;
                    if (dxf.Equals("IMAGE", StringComparison.OrdinalIgnoreCase))
                        return true;
                    if (dxf.Equals("INSERT", StringComparison.OrdinalIgnoreCase))
                    {
                        var nestedRef = tr.GetObject(childId, OpenMode.ForRead, false) as BlockReference;
                        if (nestedRef == null) continue;
                        if (BlockDefContainsRasterImage(tr, nestedRef.BlockTableRecord, visited))
                            return true;
                    }
                }
                catch
                {
                    continue;
                }
            }
            return false;
        }

        /// <summary>
        /// Scans ACAD_IMAGE_DICT for RasterImageDefs that are actually pointing to PDF files.
        /// A RasterImageDef pointing to a PDF causes "Error 1" and crashes XREF BIND.
        /// </summary>
        private static void RemoveInvalidRasterImages(Database db, Editor ed)
        {
            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForRead);
                    if (!nod.Contains("ACAD_IMAGE_DICT")) return;

                    var imageDict = (DBDictionary)tr.GetObject(nod.GetAt("ACAD_IMAGE_DICT"), OpenMode.ForWrite);
                    var defsToRemove = new List<ObjectId>();
                    var keysToRemove = new List<string>();

                    ed.WriteMessage("\nChecking for invalid raster images (mismatched file types)...");

                    foreach (DBDictionaryEntry entry in imageDict)
                    {
                        var def = tr.GetObject(entry.Value, OpenMode.ForRead) as RasterImageDef;
                        if (def == null) continue;

                        string rawPath = def.SourceFileName;
                        string resolvedPath = ResolveImagePath(db, rawPath);

                        bool isInvalid = false;

                        if (string.IsNullOrEmpty(resolvedPath) || !File.Exists(resolvedPath))
                        {
                            // Optionally remove missing files too, though they usually don't crash Bind like corrupted ones do.
                            // isInvalid = true; 
                        }
                        else
                        {
                            // Check 1: Extension Mismatch (Explicitly pointing to .pdf)
                            if (Path.GetExtension(resolvedPath).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
                            {
                                ed.WriteMessage($"\n[Detected] Image Definition pointing to PDF file: {Path.GetFileName(resolvedPath)}");
                                isInvalid = true;
                            }
                            // Check 2: Header Mismatch (File is named .png but contains PDF data)
                            else
                            {
                                try
                                {
                                    using (var fs = File.OpenRead(resolvedPath))
                                    {
                                        if (fs.Length > 4)
                                        {
                                            byte[] buffer = new byte[4];
                                            fs.Read(buffer, 0, 4);
                                            string header = System.Text.Encoding.ASCII.GetString(buffer);

                                            // Check for PDF Magic Number: %PDF
                                            if (header.StartsWith("%PDF"))
                                            {
                                                ed.WriteMessage($"\n[Detected] File is a PDF masquerading as an image: {Path.GetFileName(resolvedPath)}");
                                                isInvalid = true;
                                            }
                                        }
                                    }
                                }
                                catch
                                {
                                    // If we can't read the file, it might be corrupt anyway
                                    ed.WriteMessage($"\n[Warning] Could not read file header for: {Path.GetFileName(resolvedPath)}");
                                }
                            }
                        }

                        if (isInvalid)
                        {
                            defsToRemove.Add(def.ObjectId);
                            keysToRemove.Add(entry.Key);
                        }
                    }

                    if (defsToRemove.Count > 0)
                    {
                        // 1. Remove from Dictionary
                        foreach (string key in keysToRemove)
                        {
                            try { imageDict.Remove(key); } catch { }
                        }

                        // 2. Erase the Definition Object
                        int count = 0;
                        foreach (ObjectId id in defsToRemove)
                        {
                            try
                            {
                                var obj = tr.GetObject(id, OpenMode.ForWrite);
                                obj.Erase();
                                count++;
                            }
                            catch { }
                        }

                        // 3. (Optional) Force a Regen to clear the frames immediately
                        ed.WriteMessage($"\nRemoved {count} invalid image definition(s).");
                    }

                    tr.Commit();
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nWarning: Error while sanitizing image dictionary: {ex.Message}");
            }
        }

        private class ImagePlacementXref
        {
            public string Path;
            public Point3d Pos;
            public Vector3d U;
            public Vector3d V;
            public ObjectId OriginalEntityId;
            public ObjectId TargetBtrId;
            public bool SkipOriginalErase = false;
        }

        private static readonly Queue<ImagePlacementXref> _pendingXref = new Queue<ImagePlacementXref>();
        private static ImagePlacementXref _activePlacementXref = null;

        private static void AttachHandlersForXrefs(Database db, Document doc)
        {
            if (_handlersAttached) return; // reuse shared flags to avoid double-hook
            db.ObjectAppended += Db_ObjectAppended;
            doc.CommandWillStart += Doc_CommandWillStart_Xref;
            doc.CommandEnded += Doc_CommandEnded_Xref;
            _handlersAttached = true;
        }

        private static void DetachHandlersForXrefs(Database db, Document doc)
        {
            if (!_handlersAttached) return;
            try { db.ObjectAppended -= Db_ObjectAppended; } catch { }
            try { doc.CommandWillStart -= Doc_CommandWillStart_Xref; } catch { }
            try { doc.CommandEnded -= Doc_CommandEnded_Xref; } catch { }

            if (_pastePointHandlerAttached)
            {
                try { AutoCADApp.Idle -= Application_OnIdleSendPastePoint; } catch { }
                _pastePointHandlerAttached = false;
            }

            _activePlacementXref = null;
            _activePasteDocument = null;
            _waitingForPasteStart = false;
            _handlersAttached = false;
        }

        private static void Doc_CommandWillStart_Xref(object sender, CommandEventArgs e)
        {
            if (!string.Equals(e.GlobalCommandName, "PASTECLIP", StringComparison.OrdinalIgnoreCase))
                return;

            if (!_waitingForPasteStart || _activePlacementXref == null || _pastePointHandlerAttached)
                return;

            _activePasteDocument ??= AutoCADApp.DocumentManager.MdiActiveDocument;
            AutoCADApp.Idle += Application_OnIdleSendPastePoint_Xref;
            _pastePointHandlerAttached = true;
        }

        private static void Application_OnIdleSendPastePoint_Xref(object sender, EventArgs e)
        {
            try
            {
                AutoCADApp.Idle -= Application_OnIdleSendPastePoint_Xref;
                _pastePointHandlerAttached = false;

                var doc = _activePasteDocument ?? AutoCADApp.DocumentManager.MdiActiveDocument;
                var placement = _activePlacementXref;
                if (doc == null || placement == null) return;
                if (!string.Equals(doc.CommandInProgress, "PASTECLIP", StringComparison.OrdinalIgnoreCase)) return;

                string x = placement.Pos.X.ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
                string y = placement.Pos.Y.ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
                doc.SendStringToExecute($"{x},{y}\n", true, false, false);
            }
            finally
            {
                _waitingForPasteStart = false;
            }
        }

        private static void Doc_CommandEnded_Xref(object sender, CommandEventArgs e)
        {
            if (!_isEmbeddingProcessActive ||
                !string.Equals(e.GlobalCommandName, "PASTECLIP", StringComparison.OrdinalIgnoreCase))
                return;

            var doc = AutoCADApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            var db = doc.Database;
            var ed = doc.Editor;

            _waitingForPasteStart = false;
            if (_pastePointHandlerAttached)
            {
                try { AutoCADApp.Idle -= Application_OnIdleSendPastePoint_Xref; } catch { }
                _pastePointHandlerAttached = false;
            }

            if (_pendingXref.Count == 0 && _activePlacementXref == null)
                return;

            if (_lastPastedOle.IsNull)
            {
                ed.WriteMessage("\nSkipping an item because no OLE object was created.");
                if (_pendingXref.Count > 0) _pendingXref.Dequeue();
                _activePlacementXref = null;

                if (_pendingXref.Count > 0)
                    ProcessNextPasteForXrefs(doc, ed);
                else
                    FinishEmbeddingRun(doc, ed, db);

                return;
            }

            var target = _pendingXref.Count > 0 ? _pendingXref.Dequeue() : _activePlacementXref;
            if (target == null)
            {
                ed.WriteMessage("\nError: Could not retrieve active image placement. Aborting.");
                FinishEmbeddingRun(doc, ed, db);
                return;
            }
            _activePlacementXref = null;

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var ole = tr.GetObject(_lastPastedOle, OpenMode.ForWrite) as Ole2Frame;

                if (ole != null)
                {
                    try
                    {
                        ApplyXrefPlacementTransform_Legacy(tr, ed, ole, target);
                        ProtectEmbeddedOle(ole.ObjectId);
                    }
                    catch (System.Exception ex)
                    {
                        ed.WriteMessage($"\nFailed to transform pasted OLE: {ex.Message}");
                    }
                }

                // Erase original raster and mark its def for purge — except when the
                // image was sourced from inside an XREF. In that case the original entity
                // lives in the XREF's BTR; we must not modify it (and the XREF will be
                // detached after embedding, taking the image with it).
                if (!target.SkipOriginalErase)
                {
                    try
                    {
                        var originalEnt = tr.GetObject(target.OriginalEntityId, OpenMode.ForWrite, false) as Entity;
                        if (originalEnt != null)
                        {
                            if (originalEnt is RasterImage imgEnt && !imgEnt.ImageDefId.IsNull)
                                _imageDefsToPurge.Add(imgEnt.ImageDefId);

                            originalEnt.Erase();
                        }
                    }
                    catch { }
                }

                tr.Commit();
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();
            System.Threading.Thread.Sleep(50);

            if (_pendingXref.Count > 0)
            {
                ProcessNextPasteForXrefs(doc, ed);
            }
            else
            {
                _finalPastedOleForZoom = _lastPastedOle;
                FinishEmbeddingRun(doc, ed, db);
            }

            _lastPastedOle = ObjectId.Null;
        }

        /// <summary>
        /// Apply the legacy XREF-style final transform:
        /// Maps the PASTECLIP OLE extents into the oriented rectangle defined by U/V.
        /// Uses scale + translate (no extra rotation; image was pre-rotated).
        /// </summary>
        private static void ApplyXrefPlacementTransform_Legacy(
            Transaction tr,
            Editor ed,
            Ole2Frame ole,
            ImagePlacementXref target)
        {
            var ext = ole.GeometricExtents;
            Point3d oleOrigin = ext.MinPoint;
            double oleWidth = Math.Max(1e-8, ext.MaxPoint.X - ext.MinPoint.X);
            double oleHeight = Math.Max(1e-8, ext.MaxPoint.Y - ext.MinPoint.Y);

            if (oleWidth < 1e-8 || oleHeight < 1e-8)
            {
                ed.WriteMessage("\nSkipping XREF transform: invalid OLE size.");
                ole.Erase();
                return;
            }

            // Compute axis-aligned bounding box of target oriented quad
            Point3d p0 = target.Pos;
            Point3d p1 = target.Pos + target.U;
            Point3d p2 = target.Pos + target.U + target.V;
            Point3d p3 = target.Pos + target.V;

            double minX = Math.Min(Math.Min(p0.X, p1.X), Math.Min(p2.X, p3.X));
            double minY = Math.Min(Math.Min(p0.Y, p1.Y), Math.Min(p2.Y, p3.Y));
            double maxX = Math.Max(Math.Max(p0.X, p1.X), Math.Max(p2.X, p3.X));
            double maxY = Math.Max(Math.Max(p0.Y, p1.Y), Math.Max(p2.Y, p3.Y));

            double targetWidth = maxX - minX;
            double targetHeight = maxY - minY;
            if (targetWidth < 1e-8 || targetHeight < 1e-8)
            {
                ed.WriteMessage("\nSkipping XREF transform: invalid target rectangle.");
                ole.Erase();
                return;
            }

            Point3d targetMin = new Point3d(minX, minY, p0.Z);

            double scaleX = targetWidth / oleWidth;
            double scaleY = targetHeight / oleHeight;

            // Build transform: translate to origin -> scale -> translate to targetMin
            Matrix3d toOrigin = Matrix3d.Displacement(oleOrigin.GetAsVector().Negate());
            double[] scaleData =
            {
                scaleX, 0,      0, 0,
                0,      scaleY, 0, 0,
                0,      0,      1, 0,
                0,      0,      0, 1
            };
            Matrix3d scale = new Matrix3d(scaleData);
            Matrix3d toTarget = Matrix3d.Displacement(targetMin.GetAsVector());

            ole.TransformBy(toTarget * scale * toOrigin);

            try { ole.Layer = "0"; } catch { }

            // Try to move above original entity draw order (if same owner)
            try
            {
                if (!target.OriginalEntityId.IsNull)
                {
                    var origEnt = tr.GetObject(target.OriginalEntityId, OpenMode.ForRead, false) as Entity;
                    if (origEnt != null && !origEnt.IsErased)
                    {
                        var btr = tr.GetObject(ole.OwnerId, OpenMode.ForWrite) as BlockTableRecord;
                        if (btr != null && btr.DrawOrderTableId.IsValid && origEnt.OwnerId == btr.ObjectId)
                        {
                            var dot = tr.GetObject(btr.DrawOrderTableId, OpenMode.ForWrite) as DrawOrderTable;
                            if (dot != null)
                            {
                                var ids = new ObjectIdCollection(new[] { ole.ObjectId });
                                dot.MoveAbove(ids, origEnt.ObjectId);
                            }
                        }
                    }
                }
            }
            catch (System.Exception exOrder)
            {
                ed.WriteMessage($"\nWarning: Could not adjust draw order (XREF): {exOrder.Message}");
            }
        }

        /// <summary>
        /// XREF-specific paste scheduler: chooses layout, prepares clipboard, triggers PASTECLIP.
        /// </summary>
        private static void ProcessNextPasteForXrefs(Document doc, Editor ed)
        {
            if (!_isEmbeddingProcessActive || _pendingXref.Count == 0)
            {
                if (_isEmbeddingProcessActive)
                    FinishEmbeddingRun(doc, ed, doc.Database);
                return;
            }

            var target = _pendingXref.Peek();
            var db = doc.Database;
            string targetLayoutName = GetLayoutNameFromBtrId(db, target.TargetBtrId);
            if (string.IsNullOrEmpty(targetLayoutName))
            {
                _pendingXref.Dequeue();
                ProcessNextPasteForXrefs(doc, ed);
                return;
            }

            if (!PrepareClipboardWithImageShared(target.Path, ed))
            {
                _pendingXref.Dequeue();
                ProcessNextPasteForXrefs(doc, ed);
                return;
            }

            StartOleTextSizeDialogCloser(120);
            _activePlacementXref = target;
            _activePasteDocument = doc;
            _waitingForPasteStart = true;

            if (_pastePointHandlerAttached)
            {
                try { AutoCADApp.Idle -= Application_OnIdleSendPastePoint_Xref; } catch { }
                _pastePointHandlerAttached = false;
            }

            string cmd = $"_.-LAYOUT S \"{targetLayoutName}\"\n_.PASTECLIP\n";
            ed.WriteMessage($"\nActivating layout '{targetLayoutName}' for pasting...");
            doc.SendStringToExecute(cmd, true, false, false);
        }

        /// <summary>
        /// Prepare clipboard for XREF: uses shared PPT helper but only needs path.
        /// This wraps the shared ImagePlacement-based method for compatibility.
        /// </summary>
        private static bool PrepareClipboardWithImageShared(string imagePath, Editor ed)
        {
            var placement = new ImagePlacement
            {
                Path = imagePath
            };
            return PrepareClipboardWithImageShared(placement, ed);
        }


        /// <summary>
        /// XREF-specific attempt to find title block extents for zoom (unchanged).
        /// </summary>
        private static bool TryGetTitleBlockOutlinePointsForEmbed(Database db, out Point3d[] poly)
        {
            poly = null;
            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var lm = LayoutManager.Current;
                    if (lm == null) return false;

                    var layId = lm.GetLayoutId(lm.CurrentLayout);
                    var layout = (Layout)tr.GetObject(layId, OpenMode.ForRead);
                    var psBtr = (BlockTableRecord)tr.GetObject(layout.BlockTableRecordId, OpenMode.ForRead);

                    string[] hints = { "x-tb", "title", "tblock", "border", "sheet" };
                    BlockReference best = null;
                    double bestArea = 0;

                    foreach (ObjectId id in psBtr)
                    {
                        var br = tr.GetObject(id, OpenMode.ForRead) as BlockReference;
                        if (br == null) continue;

                        string name = null;
                        try
                        {
                            if (br.IsDynamicBlock)
                            {
                                var dyn = (BlockTableRecord)tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead);
                                name = dyn?.Name;
                            }
                            else
                            {
                                var btr = (BlockTableRecord)tr.GetObject(br.BlockTableRecord, OpenMode.ForRead);
                                name = btr?.Name;
                            }
                        }
                        catch { }

                        if (string.IsNullOrEmpty(name)) continue;

                        var lname = name.ToLowerInvariant();
                        bool matches = false;
                        foreach (var h in hints)
                        {
                            if (lname.Contains(h))
                            {
                                matches = true;
                                break;
                            }
                        }
                        if (!matches) continue;

                        Extents3d ext;
                        try { ext = br.GeometricExtents; }
                        catch { continue; }

                        double area = Math.Abs((ext.MaxPoint.X - ext.MinPoint.X) *
                                               (ext.MaxPoint.Y - ext.MinPoint.Y));
                        if (area > bestArea)
                        {
                            best = br;
                            bestArea = area;
                        }
                    }

                    if (best != null)
                    {
                        var ex = best.GeometricExtents;
                        var pmin = ex.MinPoint;
                        var pmax = ex.MaxPoint;
                        poly = new[]
                        {
                            new Point3d(pmin.X, pmin.Y, 0),
                            new Point3d(pmax.X, pmin.Y, 0),
                            new Point3d(pmax.X, pmax.Y, 0),
                            new Point3d(pmin.X, pmax.Y, 0)
                        };
                        return true;
                    }

                    var dbMin = db.Pextmin;
                    var dbMax = db.Pextmax;
                    poly = new[]
                    {
                        new Point3d(dbMin.X, dbMin.Y, 0),
                        new Point3d(dbMax.X, dbMin.Y, 0),
                        new Point3d(dbMax.X, dbMax.Y, 0),
                        new Point3d(dbMin.X, dbMax.Y, 0)
                    };
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }

        private static void ZoomToTitleBlockForEmbed(Editor ed, Point3d[] poly)
        {
            if (ed == null || poly == null || poly.Length < 2) return;

            try
            {
                var ext = new Extents3d(poly[0], poly[1]);
                for (int i = 2; i < poly.Length; i++)
                    ext.AddPoint(poly[i]);

                double margin = Math.Max(ext.MaxPoint.X - ext.MinPoint.X,
                                         ext.MaxPoint.Y - ext.MinPoint.Y) * 0.05;

                var pMin = new Point3d(ext.MinPoint.X - margin, ext.MinPoint.Y - margin, 0);
                var pMax = new Point3d(ext.MaxPoint.X + margin, ext.MaxPoint.Y + margin, 0);

                using (var view = ed.GetCurrentView())
                {
                    view.Width = pMax.X - pMin.X;
                    view.Height = pMax.Y - pMin.Y;
                    view.CenterPoint =
                        new Point2d((pMin.X + pMax.X) / 2.0, (pMin.Y + pMax.Y) / 2.0);
                    ed.SetCurrentView(view);
                }
                ed.Regen();
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nError during zoom: {ex.Message}");
            }
        }

        private static Point2d? GetPdfPageSizeInches(string pdfFilePath, int pageNumber)
        {
            if (string.IsNullOrEmpty(pdfFilePath) || !File.Exists(pdfFilePath) || pageNumber <= 0)
            {
                return null;
            }

            try
            {
                using (var pdf = new PdfDocument())
                {
                    pdf.LoadFromFile(pdfFilePath);

                    if (pageNumber > pdf.Pages.Count)
                    {
                        return null; // Page number is out of range
                    }

                    var page = pdf.Pages[pageNumber - 1]; // Spire.Pdf is 0-indexed
                    var sizeInPoints = page.Size;

                    var unitConverter = new PdfUnitConvertor();
                    float widthInches = unitConverter.ConvertUnits(sizeInPoints.Width, PdfGraphicsUnit.Point, PdfGraphicsUnit.Inch);
                    float heightInches = unitConverter.ConvertUnits(sizeInPoints.Height, PdfGraphicsUnit.Point, PdfGraphicsUnit.Inch);

                    return new Point2d(widthInches, heightInches);
                }
            }
            catch (System.Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[GetPdfPageSizeInches] {pdfFilePath} page {pageNumber}: {ex.GetType().Name}: {ex.Message}");
                return null;
            }
        }
    }
}
