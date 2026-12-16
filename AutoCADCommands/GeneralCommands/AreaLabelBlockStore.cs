using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ElectricalCommands
{
  internal static class AreaLabelBlockStore
  {
    internal const string LockedLayerName = "ACIES_AREALABEL_LOCKED";
    private const string BlockPrefix = "ACIES_AREALABEL_";
    private const string BlockMarker = "ACIES_AREALABEL_BLOCK";

    internal static bool IsRoomBlock(Entity entity, Transaction transaction)
    {
      if (!(entity is BlockReference reference) ||
          !RoomBoundaryMetadataStore.TryRead(reference, transaction, out _)) return false;
      var definition = transaction.GetObject(reference.BlockTableRecord, OpenMode.ForRead) as BlockTableRecord;
      if (definition == null || definition.IsFromExternalReference || definition.ExtensionDictionary.IsNull) return false;
      var dictionary = transaction.GetObject(definition.ExtensionDictionary, OpenMode.ForRead) as DBDictionary;
      if (dictionary == null || !dictionary.Contains(BlockMarker)) return false;
      var marker = transaction.GetObject(dictionary.GetAt(BlockMarker), OpenMode.ForRead) as Xrecord;
      using (ResultBuffer data = marker?.Data)
      {
        TypedValue[] values = data?.AsArray();
        return values != null && values.Length == 1 && values[0].Value is int version && version == 1;
      }
    }

    // Caller owns the returned world-space copy. UI rows always identify the
    // top-level entity, so highlights, zooming and copied blocks work naturally.
    internal static Polyline ReadBoundary(Entity entity, Transaction transaction)
    {
      if (entity is Polyline polyline) return (Polyline)polyline.Clone();
      if (!IsRoomBlock(entity, transaction)) return null;
      var reference = (BlockReference)entity;
      var definition = (BlockTableRecord)transaction.GetObject(reference.BlockTableRecord, OpenMode.ForRead);
      foreach (ObjectId id in definition)
      {
        if (!(transaction.GetObject(id, OpenMode.ForRead) is Polyline boundary)) continue;
        var result = (Polyline)boundary.Clone();
        try { result.TransformBy(reference.BlockTransform); }
        catch { result.Dispose(); throw; }
        return result;
      }
      return null;
    }

    internal static IEnumerable<ObjectId> FindRoomBlocks(Database db, Transaction transaction)
    {
      var blocks = (BlockTable)transaction.GetObject(db.BlockTableId, OpenMode.ForRead);
      foreach (ObjectId id in blocks)
      {
        var space = (BlockTableRecord)transaction.GetObject(id, OpenMode.ForRead);
        if (!space.IsLayout) continue;
        foreach (ObjectId entityId in space)
        {
          var entity = transaction.GetObject(entityId, OpenMode.ForRead) as Entity;
          if (IsRoomBlock(entity, transaction)) yield return entityId;
        }
      }
    }

    internal static ObjectId Save(
      Database db, Transaction transaction, Entity source, Polyline worldBoundary,
      RoomBoundaryMetadataStore.RoomMetadata metadata, AreaLabelGeometry geometry)
    {
      var layers = (LayerTable)transaction.GetObject(db.LayerTableId, OpenMode.ForRead);
      ObjectId layerId;
      if (layers.Has(LockedLayerName)) layerId = layers[LockedLayerName];
      else
      {
        layers.UpgradeOpen();
        var layer = new LayerTableRecord { Name = LockedLayerName };
        layerId = layers.Add(layer);
        transaction.AddNewlyCreatedDBObject(layer, true);
      }
      var lockedLayer = (LayerTableRecord)transaction.GetObject(layerId, OpenMode.ForWrite);
      lockedLayer.IsLocked = true;

      var blocks = (BlockTable)transaction.GetObject(db.BlockTableId, OpenMode.ForWrite);
      var definition = new BlockTableRecord
      {
        Name = BlockPrefix + Guid.NewGuid().ToString("N"),
        Origin = Point3d.Origin,
        Explodable = false,
        BlockScaling = BlockScaling.Uniform,
      };
      ObjectId definitionId = blocks.Add(definition);
      transaction.AddNewlyCreatedDBObject(definition, true);
      definition.CreateExtensionDictionary();
      var dictionary = (DBDictionary)transaction.GetObject(definition.ExtensionDictionary, OpenMode.ForWrite);
      using (var data = new ResultBuffer(new TypedValue((int)DxfCode.Int32, 1)))
      {
        var marker = new Xrecord { Data = data };
        dictionary.SetAt(BlockMarker, marker);
        transaction.AddNewlyCreatedDBObject(marker, true);
      }
      Vector3d displacement = geometry.Center - Point3d.Origin;
      var boundary = (Polyline)worldBoundary.Clone();
      boundary.TransformBy(Matrix3d.Displacement(-displacement));
      definition.AppendEntity(boundary);
      transaction.AddNewlyCreatedDBObject(boundary, true);
      RoomBoundaryMetadataStore.Write(boundary, transaction, metadata);

      var label = new MText();
      label.SetDatabaseDefaults(db);
      label.LayerId = db.LayerZero;
      label.TextStyleId = db.Textstyle;
      label.Attachment = AttachmentPoint.MiddleCenter;
      label.Width = 0;
      label.TextHeight = 1;
      label.Contents = "\\pxqc;" + Escape(metadata.Name) + "\\P" +
        metadata.SquareFeet.ToString("0.##", CultureInfo.InvariantCulture) + " SQ FT";
      definition.AppendEntity(label);
      transaction.AddNewlyCreatedDBObject(label, true);

      // A padded enclosing circle keeps the *whole* text rectangle inside,
      // including across concave notches and real (not chorded) arc segments.
      double desiredHeight = db.Textsize > 0 ? db.Textsize : 6;
      FitLabel(label, desiredHeight, geometry.Clearance);
      label.Location = Point3d.Origin;
      // Center the measured rectangle rather than relying on font metrics.
      Extents3d extents = label.GeometricExtents;
      label.TransformBy(Matrix3d.Displacement(Point3d.Origin - new Point3d(
        (extents.MinPoint.X + extents.MaxPoint.X) / 2,
        (extents.MinPoint.Y + extents.MaxPoint.Y) / 2,
        (extents.MinPoint.Z + extents.MaxPoint.Z) / 2)));
      label.TransformBy(Matrix3d.PlaneToWorld(worldBoundary.Normal));

      BlockReference reference;
      ObjectId oldDefinitionId = ObjectId.Null;
      if (IsRoomBlock(source, transaction))
      {
        // Use a fresh definition per reference so editing a copied room never
        // changes its sibling. Keep the reference handle stable on later saves.
        reference = (BlockReference)transaction.GetObject(source.ObjectId, OpenMode.ForWrite, false, true);
        oldDefinitionId = reference.BlockTableRecord;
        reference.BlockTableRecord = definitionId;
        reference.Normal = Vector3d.ZAxis;
        reference.Rotation = 0;
        reference.ScaleFactors = new Scale3d(1);
        reference.Position = geometry.Center;
      }
      else
      {
        var space = (BlockTableRecord)transaction.GetObject(source.OwnerId, OpenMode.ForWrite);
        reference = new BlockReference(geometry.Center, definitionId);
        reference.SetDatabaseDefaults(db);
        space.AppendEntity(reference);
        transaction.AddNewlyCreatedDBObject(reference, true);
        var original = (Entity)transaction.GetObject(source.ObjectId, OpenMode.ForWrite, false, true);
        original.Erase();
      }
      reference.LayerId = layerId;
      RoomBoundaryMetadataStore.Write(reference, transaction, metadata);
      EraseUnusedDefinition(oldDefinitionId, transaction);
      return reference.ObjectId;
    }

    private static void FitLabel(MText label, double desiredHeight, double clearance)
    {
      for (int attempt = 0; attempt < 5; attempt++)
      {
        Extents3d e = label.GeometricExtents;
        double radius = e.MinPoint.DistanceTo(e.MaxPoint) / 2;
        if (radius <= 0 || double.IsNaN(radius) || double.IsInfinity(radius))
          throw new InvalidOperationException("The room label could not be measured.");
        double scale = Math.Min(desiredHeight / label.TextHeight, clearance * 0.85 / radius);
        if (attempt > 0 && radius <= clearance * 0.9) return;
        label.TextHeight *= scale;
      }
      if (label.GeometricExtents.MinPoint.DistanceTo(label.GeometricExtents.MaxPoint) / 2 > clearance * 0.9)
        throw new InvalidOperationException("The room label could not be fitted inside its boundary.");
    }

    private static string Escape(string text) => (text ?? string.Empty)
      .Replace("\\", "\\\\").Replace("{", "\\{").Replace("}", "\\}")
      .Replace("%", "\\U+0025");

    internal static void Remove(Entity source, Transaction transaction)
    {
      if (!IsRoomBlock(source, transaction))
      {
        RoomBoundaryMetadataStore.Remove(source, transaction);
        return;
      }
      using (Polyline boundary = ReadBoundary(source, transaction))
      {
        if (boundary == null) throw new InvalidOperationException("The room block has no boundary.");
        var space = (BlockTableRecord)transaction.GetObject(source.OwnerId, OpenMode.ForWrite);
        var restored = (Polyline)boundary.Clone();
        space.AppendEntity(restored);
        transaction.AddNewlyCreatedDBObject(restored, true);
        RoomBoundaryMetadataStore.Remove(restored, transaction);
      }
      var reference = (Entity)transaction.GetObject(source.ObjectId, OpenMode.ForWrite, false, true);
      ObjectId definitionId = ((BlockReference)reference).BlockTableRecord;
      reference.Erase();
      EraseUnusedDefinition(definitionId, transaction);
    }

    private static void EraseUnusedDefinition(ObjectId id, Transaction transaction)
    {
      if (id.IsNull || id.IsErased) return;
      var definition = (BlockTableRecord)transaction.GetObject(id, OpenMode.ForRead);
      if (definition.GetBlockReferenceIds(true, true).Cast<ObjectId>().Any(r => !r.IsErased)) return;
      definition.UpgradeOpen();
      definition.Erase();
    }
  }
}
