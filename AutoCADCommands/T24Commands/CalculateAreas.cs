using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using AcApplication = Autodesk.AutoCAD.ApplicationServices.Application;

namespace ElectricalCommands
{
  public partial class GeneralCommands
  {
    [CommandMethod("AREALABEL", CommandFlags.UsePickSet)]
    public void AREACALCULATOR()
    {
      var (doc, db, ed) = Globals.GetGlobals();

      try
      {
        List<AreaLabelRoomItem> roomItems = LoadSavedAreaLabelRooms(
          db,
          ed,
          out Point3d? existingBasePoint);

        HashSet<ObjectId> existingIds = new HashSet<ObjectId>(
          roomItems.Select(r => r.ObjectId));
        HashSet<string> existingHandles = new HashSet<string>(
          roomItems.Select(r => r.SourceHandle),
          StringComparer.OrdinalIgnoreCase);

        SelectionSet selectionSet = null;
        PromptSelectionResult selectionResult = ed.SelectImplied();
        if (selectionResult.Status == PromptStatus.OK &&
            selectionResult.Value != null &&
            selectionResult.Value.Count > 0)
        {
          selectionSet = selectionResult.Value;
        }
        else if (roomItems.Count == 0)
        {
          // Rooms already saved go straight to the review window, where
          // more polylines can be added and the base point changed.
          PromptSelectionOptions options = new PromptSelectionOptions
          {
            MessageForAdding = "\nSelect room polylines: ",
            AllowDuplicates = false,
            RejectObjectsOnLockedLayers = false,
          };
          SelectionFilter filter = new SelectionFilter(
            new[]
            {
              new TypedValue((int)DxfCode.Start, "LWPOLYLINE,INSERT"),
            });

          selectionResult = ed.GetSelection(options, filter);
          if (selectionResult.Status == PromptStatus.OK &&
              selectionResult.Value != null &&
              selectionResult.Value.Count > 0)
          {
            selectionSet = selectionResult.Value;
          }
          else
          {
            return;
          }
        }

        if (selectionSet != null)
        {
          using (Transaction transaction =
            db.TransactionManager.StartOpenCloseTransaction())
          {
            foreach (ObjectId objectId in selectionSet.GetObjectIds())
            {
              if (objectId.IsNull || !objectId.IsValid || objectId.IsErased)
              {
                continue;
              }

              if (existingIds.Contains(objectId))
              {
                continue;
              }

              Entity source = transaction.GetObject(objectId, OpenMode.ForRead, false) as Entity;
              using Polyline polyline = AreaLabelBlockStore.ReadBoundary(source, transaction);
              if (polyline == null)
              {
                ed.WriteMessage(
                  $"\nIgnored selected object {objectId.Handle}; it is not a " +
                  "room polyline or AREALABEL block.");
                continue;
              }
              if (polyline.NumberOfVertices < 3)
              {
                ed.WriteMessage(
                  $"\nIgnored polyline {polyline.Handle}; room boundaries must " +
                  "contain at least three vertices.");
                continue;
              }

              string handleStr = source.Handle.ToString();
              if (existingHandles.Contains(handleStr))
              {
                continue;
              }

              double squareFeet = polyline.Area / 144.0;
              int roomNumber = roomItems.Count + 1;
              string defaultName = $"Polyline {roomNumber}";
              string roomName = defaultName;
              string group = string.Empty;

              if (RoomBoundaryMetadataStore.TryRead(
                source,
                transaction,
                out var existingMetadata) &&
                !string.IsNullOrWhiteSpace(existingMetadata.Name))
              {
                roomName = existingMetadata.Name;
                group = existingMetadata.Group;
              }

              roomItems.Add(new AreaLabelRoomItem
              {
                ObjectId = objectId,
                SourceLabel = defaultName,
                SourceHandle = handleStr,
                DefaultRoomName = defaultName,
                RoomName = roomName,
                SquareFeet = squareFeet,
                PerimeterFeet = CalculateAreaLabelPerimeterFeet(polyline),
                Group = group,
              });
              existingIds.Add(objectId);
              existingHandles.Add(handleStr);
            }
          }
        }

        if (roomItems.Count == 0)
        {
          ed.WriteMessage(
            "\nAREALABEL requires at least one polyline with three " +
            "or more vertices.");
          return;
        }

        // Remove PickFirst grips so the naming window can show clear,
        // individually highlighted boundaries.
        ObjectId[] initiallySelectedIds = selectionSet?.GetObjectIds() ?? new ObjectId[0];
        ed.SetImpliedSelection(new ObjectId[0]);
        List<ObjectId> highlightedBoundaryIds = new List<ObjectId>();
        string drawingDirectory = null;
        try
        {
          if (!string.IsNullOrWhiteSpace(db.Filename))
          {
            drawingDirectory = System.IO.Path.GetDirectoryName(db.Filename);
          }
        }
        catch
        {
          // Ignore drawing path resolution exceptions
        }

        RoomNamingWindow namingWindow = new RoomNamingWindow(
          roomItems,
          drawingDirectory,
          ed,
          db,
          existingBasePoint);
        namingWindow.InitialSelection = new HashSet<ObjectId>(initiallySelectedIds);

        namingWindow.SelectedBoundariesChanged += selectedIds =>
        {
          foreach (ObjectId id in highlightedBoundaryIds)
          {
            SetAreaLabelBoundaryHighlight(db, id, false);
          }

          highlightedBoundaryIds = selectedIds?
            .Where(id => !id.IsNull && id.IsValid && !id.IsErased)
            .ToList() ?? new List<ObjectId>();

          foreach (ObjectId id in highlightedBoundaryIds)
          {
            SetAreaLabelBoundaryHighlight(db, id, true);
          }
        };

        bool? accepted;
        try
        {
          accepted = AcApplication.ShowModalWindow(namingWindow);
        }
        finally
        {
          foreach (ObjectId id in highlightedBoundaryIds)
          {
            SetAreaLabelBoundaryHighlight(db, id, false);
          }
        }

        if (accepted != true)
        {
          ed.WriteMessage("\nAREALABEL room naming canceled.");
          return;
        }

        // The saved base point (or one picked in the window) is reused; the
        // prompt only appears when the drawing has never had one.
        Point3d basePoint;
        if (namingWindow.BasePoint.HasValue)
        {
          basePoint = namingWindow.BasePoint.Value;
        }
        else
        {
          PromptPointResult basePointResult = ed.GetPoint(
            new PromptPointOptions(
              "\nSpecify the common base point for the saved room boundaries: "));
          if (basePointResult.Status != PromptStatus.OK)
          {
            ed.WriteMessage("\nAREALABEL canceled before room data was saved.");
            return;
          }
          basePoint = basePointResult.Value.TransformBy(
            ed.CurrentUserCoordinateSystem);
        }

        List<ElectricalDrawingSettingsStore.RoomBoundarySetting> savedRooms =
          new List<ElectricalDrawingSettingsStore.RoomBoundarySetting>();

        using (Transaction transaction =
          doc.TransactionManager.StartTransaction())
        {
          // All entity, label and settings changes commit together, including
          // releasing removed blocks back to their original boundary polylines.
          foreach (ObjectId removedId in namingWindow.RemovedObjectIds)
          {
            if (removedId.IsNull || !removedId.IsValid || removedId.IsErased) continue;
            var removed = transaction.GetObject(removedId, OpenMode.ForRead) as Entity;
            AreaLabelBlockStore.Remove(removed, transaction);
          }

          foreach (AreaLabelRoomItem roomItem in namingWindow.Rooms)
          {
            var source = transaction.GetObject(roomItem.ObjectId, OpenMode.ForRead) as Entity;
            using (Polyline polyline = AreaLabelBlockStore.ReadBoundary(source, transaction))
            {
              if (polyline == null || polyline.NumberOfVertices < 3)
                throw new InvalidOperationException($"Room boundary {roomItem.SourceHandle} is no longer valid.");
              using (var geometry = new AreaLabelGeometry(polyline))
              {
                roomItem.SquareFeet = polyline.Area / 144.0;
                Point2d relativeLocation = new Point2d(
                  geometry.Center.X - basePoint.X, geometry.Center.Y - basePoint.Y);
                var metadata = new RoomBoundaryMetadataStore.RoomMetadata
                {
                  Name = roomItem.RoomName,
                  SquareFeet = roomItem.SquareFeet,
                  BasePoint = basePoint,
                  RelativeLocation = relativeLocation,
                  Group = roomItem.Group,
                };
                ObjectId referenceId = AreaLabelBlockStore.Save(
                  db, transaction, source, polyline, metadata, geometry);
                savedRooms.Add(new ElectricalDrawingSettingsStore.RoomBoundarySetting
                {
                  Name = roomItem.RoomName,
                  SourceHandle = referenceId.Handle.ToString(),
                  SquareFeet = roomItem.SquareFeet,
                  RelativeLocation = relativeLocation,
                  RelativeBoundary = BuildRelativeRoomBoundary(polyline, basePoint),
                });
              }
            }
          }
          ElectricalDrawingSettingsStore.WriteRoomBoundaries(db, basePoint, savedRooms);
          transaction.Commit();
        }

        ed.WriteMessage(
          $"\nAREALABEL saved {savedRooms.Count} locked room block(s) with centered names and square footage. " +
          "Select a room block to reopen AREALABEL. " +
          $"Room locations are relative to base point {FormatAreaLabelPoint(basePoint)}.");
        WriteAreaLabelGroupTotals(ed, namingWindow.Rooms);
        ed.SetImpliedSelection(new ObjectId[0]);
      }
      catch (System.Exception ex)
      {
        ed.WriteMessage($"\nAREALABEL failed: {ex.Message}");
      }
    }

    private static List<AreaLabelRoomItem> LoadSavedAreaLabelRooms(
      Database database,
      Editor editor,
      out Point3d? existingBasePoint)
    {
      existingBasePoint = null;
      var rooms = new List<AreaLabelRoomItem>();
      ElectricalDrawingSettingsStore.TryReadRoomBoundaries(database, out var savedRoomData);
      if (savedRoomData != null) existingBasePoint = savedRoomData.BasePoint;
      using (Transaction transaction = database.TransactionManager.StartOpenCloseTransaction())
      {
        var candidates = new List<ObjectId>(AreaLabelBlockStore.FindRoomBlocks(database, transaction));
        // Legacy drawings identify plain boundary polylines by handle. Managed
        // blocks are discovered in layouts too, including copies and inserts.
        if (savedRoomData?.Rooms != null)
          candidates.AddRange(savedRoomData.Rooms.Select(r => ResolvePolylineByHandle(database, r.SourceHandle)));
        foreach (ObjectId id in candidates.Distinct())
        {
          if (id.IsNull || !id.IsValid || id.IsErased) continue;
          var source = transaction.GetObject(id, OpenMode.ForRead) as Entity;
          if (source == null) continue;
          var owner = transaction.GetObject(source.OwnerId, OpenMode.ForRead) as BlockTableRecord;
          if (owner == null || !owner.IsLayout) continue;
          using (Polyline polyline = AreaLabelBlockStore.ReadBoundary(source, transaction))
          {
            if (polyline == null || polyline.NumberOfVertices < 3) continue;
            var setting = savedRoomData?.Rooms?.FirstOrDefault(r =>
              string.Equals(r.SourceHandle, source.Handle.ToString(), StringComparison.OrdinalIgnoreCase));
            string name = setting?.Name ?? string.Empty, group = string.Empty;
            if (RoomBoundaryMetadataStore.TryRead(source, transaction, out var metadata))
            {
              name = metadata.Name;
              group = metadata.Group;
              if (!existingBasePoint.HasValue) existingBasePoint = metadata.BasePoint;
            }
            string defaultName = $"Polyline {rooms.Count + 1}";
            rooms.Add(new AreaLabelRoomItem
            {
              ObjectId = id,
              SourceLabel = defaultName,
              SourceHandle = source.Handle.ToString(),
              DefaultRoomName = defaultName,
              RoomName = string.IsNullOrWhiteSpace(name) ? defaultName : name,
              Group = group,
              SquareFeet = polyline.Area / 144.0,
              PerimeterFeet = CalculateAreaLabelPerimeterFeet(polyline),
            });
          }
        }
      }
      return rooms;
    }

    private static ObjectId ResolvePolylineByHandle(
      Database database,
      string handleStr)
    {
      if (database == null || string.IsNullOrWhiteSpace(handleStr))
      {
        return ObjectId.Null;
      }

      if (!long.TryParse(
        handleStr,
        NumberStyles.HexNumber,
        CultureInfo.InvariantCulture,
        out long handleVal))
      {
        return ObjectId.Null;
      }

      try
      {
        return database.GetObjectId(false, new Handle(handleVal), 0);
      }
      catch
      {
        return ObjectId.Null;
      }
    }

    /// <summary>
    /// Perimeter in feet. AutoCAD reports an open polyline's area as if it
    /// were closed, so the closing segment is included here as well to keep
    /// the perimeter consistent with the area.
    /// </summary>
    internal static double CalculateAreaLabelPerimeterFeet(Polyline polyline)
    {
      double lengthInches = polyline.Length;
      if (!polyline.Closed && polyline.NumberOfVertices > 1)
      {
        lengthInches += polyline.GetPoint2dAt(polyline.NumberOfVertices - 1)
          .GetDistanceTo(polyline.GetPoint2dAt(0));
      }
      return lengthInches / 12.0;
    }

    private static void WriteAreaLabelGroupTotals(
      Editor editor,
      IEnumerable<AreaLabelRoomItem> rooms)
    {
      List<AreaLabelRoomItem> roomList = rooms.ToList();
      if (!roomList.Any(r => !string.IsNullOrWhiteSpace(r.Group)))
      {
        return;
      }

      List<AreaLabelGroupTotal> totals = AreaLabelGroupTotal.Build(roomList);

      foreach (AreaLabelGroupTotal total in totals)
      {
        editor.WriteMessage(
          $"\n  {total.GroupName}: {total.Count} polyline(s), " +
          $"{total.AreaText}, {total.PerimeterText} perimeter");
      }
    }

    private static void SetAreaLabelBoundaryHighlight(
      Database database,
      ObjectId objectId,
      bool highlighted)
    {
      if (objectId.IsNull || !objectId.IsValid || objectId.IsErased)
      {
        return;
      }

      try
      {
        using (Transaction transaction =
          database.TransactionManager.StartOpenCloseTransaction())
        {
          Entity entity = transaction.GetObject(
            objectId,
            OpenMode.ForRead,
            false) as Entity;
          if (entity != null)
          {
            if (highlighted)
            {
              entity.Highlight();
            }
            else
            {
              entity.Unhighlight();
            }
          }
        }
        AcApplication.UpdateScreen();
      }
      catch
      {
        // A stale highlight must not interrupt room naming.
      }
    }

    public static bool IsPointInside(Polyline polyline, Point3d point)
    {
      int numIntersections = 0;
      for (int index = 0; index < polyline.NumberOfVertices; index++)
      {
        Point3d first = polyline.GetPoint3dAt(index);
        Point3d second = polyline.GetPoint3dAt(
          (index + 1) % polyline.NumberOfVertices);

        if (first.Y == second.Y &&
            first.Y == point.Y &&
            point.X > Math.Min(first.X, second.X) &&
            point.X < Math.Max(first.X, second.X))
        {
          return true;
        }

        if (point.Y > Math.Min(first.Y, second.Y) &&
            point.Y <= Math.Max(first.Y, second.Y) &&
            point.X <= Math.Max(first.X, second.X) &&
            first.Y != second.Y)
        {
          double intersectionX =
            (point.Y - first.Y) * (second.X - first.X) /
            (second.Y - first.Y) + first.X;
          if (Math.Abs(point.X - intersectionX) < double.Epsilon)
          {
            return true;
          }
          if (point.X < intersectionX)
          {
            numIntersections++;
          }
        }
      }
      return numIntersections % 2 != 0;
    }

    private static List<Point2d> BuildRelativeRoomBoundary(
      Polyline polyline,
      Point3d basePoint)
    {
      List<Point2d> points = new List<Point2d>();
      int segmentCount = polyline.Closed
        ? polyline.NumberOfVertices
        : Math.Max(0, polyline.NumberOfVertices - 1);
      for (int segmentIndex = 0;
           segmentIndex < segmentCount;
           segmentIndex++)
      {
        double includedAngle = Math.Abs(
          4.0 * Math.Atan(polyline.GetBulgeAt(segmentIndex)));
        int subdivisions = Math.Max(
          1,
          (int)Math.Ceiling(includedAngle / (Math.PI / 18.0)));
        for (int subdivision = 0;
             subdivision < subdivisions;
             subdivision++)
        {
          double parameter =
            segmentIndex + subdivision / (double)subdivisions;
          Point3d point = polyline.GetPointAtParameter(parameter);
          points.Add(new Point2d(
            point.X - basePoint.X,
            point.Y - basePoint.Y));
        }
      }
      if (!polyline.Closed && polyline.NumberOfVertices > 0)
      {
        Point3d finalPoint = polyline.GetPoint3dAt(
          polyline.NumberOfVertices - 1);
        points.Add(new Point2d(
          finalPoint.X - basePoint.X,
          finalPoint.Y - basePoint.Y));
      }
      return points;
    }

    internal static string FormatAreaLabelPoint(Point3d point)
    {
      return $"({point.X:0.###}, {point.Y:0.###}, {point.Z:0.###})";
    }
  }
}
