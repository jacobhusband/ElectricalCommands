using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;

// Run only in a disposable Core Console drawing. Calls production helpers in
// the built GeneralCommands assembly and inspects native AutoCAD entities.
public static class AreaLabelProbe
{
  private static Assembly _assembly;
  private const BindingFlags Flags = BindingFlags.Static | BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;
  private static Type Type(string name) => _assembly.GetType("ElectricalCommands." + name, true);
  private static object Call(string type, string name, params object[] args) => Type(type).GetMethod(name, Flags).Invoke(null, args);
  private static void Require(bool condition, string message)
  {
    if (!condition) throw new InvalidOperationException(message);
  }

  [CommandMethod("AREALABELPROBE")]
  public static void Run()
  {
    _assembly = Assembly.LoadFrom(Environment.GetEnvironmentVariable("ACIES_AREALABEL_ASSEMBLY"));
    foreach (string scenario in new[] { "Rectangle", "Concave", "Narrow", "Open", "Arc", "Tilted", "Literal", "Copy", "Remove", "Rollback", "Legacy", "Persistence", "Invalid" })
    {
      string report;
      try { Scenario(scenario); report = "PASS: " + scenario; }
      catch (System.Exception ex) { report = "FAIL: " + scenario + ": " + ex; }
      File.AppendAllText(Environment.GetEnvironmentVariable("ACIES_AREALABEL_REPORT"), report + Environment.NewLine);
    }
  }

  private static Polyline Boundary(string scenario)
  {
    var polyline = new Polyline();
    double[] coordinates = scenario == "Concave"
      ? new double[] { 0,0, 240,0, 240,36, 36,36, 36,240, 0,240 }
      : scenario == "Narrow" ? new double[] { 0,0, 1200,0, 1200,1, 0,1 }
      : scenario == "Invalid" ? new double[] { 0,0, 120,120, 0,120, 120,0 }
      : new double[] { 0,0, 240,0, 240,120, 0,120 };
    for (int i = 0; i < coordinates.Length; i += 2)
      polyline.AddVertexAt(i / 2, new Point2d(coordinates[i], coordinates[i + 1]), 0, 0, 0);
    polyline.Closed = scenario != "Open";
    if (scenario == "Arc") polyline.SetBulgeAt(1, -0.5);
    if (scenario == "Tilted") polyline.TransformBy(Matrix3d.Rotation(Math.PI / 3, Vector3d.XAxis, Point3d.Origin));
    polyline.TransformBy(Matrix3d.Displacement(new Vector3d(1000, 2000, 30)));
    return polyline;
  }

  private static object Metadata(Polyline polyline, string name, Point3d center)
  {
    var type = Type("RoomBoundaryMetadataStore+RoomMetadata");
    var result = Activator.CreateInstance(type, true);
    type.GetProperty("Name", Flags).SetValue(result, name);
    type.GetProperty("SquareFeet", Flags).SetValue(result, polyline.Area / 144);
    type.GetProperty("BasePoint", Flags).SetValue(result, new Point3d(1, 2, 3));
    type.GetProperty("RelativeLocation", Flags).SetValue(result, new Point2d(center.X - 1, center.Y - 2));
    type.GetProperty("Group", Flags).SetValue(result, "INTERIOR");
    return result;
  }

  private static object Geometry(Polyline polyline) => Activator.CreateInstance(Type("AreaLabelGeometry"), Flags, null, new object[] { polyline }, null);

  private static ObjectId Save(Database db, Transaction tr, Entity source, string name)
  {
    using (var boundary = (Polyline)Call("AreaLabelBlockStore", "ReadBoundary", source, tr))
    using (var geometry = (IDisposable)Geometry(boundary))
    {
      Point3d center = (Point3d)geometry.GetType().GetProperty("Center", Flags).GetValue(geometry);
      return (ObjectId)Call("AreaLabelBlockStore", "Save", db, tr, source, boundary, Metadata(boundary, name, center), geometry);
    }
  }

  private static List<object> Load(Database db)
  {
    object[] args = { db, null, null };
    return ((IEnumerable)Type("GeneralCommands").GetMethod("LoadSavedAreaLabelRooms", Flags).Invoke(null, args)).Cast<object>().ToList();
  }

  private static void Settings(Database db, Transaction tr, ObjectId id, string name)
  {
    using (var boundary = (Polyline)Call("AreaLabelBlockStore", "ReadBoundary", tr.GetObject(id, OpenMode.ForRead), tr))
    {
      var type = Type("ElectricalDrawingSettingsStore+RoomBoundarySetting");
      var setting = Activator.CreateInstance(type, true);
      type.GetProperty("Name").SetValue(setting, name);
      type.GetProperty("SourceHandle").SetValue(setting, id.Handle.ToString());
      type.GetProperty("SquareFeet").SetValue(setting, boundary.Area / 144);
      type.GetProperty("RelativeLocation").SetValue(setting, new Point2d(0, 0));
      var points = Enumerable.Range(0, boundary.NumberOfVertices).Select(boundary.GetPoint2dAt).ToList();
      type.GetProperty("RelativeBoundary").SetValue(setting, points);
      var rooms = (IList)Activator.CreateInstance(typeof(List<>).MakeGenericType(type));
      rooms.Add(setting);
      Call("ElectricalDrawingSettingsStore", "WriteRoomBoundaries", db, new Point3d(1, 2, 3), rooms);
    }
  }

  private static void Validate(Database db, Transaction tr, ObjectId id, string name)
  {
    var reference = (BlockReference)tr.GetObject(id, OpenMode.ForRead);
    Require((bool)Call("AreaLabelBlockStore", "IsRoomBlock", reference, tr), "managed block marker");
    Require(((LayerTableRecord)tr.GetObject(reference.LayerId, OpenMode.ForRead)).IsLocked, "locked layer");
    var definition = (BlockTableRecord)tr.GetObject(reference.BlockTableRecord, OpenMode.ForRead);
    Require(!definition.Explodable && definition.BlockScaling == BlockScaling.Uniform, "block protection");
    var entities = definition.Cast<ObjectId>().Select(i => (Entity)tr.GetObject(i, OpenMode.ForRead)).ToList();
    Require(entities.Count == 2 && entities.OfType<Polyline>().Count() == 1 && entities.OfType<MText>().Count() == 1, "one boundary and label");
    var label = entities.OfType<MText>().Single();
    Require(label.Text.Contains(name) && label.Text.Contains("SQ FT"), "literal name and area: " + label.Text);
    using (var boundary = (Polyline)Call("AreaLabelBlockStore", "ReadBoundary", reference, tr))
    using (var geometry = (IDisposable)Geometry(boundary))
    using (var text = (MText)label.Clone())
    {
      text.TransformBy(reference.BlockTransform);
      // Check text's entire rectangle in the actual boundary's plane using an
      // independent, much finer winding outline, including its open closing edge.
      Matrix3d toPlane = Matrix3d.WorldToPlane(boundary.Normal);
      text.TransformBy(toPlane);
      boundary.TransformBy(toPlane);
      boundary.Closed = true;
      var outline = new List<Point2d>();
      for (int i = 0; i < boundary.NumberOfVertices; i++)
        for (int step = 0; step < 720; step++)
        {
          Point3d p = boundary.GetPointAtParameter(i + step / 720.0);
          outline.Add(new Point2d(p.X, p.Y));
        }
      Extents3d e = text.GeometricExtents;
      for (int x = 0; x <= 8; x++)
        for (int y = 0; y <= 8; y++)
          Require(Inside(outline, e.MinPoint.X + (e.MaxPoint.X - e.MinPoint.X) * x / 8,
            e.MinPoint.Y + (e.MaxPoint.Y - e.MinPoint.Y) * y / 8), "text fully inside room");
    }
  }

  private static bool Inside(List<Point2d> points, double x, double y)
  {
    bool inside = false;
    for (int i = 0, j = points.Count - 1; i < points.Count; j = i++)
      if ((points[i].Y > y) != (points[j].Y > y) &&
          x < (points[j].X - points[i].X) * (y - points[i].Y) / (points[j].Y - points[i].Y) + points[i].X) inside = !inside;
    return inside;
  }

  private static void Scenario(string scenario)
  {
    Database previous = HostApplicationServices.WorkingDatabase;
    using (var db = new Database(true, true))
    {
      db.DisableUndoRecording(false);
      HostApplicationServices.WorkingDatabase = db;
      try
      {
        string name = scenario == "Literal" ? @"ROOM {A} \P %%U" : "OFFICE 101";
        ObjectId originalId, referenceId;
        using (var tr = db.TransactionManager.StartTransaction())
        {
          var space = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
          var polyline = Boundary(scenario);
          space.AppendEntity(polyline);
          tr.AddNewlyCreatedDBObject(polyline, true);
          originalId = polyline.ObjectId;
          tr.Commit();
        }
        if (scenario == "Invalid")
        {
          using (var tr = db.TransactionManager.StartTransaction())
          {
            bool rejected = false;
            try { Save(db, tr, (Entity)tr.GetObject(originalId, OpenMode.ForRead), name); }
            catch (TargetInvocationException) { rejected = true; }
            Require(rejected, "self intersection rejected");
          }
          Require(!originalId.IsErased, "invalid boundary retained");
          return;
        }
        if (scenario == "Legacy")
        {
          using (var tr = db.TransactionManager.StartTransaction())
          {
            var polyline = (Polyline)tr.GetObject(originalId, OpenMode.ForWrite);
            Call("RoomBoundaryMetadataStore", "Write", polyline, tr, Metadata(polyline, name, polyline.GetPoint3dAt(0)));
            Settings(db, tr, originalId, name);
            tr.Commit();
          }
          var legacy = Load(db).Single();
          Require((string)legacy.GetType().GetProperty("RoomName").GetValue(legacy) == name &&
            (string)legacy.GetType().GetProperty("Group").GetValue(legacy) == "INTERIOR", "legacy name and group");
        }
        using (var tr = db.TransactionManager.StartTransaction())
        {
          referenceId = Save(db, tr, (Entity)tr.GetObject(originalId, OpenMode.ForRead), name);
          Validate(db, tr, referenceId, name);
          Settings(db, tr, referenceId, name);
          if (scenario != "Rollback") tr.Commit();
        }
        if (scenario == "Rollback")
        {
          int count = Load(db).Count;
          using (var tr = db.TransactionManager.StartOpenCloseTransaction())
          {
            var original = (Entity)tr.GetObject(originalId, OpenMode.ForRead, true);
            Require(!original.IsErased && count == 0,
              $"transaction rolls back boundary and block (erased={original.IsErased}, rooms={count})");
          }
          return;
        }
        Require(originalId.IsErased && Load(db).Count == 1, "load discovers block without settings");
        if (scenario == "Copy")
        {
          ObjectId copyId;
          using (var tr = db.TransactionManager.StartTransaction())
          {
            var source = (BlockReference)tr.GetObject(referenceId, OpenMode.ForRead);
            using (var mapping = new IdMapping())
            {
              db.DeepCloneObjects(new ObjectIdCollection(new[] { referenceId }), source.OwnerId, mapping, false);
              copyId = mapping[referenceId].Value;
            }
            var copy = (BlockReference)tr.GetObject(copyId, OpenMode.ForWrite, false, true);
            copy.TransformBy(Matrix3d.Displacement(new Vector3d(400, 300, 0)));
            ((BlockTableRecord)tr.GetObject(copy.BlockTableRecord, OpenMode.ForWrite)).Name = "RENAMED_ROOM_BLOCK";
            tr.Commit();
          }
          Require(Load(db).Count == 2, "copy discovered");
          using (var tr = db.TransactionManager.StartTransaction())
          {
            Require(Save(db, tr, (Entity)tr.GetObject(copyId, OpenMode.ForRead), "OFFICE 102") == copyId, "stable edited handle");
            Validate(db, tr, referenceId, name);
            Validate(db, tr, copyId, "OFFICE 102");
            tr.Commit();
          }
        }
        else if (scenario == "Remove")
        {
          using (var tr = db.TransactionManager.StartTransaction())
          {
            Call("AreaLabelBlockStore", "Remove", tr.GetObject(referenceId, OpenMode.ForRead), tr);
            tr.Commit();
          }
          Require(Load(db).Count == 0 && referenceId.IsErased, "removed block no longer discovered");
          using (var tr = db.TransactionManager.StartOpenCloseTransaction())
          {
            var space = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead);
            Require(space.Cast<ObjectId>().Count() == 1 && tr.GetObject(space.Cast<ObjectId>().Single(), OpenMode.ForRead) is Polyline, "plain boundary restored");
          }
        }
        else if (scenario == "Persistence")
        {
          string path = Environment.GetEnvironmentVariable("ACIES_AREALABEL_DRAWING");
          db.SaveAs(path, DwgVersion.Current);
          using (var reopened = new Database(false, true))
          {
            reopened.ReadDwgFile(path, FileOpenMode.OpenForReadAndAllShare, false, null);
            Require(Load(reopened).Count == 1, "DWG reload discovers persisted block");
          }
        }
        else
        {
          using (var tr = db.TransactionManager.StartTransaction())
          {
            Require(Save(db, tr, (Entity)tr.GetObject(referenceId, OpenMode.ForRead), name) == referenceId, "resave stable handle");
            Validate(db, tr, referenceId, name);
            tr.Commit();
          }
        }
      }
      finally { HostApplicationServices.WorkingDatabase = previous; }
    }
  }
}
