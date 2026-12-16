using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ElectricalCommands
{
  // Work in the boundary's plane, independent of the current UCS. The sampled
  // outline is only used for winding; clearance uses the actual line/arc curve.
  internal sealed class AreaLabelGeometry : IDisposable
  {
    private readonly Polyline _outline;
    private readonly List<Point2d> _points = new List<Point2d>();
    private readonly Matrix3d _toWorld;
    private readonly double _elevation;
    private readonly double _error;
    private readonly Point2d _boundsCenter;
    internal Point3d Center { get; }
    internal double Clearance { get; }

    internal AreaLabelGeometry(Polyline source)
    {
      _outline = (Polyline)source.Clone();
      try
      {
        _outline.Closed = true;
        if (_outline.NumberOfVertices < 3 || _outline.Area <= 1e-8)
          throw new InvalidOperationException("Room boundaries must enclose a nonzero area.");

        // Region construction rejects self intersections and degenerate loops.
        using (var curves = new DBObjectCollection())
        {
          curves.Add(_outline);
          var regions = Region.CreateFromCurves(curves);
          try
          {
            if (regions.Count != 1 || !(regions[0] is Region region) ||
                Math.Abs(region.Area - _outline.Area) > Math.Max(1e-6, _outline.Area * 1e-7))
              throw new InvalidOperationException("Room boundaries must form one simple region without self intersections.");
          }
          finally
          {
            foreach (DBObject region in regions) region.Dispose();
            regions.Dispose();
          }
        }

        _toWorld = Matrix3d.PlaneToWorld(_outline.Normal);
        _elevation = _outline.Elevation;
        // A small angular step bounds the winding approximation even for bulges.
        for (int i = 0; i < _outline.NumberOfVertices; i++)
        {
          double angle = Math.Abs(4 * Math.Atan(_outline.GetBulgeAt(i)));
          double chord = _outline.GetPoint2dAt(i).GetDistanceTo(
            _outline.GetPoint2dAt((i + 1) % _outline.NumberOfVertices));
          int count = Math.Max(1, (int)Math.Ceiling(angle / (Math.PI / 180)));
          if (angle > 1e-10)
          {
            double radius = chord / (2 * Math.Sin(angle / 2));
            _error = Math.Max(_error, radius * (1 - Math.Cos(angle / count / 2)));
          }
          for (int j = 0; j < count; j++)
          {
            Point3d p = _outline.GetPointAtParameter(i + j / (double)count)
              .TransformBy(Matrix3d.WorldToPlane(_outline.Normal));
            _points.Add(new Point2d(p.X, p.Y));
          }
        }

        double minX = _points.Min(p => p.X), maxX = _points.Max(p => p.X);
        double minY = _points.Min(p => p.Y), maxY = _points.Max(p => p.Y);
        _boundsCenter = new Point2d((minX + maxX) / 2, (minY + maxY) / 2);
        var best = CellAt(_boundsCenter.X, _boundsCenter.Y, 0);
        var heap = new List<Cell>();
        Push(heap, CellAt(_boundsCenter.X, _boundsCenter.Y, Math.Max(maxX - minX, maxY - minY) / 2));
        double precision = Math.Max(1e-6, Math.Min(maxX - minX, maxY - minY) / 1000);
        int visited = 0;
        while (heap.Count > 0 && visited++ < 100000)
        {
          Cell cell = Pop(heap);
          if (cell.Distance > best.Distance + precision * 0.01 ||
              (Math.Abs(cell.Distance - best.Distance) <= precision * 0.01 &&
               new Point2d(cell.X, cell.Y).GetDistanceTo(_boundsCenter) <
               new Point2d(best.X, best.Y).GetDistanceTo(_boundsCenter))) best = cell;
          if (cell.Maximum - best.Distance <= precision) continue;
          double half = cell.Half / 2;
          Push(heap, CellAt(cell.X - half, cell.Y - half, half));
          Push(heap, CellAt(cell.X + half, cell.Y - half, half));
          Push(heap, CellAt(cell.X - half, cell.Y + half, half));
          Push(heap, CellAt(cell.X + half, cell.Y + half, half));
        }
        Clearance = best.Distance - 2 * _error;
        if (Clearance <= 1e-7)
          throw new InvalidOperationException("Could not find enough interior space for a room label.");
        Center = World(best.X, best.Y);
      }
      catch
      {
        _outline.Dispose();
        throw;
      }
    }

    private Point3d World(double x, double y) => new Point3d(x, y, _elevation).TransformBy(_toWorld);

    private Cell CellAt(double x, double y, double half)
    {
      bool inside = false;
      for (int i = 0, j = _points.Count - 1; i < _points.Count; j = i++)
      {
        Point2d a = _points[i], b = _points[j];
        if ((a.Y > y) != (b.Y > y) && x < (b.X - a.X) * (y - a.Y) / (b.Y - a.Y) + a.X)
          inside = !inside;
      }
      Point3d point = World(x, y);
      double distance = point.DistanceTo(_outline.GetClosestPointTo(point, false));
      // Near an approximated arc, the sign may be ambiguous. Underestimating
      // clearance here keeps both search bounds and final placement conservative.
      if (distance <= _error) distance = 0;
      return new Cell { X = x, Y = y, Half = half, Distance = inside ? distance : -distance };
    }

    // A max heap keeps the interior search bounded for large and narrow rooms.
    private struct Cell
    {
      internal double X, Y, Half, Distance;
      internal double Maximum => Distance + Half * Math.Sqrt(2);
    }

    private static void Push(List<Cell> heap, Cell value)
    {
      int i = heap.Count;
      heap.Add(value);
      while (i > 0)
      {
        int parent = (i - 1) / 2;
        if (heap[parent].Maximum >= value.Maximum) break;
        heap[i] = heap[parent];
        i = parent;
      }
      heap[i] = value;
    }

    private static Cell Pop(List<Cell> heap)
    {
      Cell result = heap[0], last = heap[heap.Count - 1];
      heap.RemoveAt(heap.Count - 1);
      if (heap.Count == 0) return result;
      int i = 0;
      while (2 * i + 1 < heap.Count)
      {
        int child = 2 * i + 1;
        if (child + 1 < heap.Count && heap[child + 1].Maximum > heap[child].Maximum) child++;
        if (last.Maximum >= heap[child].Maximum) break;
        heap[i] = heap[child];
        i = child;
      }
      heap[i] = last;
      return result;
    }

    public void Dispose() => _outline.Dispose();
  }
}
