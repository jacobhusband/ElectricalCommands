using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ElectricalCommands
{
  public partial class GeneralCommands
  {
    [CommandMethod("TEXTINCREMENT", CommandFlags.UsePickSet)]
    public void TextIncrement()
    {
      Autodesk.AutoCAD.ApplicationServices.Document doc = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument;
      Database db = doc.Database;
      Editor ed = doc.Editor;

      try
      {
        // Handle selection (use PickFirst if present, otherwise prompt)
        SelectionSet sset;
        PromptSelectionResult selRes = ed.SelectImplied();
        if (selRes.Status == PromptStatus.OK && selRes.Value != null && selRes.Value.Count > 0)
        {
          sset = selRes.Value;
        }
        else
        {
          PromptSelectionOptions pso = new PromptSelectionOptions
          {
            MessageForAdding = "\nSelect MText and DBText objects: "
          };
          TypedValue[] filterList = new TypedValue[]
          {
            new TypedValue((int)DxfCode.Start, "TEXT,MTEXT")
          };
          SelectionFilter filter = new SelectionFilter(filterList);
          selRes = ed.GetSelection(pso, filter);
          if (selRes.Status != PromptStatus.OK || selRes.Value == null)
            return;
          sset = selRes.Value;
        }

        // Filter for TEXT and MTEXT objects before asking for inputs
        ObjectId[] textIds;
        using (Transaction tr = db.TransactionManager.StartTransaction())
        {
          textIds = sset.GetObjectIds()
            .Where(id =>
            {
              DBObject obj = tr.GetObject(id, OpenMode.ForRead);
              return obj is MText || obj is DBText;
            })
            .ToArray();
          tr.Commit();
        }

        if (textIds.Length == 0)
        {
          ed.WriteMessage("\nNo text objects selected.");
          return;
        }

        // Get prefix (optional - press Enter/Space for none)
        PromptStringOptions prefixOpts = new PromptStringOptions("\nEnter prefix (e.g., HP-) [Enter for none]: ")
        {
          AllowSpaces = false
        };
        PromptResult prefixRes = ed.GetString(prefixOpts);
        if (prefixRes.Status != PromptStatus.OK)
          return;
        string prefix = prefixRes.StringResult ?? string.Empty;

        // Get starting number and automatically detect odd or even parity from it
        PromptIntegerOptions startOpts = new PromptIntegerOptions("\nEnter start number: ")
        {
          AllowNone = false
        };
        PromptIntegerResult startRes = ed.GetInteger(startOpts);
        if (startRes.Status != PromptStatus.OK)
          return;
        int startNum = startRes.Value;

        string parity = IsEven(startNum) ? "even" : "odd";
        ed.WriteMessage($"\nDetected {parity} numbering starting at {prefix}{startNum} (+2 per object).");

        // Ask for reference point click
        PromptPointResult ppr = ed.GetPoint("\nSelect a reference point: ");
        if (ppr.Status != PromptStatus.OK)
          return;
        Point3d selectedPoint = ppr.Value.TransformBy(ed.CurrentUserCoordinateSystem);

        // Collect selected MText and DBText objects sorted by distance from the clicked point
        List<(Entity entity, double distance)> textObjects = new List<(Entity, double)>();
        using (Transaction tr = db.TransactionManager.StartTransaction())
        {
          foreach (ObjectId objId in textIds)
          {
            Entity ent = tr.GetObject(objId, OpenMode.ForRead) as Entity;
            if (ent is MText || ent is DBText)
            {
              double dist = GetTextAnchorPoint(ent).DistanceTo(selectedPoint);
              textObjects.Add((ent, dist));
            }
          }

          // Sort objects by distance
          textObjects = textObjects.OrderBy(x => x.distance).ToList();

          // Update text objects, incrementing upward while keeping the detected odd/even parity
          int currentNum = startNum;
          foreach (var (ent, _) in textObjects)
          {
            ent.UpgradeOpen();
            string newText = $"{prefix}{currentNum}";
            if (ent is MText mtext)
            {
              mtext.Contents = newText;
            }
            else if (ent is DBText dbtext)
            {
              dbtext.TextString = newText;
            }

            currentNum += 2;
          }

          tr.Commit();
        }

        int finalNum = startNum + (textObjects.Count - 1) * 2;
        ed.WriteMessage($"\nTEXTINCREMENT completed successfully. Modified {textObjects.Count} text object(s) ({prefix}{startNum} to {prefix}{finalNum}, {parity}).");

        // Clear the PickFirst selection set
        ed.SetImpliedSelection(Array.Empty<ObjectId>());
      }
      catch (System.Exception ex)
      {
        ed.WriteMessage($"\nError: {ex.Message}");
      }
    }

    private static bool IsEven(int value)
    {
      return value % 2 == 0;
    }

    private static Point3d GetTextAnchorPoint(Entity ent)
    {
      try
      {
        return ent.GeometricExtents.MinPoint;
      }
      catch
      {
        if (ent is MText mtext)
        {
          return mtext.Location;
        }

        if (ent is DBText dbtext)
        {
          return dbtext.Position;
        }

        return Point3d.Origin;
      }
    }
  }
}
