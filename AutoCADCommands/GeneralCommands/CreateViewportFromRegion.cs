using Acies.AutoCAD.Shared;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace ElectricalCommands
{
  public partial class GeneralCommands
  {
    private const double ViewportAutoFitMaximumWidth = 30.0;
    private const double ViewportAutoFitMaximumHeight = 22.0;

    [CommandMethod("VPFROMREG")]
    public void CREATEVIEWPORTFROMREGION()
    {
      Document doc = Autodesk.AutoCAD.ApplicationServices.Application
        .DocumentManager
        .MdiActiveDocument;
      Database db = doc.Database;
      Editor ed = doc.Editor;

      PromptPointResult pointResult1 = ed.GetPoint(
        new PromptPointOptions("\nSelect the first corner of the region in modelspace: ")
      );
      if (pointResult1.Status != PromptStatus.OK)
      {
        return;
      }

      PromptPointOptions pointOptions2 = new PromptPointOptions(
        "\nSelect the opposite corner of the region in modelspace: "
      )
      {
        BasePoint = pointResult1.Value,
        UseBasePoint = true
      };
      PromptPointResult pointResult2 = ed.GetPoint(pointOptions2);
      if (pointResult2.Status != PromptStatus.OK)
      {
        return;
      }

      var correctedPoints = GetCorrectedPoints(pointResult1.Value, pointResult2.Value);
      Extents3d regionExtents = new Extents3d(correctedPoints.Min, correctedPoints.Max);
      double regionWidth = regionExtents.MaxPoint.X - regionExtents.MinPoint.X;
      double regionHeight = regionExtents.MaxPoint.Y - regionExtents.MinPoint.Y;

      if (regionWidth <= Tolerance.Global.EqualPoint || regionHeight <= Tolerance.Global.EqualPoint)
      {
        ed.WriteMessage("\nVPFROMREG: The selected region must have a non-zero width and height.");
        return;
      }

      List<string> paperLayouts = GetPaperLayoutNames(db);
      if (paperLayouts.Count == 0)
      {
        ed.WriteMessage("\nVPFROMREG: No paperspace layouts were found in the drawing.");
        return;
      }

      List<ViewportScaleOption> scaleOptions = CreateViewportScaleOptions();
      string currentLayoutName = LayoutManager.Current.CurrentLayout;
      ViewportFromRegionOptionsWindow optionsWindow = new ViewportFromRegionOptionsWindow(
        paperLayouts,
        scaleOptions,
        currentLayoutName,
        regionWidth,
        regionHeight,
        ViewportAutoFitMaximumWidth,
        ViewportAutoFitMaximumHeight
      );

      bool? accepted = Autodesk.AutoCAD.ApplicationServices.Application.ShowModalWindow(
        optionsWindow
      );
      if (accepted != true)
      {
        ed.WriteMessage("\nVPFROMREG canceled.");
        return;
      }

      string selectedLayoutName = optionsWindow.SelectedLayoutName;
      ViewportScaleOption selectedScale = ResolveScaleOption(
        optionsWindow.SelectedScaleOption,
        scaleOptions,
        regionWidth,
        regionHeight
      );

      if (selectedScale == null)
      {
        ed.WriteMessage(
          $"\nVPFROMREG: The selected region does not fit within " +
          $"{ViewportAutoFitMaximumWidth:0.##} x {ViewportAutoFitMaximumHeight:0.##} " +
          "paperspace units at any available scale. Select a specific scale instead."
        );
        return;
      }

      double viewportWidth = regionWidth / selectedScale.ModelUnitsPerPaperUnit;
      double viewportHeight = regionHeight / selectedScale.ModelUnitsPerPaperUnit;

      var originalSpace = new Acies.AutoCAD.Shared.DrawingSpace(doc);
      bool created = false;
      try
      {
        Autodesk.AutoCAD.ApplicationServices.Application.SetSystemVariable(
          "CTAB",
          selectedLayoutName
        );
        ed.SwitchToPaperSpace();

        PromptPointResult paperSpaceCornerResult = ed.GetPoint(
          new PromptPointOptions("\nSelect the top-right corner for the viewport in paperspace: ")
        );
        if (paperSpaceCornerResult.Status != PromptStatus.OK)
        {
          ed.WriteMessage("\nVPFROMREG canceled.");
          return;
        }

        CreateViewport(
          db,
          selectedLayoutName,
          paperSpaceCornerResult.Value,
          regionExtents,
          regionWidth,
          regionHeight,
          viewportWidth,
          viewportHeight,
          selectedScale
        );

        created = true;
        ed.WriteMessage(
          $"\nVPFROMREG: Created a {selectedScale.DisplayName} viewport on " +
          $"'{selectedLayoutName}' ({viewportWidth:0.##} x {viewportHeight:0.##})."
        );
        ed.Regen();
      }
      catch (System.Exception ex)
      {
        ed.WriteMessage($"\nVPFROMREG error: {ex.Message}");
      }
      finally
      {
        if (!created) originalSpace.Dispose();
      }
    }

    private static List<string> GetPaperLayoutNames(Database db)
    {
      List<Tuple<int, string>> layouts = new List<Tuple<int, string>>();

      using (Transaction tr = db.TransactionManager.StartOpenCloseTransaction())
      {
        DBDictionary layoutDictionary = tr.GetObject(
          db.LayoutDictionaryId,
          OpenMode.ForRead
        ) as DBDictionary;

        foreach (DBDictionaryEntry entry in layoutDictionary)
        {
          Layout layout = tr.GetObject(entry.Value, OpenMode.ForRead) as Layout;
          if (layout != null && !layout.ModelType)
          {
            layouts.Add(Tuple.Create(layout.TabOrder, layout.LayoutName));
          }
        }

        tr.Commit();
      }

      return layouts
        .OrderBy(layout => layout.Item1)
        .ThenBy(layout => layout.Item2, StringComparer.OrdinalIgnoreCase)
        .Select(layout => layout.Item2)
        .ToList();
    }

    internal static List<ViewportScaleOption> CreateViewportScaleOptions()
    {
      return ViewportCreationHelper.CreateStandardScaleOptions();
    }

    internal static ViewportScaleOption ResolveScaleOption(
      ViewportScaleOption requestedScale,
      IEnumerable<ViewportScaleOption> scaleOptions,
      double regionWidth,
      double regionHeight
    )
    {
      return ViewportCreationHelper.ResolveScaleOption(
        requestedScale,
        scaleOptions,
        regionWidth,
        regionHeight,
        ViewportAutoFitMaximumWidth,
        ViewportAutoFitMaximumHeight
      );
    }

    private static void CreateViewport(
      Database db,
      string layoutName,
      Point3d topRightCorner,
      Extents3d regionExtents,
      double regionWidth,
      double regionHeight,
      double viewportWidth,
      double viewportHeight,
      ViewportScaleOption selectedScale
    )
    {
      ViewportCreationHelper.CreateViewportFromRegion(
        db,
        layoutName,
        topRightCorner,
        regionExtents,
        selectedScale.CustomScale,
        "DEFPOINTS",
        0.0
      );
    }

    private static (Point3d Min, Point3d Max) GetCorrectedPoints(Point3d p1, Point3d p2)
    {
      Point3d minPoint = new Point3d(
        Math.Min(p1.X, p2.X),
        Math.Min(p1.Y, p2.Y),
        0.0
      );
      Point3d maxPoint = new Point3d(
        Math.Max(p1.X, p2.X),
        Math.Max(p1.Y, p2.Y),
        0.0
      );

      return (minPoint, maxPoint);
    }
  }
}
