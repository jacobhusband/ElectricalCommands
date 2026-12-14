using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Acies.AutoCAD.Shared
{
  internal sealed class ViewportScaleOption
  {
    private ViewportScaleOption(
      string displayName,
      double modelUnitsPerPaperUnit,
      bool isAutoFit,
      bool isCustom
    )
    {
      DisplayName = displayName;
      ModelUnitsPerPaperUnit = modelUnitsPerPaperUnit;
      IsAutoFit = isAutoFit;
      IsCustom = isCustom;
    }

    public string DisplayName { get; }
    public double ModelUnitsPerPaperUnit { get; }
    public double CustomScale => IsAutoFit || IsCustom ? 0.0 : 1.0 / ModelUnitsPerPaperUnit;
    public bool IsAutoFit { get; }
    public bool IsCustom { get; }

    public static ViewportScaleOption AutoFit()
    {
      return new ViewportScaleOption("Auto Fit (maximum 30 x 22)", 0.0, true, false);
    }

    public static ViewportScaleOption Custom()
    {
      return new ViewportScaleOption("Custom Scale...", 0.0, false, true);
    }

    public static ViewportScaleOption Fixed(string displayName, double modelUnitsPerPaperUnit)
    {
      if (modelUnitsPerPaperUnit <= 0.0)
      {
        throw new ArgumentOutOfRangeException(nameof(modelUnitsPerPaperUnit));
      }

      return new ViewportScaleOption(displayName, modelUnitsPerPaperUnit, false, false);
    }

    public static bool TryCreateCustom(
      string input,
      out ViewportScaleOption scaleOption,
      out string validationMessage
    )
    {
      scaleOption = null;
      validationMessage = string.Empty;
      string normalized = (input ?? string.Empty)
        .Trim()
        .Replace('\u2033', '"')
        .Replace('\u201D', '"')
        .Replace('\u201C', '"')
        .Replace('\u2032', '\'')
        .Replace('\u2019', '\'');

      if (string.IsNullOrWhiteSpace(normalized))
      {
        validationMessage = "Enter a custom scale.";
        return false;
      }

      double modelUnitsPerPaperUnit;
      if (!TryParseArchitecturalScale(normalized, out modelUnitsPerPaperUnit) &&
          !TryParseRatioScale(normalized, out modelUnitsPerPaperUnit))
      {
        validationMessage =
          "Use a format such as 1\" = 10'-0\", 1:120, or 1/120.";
        return false;
      }

      if (modelUnitsPerPaperUnit <= 0.0 ||
          double.IsNaN(modelUnitsPerPaperUnit) ||
          double.IsInfinity(modelUnitsPerPaperUnit))
      {
        validationMessage = "The custom scale must be greater than zero.";
        return false;
      }

      scaleOption = Fixed($"Custom: {normalized}", modelUnitsPerPaperUnit);
      return true;
    }

    private static bool TryParseArchitecturalScale(
      string input,
      out double modelUnitsPerPaperUnit
    )
    {
      modelUnitsPerPaperUnit = 0.0;
      Match match = Regex.Match(
        input,
        @"^\s*(?<paper>[\d\s./]+?)\s*(?:""|in(?:ch(?:es)?)?)\s*=\s*" +
        @"(?<feet>[\d\s./]+?)\s*(?:'|ft|feet)" +
        @"(?:\s*-\s*(?<inches>[\d\s./]+?)\s*(?:""|in(?:ch(?:es)?)?))?\s*$",
        RegexOptions.IgnoreCase
      );
      if (!match.Success ||
          !TryParseScaleNumber(match.Groups["paper"].Value, out double paperInches) ||
          !TryParseScaleNumber(match.Groups["feet"].Value, out double modelFeet))
      {
        return false;
      }

      double modelInches = 0.0;
      System.Text.RegularExpressions.Group inchesGroup = match.Groups["inches"];
      if (inchesGroup.Success &&
          !TryParseScaleNumber(inchesGroup.Value, out modelInches))
      {
        return false;
      }

      double representedModelInches = modelFeet * 12.0 + modelInches;
      if (paperInches <= 0.0 || representedModelInches <= 0.0)
      {
        return false;
      }

      modelUnitsPerPaperUnit = representedModelInches / paperInches;
      return true;
    }

    private static bool TryParseRatioScale(
      string input,
      out double modelUnitsPerPaperUnit
    )
    {
      modelUnitsPerPaperUnit = 0.0;
      Match match = Regex.Match(
        input,
        @"^\s*(?<paper>\d+(?:\.\d+)?)\s*(?<separator>[:/])\s*" +
        @"(?<model>\d+(?:\.\d+)?)\s*$"
      );
      if (!match.Success ||
          !TryParseScaleNumber(match.Groups["paper"].Value, out double paperUnits) ||
          !TryParseScaleNumber(match.Groups["model"].Value, out double modelUnits) ||
          paperUnits <= 0.0 ||
          modelUnits <= 0.0)
      {
        return false;
      }

      modelUnitsPerPaperUnit = modelUnits / paperUnits;
      return true;
    }

    private static bool TryParseScaleNumber(string input, out double value)
    {
      value = 0.0;
      string normalized = Regex.Replace((input ?? string.Empty).Trim(), @"\s+", " ");
      if (string.IsNullOrEmpty(normalized))
      {
        return false;
      }

      string wholeNumberText = string.Empty;
      string fractionText = normalized;
      int spaceIndex = normalized.IndexOf(' ');
      if (spaceIndex >= 0)
      {
        wholeNumberText = normalized.Substring(0, spaceIndex);
        fractionText = normalized.Substring(spaceIndex + 1);
      }

      double wholeNumber = 0.0;
      if (!string.IsNullOrEmpty(wholeNumberText) &&
          !TryParseDouble(wholeNumberText, out wholeNumber))
      {
        return false;
      }

      if (fractionText.Contains("/"))
      {
        string[] fractionParts = fractionText.Split('/');
        if (fractionParts.Length != 2 ||
            !TryParseDouble(fractionParts[0], out double numerator) ||
            !TryParseDouble(fractionParts[1], out double denominator) ||
            denominator == 0.0)
        {
          return false;
        }

        value = wholeNumber + numerator / denominator;
        return true;
      }

      if (!string.IsNullOrEmpty(wholeNumberText))
      {
        return false;
      }

      return TryParseDouble(fractionText, out value);
    }

    private static bool TryParseDouble(string input, out double value)
    {
      return double.TryParse(
          (input ?? string.Empty).Trim(),
          NumberStyles.Float,
          CultureInfo.InvariantCulture,
          out value
        ) ||
        double.TryParse(
          (input ?? string.Empty).Trim(),
          NumberStyles.Float,
          CultureInfo.CurrentCulture,
          out value
        );
    }

    public override string ToString()
    {
      return DisplayName;
    }
  }

  internal static class ViewportCreationHelper
  {
    public const double DefaultAutoFitMaximumWidth = 30.0;
    public const double DefaultAutoFitMaximumHeight = 22.0;

    public static List<ViewportScaleOption> CreateStandardScaleOptions()
    {
      return new List<ViewportScaleOption>
      {
        ViewportScaleOption.AutoFit(),
        ViewportScaleOption.Custom(),
        ViewportScaleOption.Fixed("6\" = 1'-0\"", 2.0),
        ViewportScaleOption.Fixed("3\" = 1'-0\"", 4.0),
        ViewportScaleOption.Fixed("1-1/2\" = 1'-0\"", 8.0),
        ViewportScaleOption.Fixed("1\" = 1'-0\"", 12.0),
        ViewportScaleOption.Fixed("3/4\" = 1'-0\"", 16.0),
        ViewportScaleOption.Fixed("1/2\" = 1'-0\"", 24.0),
        ViewportScaleOption.Fixed("3/8\" = 1'-0\"", 32.0),
        ViewportScaleOption.Fixed("1/4\" = 1'-0\"", 48.0),
        ViewportScaleOption.Fixed("3/16\" = 1'-0\"", 64.0),
        ViewportScaleOption.Fixed("1/8\" = 1'-0\"", 96.0),
        ViewportScaleOption.Fixed("3/32\" = 1'-0\"", 128.0),
        ViewportScaleOption.Fixed("1/16\" = 1'-0\"", 192.0),
        ViewportScaleOption.Fixed("1/32\" = 1'-0\"", 384.0),
        ViewportScaleOption.Fixed("1/64\" = 1'-0\"", 768.0),
        ViewportScaleOption.Fixed("1/128\" = 1'-0\"", 1536.0)
      };
    }

    public static ViewportScaleOption ResolveScaleOption(
      ViewportScaleOption requestedScale,
      IEnumerable<ViewportScaleOption> scaleOptions,
      double regionWidth,
      double regionHeight,
      double maxWidth = DefaultAutoFitMaximumWidth,
      double maxHeight = DefaultAutoFitMaximumHeight
    )
    {
      if (requestedScale == null)
      {
        return null;
      }

      if (!requestedScale.IsAutoFit)
      {
        return requestedScale.IsCustom ? null : requestedScale;
      }

      return scaleOptions
        .Where(scale => !scale.IsAutoFit && !scale.IsCustom)
        .OrderBy(scale => scale.ModelUnitsPerPaperUnit)
        .FirstOrDefault(scale =>
          regionWidth / scale.ModelUnitsPerPaperUnit <= maxWidth &&
          regionHeight / scale.ModelUnitsPerPaperUnit <= maxHeight
        );
    }

    public static string FormatScaleLabel(double customScale, bool compact = false)
    {
      if (customScale <= 0.0 || double.IsNaN(customScale) || double.IsInfinity(customScale))
      {
        return "NTS";
      }

      double modelPerPaper = 1.0 / customScale;
      ViewportScaleOption nearest = CreateStandardScaleOptions()
        .Where(s => !s.IsAutoFit && !s.IsCustom)
        .OrderBy(s => Math.Abs(s.ModelUnitsPerPaperUnit - modelPerPaper) / s.ModelUnitsPerPaperUnit)
        .FirstOrDefault();

      if (nearest != null && Math.Abs(nearest.ModelUnitsPerPaperUnit - modelPerPaper) / nearest.ModelUnitsPerPaperUnit <= 0.02)
      {
        return compact ? nearest.DisplayName.Replace(" = ", "=") : nearest.DisplayName;
      }

      double feetPerInch = modelPerPaper / 12.0;
      if (feetPerInch >= 10.0)
      {
        return compact
          ? $"1\"={feetPerInch:0.##}'-0\""
          : $"1\" = {feetPerInch:0.##}'-0\"";
      }

      return $"1:{modelPerPaper:0.##}";
    }

    public static ObjectId CreateViewportFromRegion(
      Database db,
      string layoutName,
      Point3d topRightCorner,
      Extents3d regionExtents,
      double customScale,
      string layerName = "DEFPOINTS",
      double twistAngle = 0.0
    )
    {
      double regionWidth = regionExtents.MaxPoint.X - regionExtents.MinPoint.X;
      double regionHeight = regionExtents.MaxPoint.Y - regionExtents.MinPoint.Y;
      if (regionWidth <= Tolerance.Global.EqualPoint || regionHeight <= Tolerance.Global.EqualPoint)
      {
        throw new InvalidOperationException("Viewport region must have non-zero width and height.");
      }
      if (customScale <= 0.0)
      {
        throw new InvalidOperationException("Viewport scale must be positive.");
      }

      double viewportWidth = regionWidth * customScale;
      double viewportHeight = regionHeight * customScale;
      Point3d paperCenter = new Point3d(
        topRightCorner.X - viewportWidth / 2.0,
        topRightCorner.Y - viewportHeight / 2.0,
        0.0
      );
      Point3d viewTarget = new Point3d(
        regionExtents.MinPoint.X + regionWidth / 2.0,
        regionExtents.MinPoint.Y + regionHeight / 2.0,
        0.0
      );

      return CreateViewportExact(
        db,
        layoutName,
        paperCenter,
        viewportWidth,
        viewportHeight,
        viewTarget,
        new Point2d(0.0, 0.0),
        regionHeight,
        customScale,
        twistAngle,
        layerName
      );
    }

    public static ObjectId CreateViewportExact(
      Database db,
      string layoutName,
      Point3d paperCenter,
      double paperWidth,
      double paperHeight,
      Point3d viewTarget,
      Point2d viewCenter,
      double viewHeight,
      double customScale,
      double twistAngle = 0.0,
      string layerName = "E-VPORT"
    )
    {
      using (Transaction tr = db.TransactionManager.StartTransaction())
      {
        DBDictionary layoutDictionary = tr.GetObject(
          db.LayoutDictionaryId,
          OpenMode.ForRead
        ) as DBDictionary;
        if (layoutDictionary == null || !layoutDictionary.Contains(layoutName))
        {
          throw new InvalidOperationException($"Layout '{layoutName}' does not exist.");
        }

        Layout layout = tr.GetObject(
          layoutDictionary.GetAt(layoutName),
          OpenMode.ForRead
        ) as Layout;
        BlockTableRecord paperSpace = tr.GetObject(
          layout.BlockTableRecordId,
          OpenMode.ForWrite
        ) as BlockTableRecord;

        string targetLayer = string.IsNullOrWhiteSpace(layerName) ? "DEFPOINTS" : layerName;
        EnsureViewportLayer(db, tr, targetLayer);

        ObjectId createdId;
        using (Viewport viewport = new Viewport())
        {
          viewport.CenterPoint = paperCenter;
          viewport.Width = paperWidth;
          viewport.Height = paperHeight;

          createdId = paperSpace.AppendEntity(viewport);
          tr.AddNewlyCreatedDBObject(viewport, true);

          // AutoCAD resets most view properties when a new viewport is appended.
          // Configure the model view only after the viewport belongs to the database.
          viewport.Layer = targetLayer;
          viewport.On = false;
          viewport.ViewDirection = Vector3d.ZAxis;
          viewport.ViewTarget = viewTarget;
          viewport.ViewCenter = viewCenter;
          viewport.TwistAngle = twistAngle;
          viewport.ViewHeight = viewHeight > 0.0 ? viewHeight : (paperHeight / customScale);
          viewport.CustomScale = customScale;
          viewport.On = true;
          viewport.Locked = true;
        }

        tr.Commit();
        return createdId;
      }
    }

    private static void EnsureViewportLayer(Database db, Transaction tr, string layerName)
    {
      LayerTable layerTable = tr.GetObject(db.LayerTableId, OpenMode.ForRead) as LayerTable;
      if (layerTable.Has(layerName))
      {
        return;
      }

      layerTable.UpgradeOpen();
      using (LayerTableRecord layerRecord = new LayerTableRecord
      {
        Name = layerName,
        Color = Color.FromColorIndex(ColorMethod.ByAci, 7),
        IsPlottable = !string.Equals(layerName, "E-VPORT", StringComparison.OrdinalIgnoreCase) &&
                      !string.Equals(layerName, "DEFPOINTS", StringComparison.OrdinalIgnoreCase)
      })
      {
        layerTable.Add(layerRecord);
        tr.AddNewlyCreatedDBObject(layerRecord, true);
      }
    }
  }
}
