using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;

namespace ElectricalCommands
{
  public partial class GeneralCommands
  {
    private const string ReceptBlockName = "RECEPT";
    private const string AlternateReceptBlockName = "Receptacles";
    private const string ReceptNoteLayerName = "EL-NOTES";
    private const short ReceptNoteLayerColor = 4;
    private const double ReceptModelInchesPerFoot = 12.0;
    internal const double ReceptacleLoadUnitKva = 0.18;
    internal const int DefaultReceptacleCircuitLoadUnits = 7;
    internal const int MaximumReceptacleCircuitLoadUnits = 13;
    internal const double DefaultReceptacleCircuitMaxKva =
      DefaultReceptacleCircuitLoadUnits * ReceptacleLoadUnitKva;
    internal const double MaximumReceptacleCircuitLoadKva =
      MaximumReceptacleCircuitLoadUnits * ReceptacleLoadUnitKva;
    private const double ReceptNoteGapInPaperInches = 0.0625;
    private const double ReceptNoteClearanceInPaperInches = 0.03125;
    private const double ReceptNoteSearchStepInPaperInches = 0.0625;
    private const double ReceptNoteMaximumGapInPaperInches = 0.25;

    [CommandMethod("R", CommandFlags.Modal)]
    public static void PlaceReceptacles()
    {
      Document doc = Application.DocumentManager.MdiActiveDocument;
      if (doc == null)
      {
        return;
      }

      Database db = doc.Database;
      Editor ed = doc.Editor;

      ElectricalDrawingSettingsStore.ScaleSetting scale;
      if (TrySetReceptacleScaleFromActiveViewport(
        db,
        ed,
        out scale,
        out bool isEditingViewport,
        out string viewportScaleError))
      {
        ed.WriteMessage(
          $"\nDrawing scale automatically set to {scale.DisplayText} " +
          "from the active viewport.");
        DraftingPalette.Refresh();
        DraftingPalette.SetStatus(
          $"Scale set to {scale.DisplayText} from the active viewport.");
      }
      else if (isEditingViewport)
      {
        ed.WriteMessage(
          "\nReceptacle placement could not determine the active " +
          $"viewport scale: {viewportScaleError}");
        return;
      }
      else if (!ElectricalDrawingSettingsStore.TryReadScale(db, out scale))
      {
        ed.WriteMessage(
          "\nReceptacle placement requires a drawing scale. " +
          "Run SETSCALE first.");
        return;
      }

      if (!TryReadReceptaclePlacementOptions(
        db,
        out ObjectId blockDefinitionId,
        out string blockName,
        out List<string> visibilityStates,
        out string selectedVisibilityState,
        out string placementOptionsError))
      {
        ed.WriteMessage($"\nCannot start receptacle placement: {placementOptionsError}");
        return;
      }

      double blockScale = ResolveReceptBlockScale(
        scale.PaperInchesPerModelFoot);
      int placedCount = 0;

      if (visibilityStates.Count == 0)
      {
        ed.WriteMessage(
          $"\n{blockName} has no selectable receptacle visibility states. " +
          "The block's default appearance will be used.");
      }
      else
      {
        ed.WriteMessage(
          $"\nReceptacle type set to {selectedVisibilityState}. " +
          "Press S at the insertion-point prompt to change it.");
      }

      while (true)
      {
        string typeDescription = string.IsNullOrWhiteSpace(
          selectedVisibilityState)
          ? blockName
          : selectedVisibilityState;
        string finishDescription = placedCount > 0
          ? " <Enter to finish>"
          : string.Empty;
        PromptPointOptions insertionOptions = new PromptPointOptions(
          $"\nSpecify insertion point for {typeDescription}" +
          (visibilityStates.Count > 0 ? " or [Set]" : string.Empty) +
          $":{finishDescription} ")
        {
          AllowNone = placedCount > 0
        };
        if (visibilityStates.Count > 0)
        {
          insertionOptions.Keywords.Add("Set");
        }

        PromptPointResult insertionResult = ed.GetPoint(insertionOptions);
        if (insertionResult.Status == PromptStatus.Keyword &&
            string.Equals(
              insertionResult.StringResult,
              "Set",
              StringComparison.OrdinalIgnoreCase))
        {
          if (!TryPromptReceptacleVisibilityState(
            ed,
            visibilityStates,
            selectedVisibilityState,
            out selectedVisibilityState))
          {
            return;
          }
          continue;
        }

        if (insertionResult.Status != PromptStatus.OK)
        {
          return;
        }

        Point3d insertionPointUcs = insertionResult.Value;
        PromptPointOptions orientationOptions = new PromptPointOptions(
          "\nSpecify orientation for receptacle: ")
        {
          BasePoint = insertionPointUcs,
          UseBasePoint = true,
          AllowNone = false
        };
        PromptPointResult orientationResult = ed.GetPoint(
          orientationOptions);
        if (orientationResult.Status != PromptStatus.OK)
        {
          return;
        }

        Vector3d ucsDirection =
          orientationResult.Value - insertionPointUcs;
        if (ucsDirection.Length < 1e-6)
        {
          ed.WriteMessage(
            "\nOrientation point cannot be identical to insertion point.");
          continue;
        }

        Matrix3d ucsToWcs = ed.CurrentUserCoordinateSystem;
        Point3d insertionPoint = insertionPointUcs.TransformBy(ucsToWcs);
        Vector3d wcsDirection = ucsDirection.TransformBy(ucsToWcs);
        double blockRotation =
          Math.Atan2(wcsDirection.Y, wcsDirection.X) - (Math.PI / 2.0);

        try
        {
          InsertReceptacleBlock(
            db,
            blockDefinitionId,
            insertionPoint,
            blockRotation,
            blockScale,
            selectedVisibilityState);
          placedCount++;
          ed.WriteMessage(
            $"\nPlaced {typeDescription} receptacle " +
            $"at {scale.DisplayText}. Continue placing or press Enter to finish.");
        }
        catch (System.Exception ex)
        {
          ed.WriteMessage(
            $"\nUnable to insert {blockName}: {ex.Message}");
          return;
        }
      }
    }

    private static bool TrySetReceptacleScaleFromActiveViewport(
      Database database,
      Editor editor,
      out ElectricalDrawingSettingsStore.ScaleSetting scale,
      out bool isEditingViewport,
      out string errorMessage)
    {
      scale = null;
      isEditingViewport = false;
      errorMessage = string.Empty;

      if (database.TileMode)
      {
        return false;
      }

      try
      {
        isEditingViewport =
          Convert.ToInt16(Application.GetSystemVariable("CVPORT")) > 1;
      }
      catch (System.Exception ex)
      {
        errorMessage = ex.Message;
        return false;
      }

      if (!isEditingViewport)
      {
        return false;
      }

      double scaleDenominator = ResolveViewportScaleDenominator(
        editor,
        database);
      if (scaleDenominator <= 0.0 ||
          double.IsNaN(scaleDenominator) ||
          double.IsInfinity(scaleDenominator))
      {
        errorMessage = "AutoCAD did not return a valid viewport scale.";
        return false;
      }

      double paperInchesPerModelFoot =
        ReceptModelInchesPerFoot / scaleDenominator;
      string displayText = FormatArchitecturalScale(
        paperInchesPerModelFoot);

      try
      {
        ElectricalDrawingSettingsStore.WriteScale(
          database,
          paperInchesPerModelFoot,
          displayText);
        scale = new ElectricalDrawingSettingsStore.ScaleSetting
        {
          PaperInchesPerModelFoot = paperInchesPerModelFoot,
          DisplayText = displayText,
        };
        return true;
      }
      catch (System.Exception ex)
      {
        errorMessage = ex.Message;
        return false;
      }
    }

    private static bool TryVerifyPanelScheduleWorkbookClosed(
      string workbookPath,
      out string errorMessage)
    {
      errorMessage = string.Empty;
      try
      {
        string fullPath = Path.GetFullPath(workbookPath ?? string.Empty);
        using (FileStream stream = new FileStream(
          fullPath,
          FileMode.Open,
          FileAccess.ReadWrite,
          FileShare.None))
        {
        }
        return true;
      }
      catch (System.Exception ex) when (
        ex is IOException ||
        ex is UnauthorizedAccessException ||
        ex is ArgumentException ||
        ex is NotSupportedException)
      {
        errorMessage =
          "close the linked panel schedule workbook in Excel and make sure " +
          $"it is writable before running RC. ({ex.Message})";
        return false;
      }
    }

    private static bool IsSupportedReceptacleBlock(
      Transaction transaction,
      BlockReference blockReference)
    {
      ObjectId definitionId = blockReference.IsDynamicBlock
        ? blockReference.DynamicBlockTableRecord
        : blockReference.BlockTableRecord;
      BlockTableRecord definition = transaction.GetObject(
        definitionId,
        OpenMode.ForRead) as BlockTableRecord;

      return definition != null && IsSupportedReceptacleName(definition.Name);
    }

    private static bool IsSupportedReceptacleName(string blockName)
    {
      return string.Equals(
          blockName,
          ReceptBlockName,
          StringComparison.OrdinalIgnoreCase) ||
        string.Equals(
          blockName,
          AlternateReceptBlockName,
          StringComparison.OrdinalIgnoreCase);
    }

    private static bool TryResolveReceptBlockDefinition(
      BlockTable blockTable,
      out ObjectId blockDefinitionId,
      out string resolvedBlockName)
    {
      if (blockTable.Has(ReceptBlockName))
      {
        blockDefinitionId = blockTable[ReceptBlockName];
        resolvedBlockName = ReceptBlockName;
        return true;
      }

      if (blockTable.Has(AlternateReceptBlockName))
      {
        blockDefinitionId = blockTable[AlternateReceptBlockName];
        resolvedBlockName = AlternateReceptBlockName;
        return true;
      }

      blockDefinitionId = ObjectId.Null;
      resolvedBlockName = string.Empty;
      return false;
    }

    private static bool TryReadReceptaclePlacementOptions(
      Database database,
      out ObjectId blockDefinitionId,
      out string blockName,
      out List<string> visibilityStates,
      out string currentVisibilityState,
      out string errorMessage)
    {
      blockDefinitionId = ObjectId.Null;
      blockName = string.Empty;
      visibilityStates = new List<string>();
      currentVisibilityState = string.Empty;
      errorMessage = string.Empty;

      try
      {
        using (Transaction transaction =
          database.TransactionManager.StartTransaction())
        {
          BlockTable blockTable = (BlockTable)transaction.GetObject(
            database.BlockTableId,
            OpenMode.ForRead);
          if (!TryResolveReceptBlockDefinition(
            blockTable,
            out blockDefinitionId,
            out blockName))
          {
            errorMessage =
              $"neither block \"{ReceptBlockName}\" nor " +
              $"\"{AlternateReceptBlockName}\" is defined in the current drawing.";
            return false;
          }

          BlockTableRecord currentSpace =
            (BlockTableRecord)transaction.GetObject(
              database.CurrentSpaceId,
              OpenMode.ForWrite);
          BlockReference probeReference = new BlockReference(
            Point3d.Origin,
            blockDefinitionId);
          currentSpace.AppendEntity(probeReference);
          transaction.AddNewlyCreatedDBObject(probeReference, true);

          ReadReceptacleVisibilityStates(
            probeReference,
            visibilityStates,
            out currentVisibilityState);

          // The temporary reference exists only so AutoCAD exposes the dynamic
          // block arguments. Aborting leaves the drawing unchanged.
          transaction.Abort();
        }

        if (visibilityStates.Count > 0 &&
            string.IsNullOrWhiteSpace(currentVisibilityState))
        {
          currentVisibilityState = visibilityStates[0];
        }
        return true;
      }
      catch (System.Exception ex)
      {
        errorMessage = ex.Message;
        return false;
      }
    }

    private static void ReadReceptacleVisibilityStates(
      BlockReference blockReference,
      List<string> visibilityStates,
      out string currentVisibilityState)
    {
      currentVisibilityState = string.Empty;
      if (!blockReference.IsDynamicBlock)
      {
        return;
      }

      DynamicBlockReferenceProperty fallbackProperty = null;
      foreach (DynamicBlockReferenceProperty property in
        blockReference.DynamicBlockReferencePropertyCollection)
      {
        object[] allowedValues;
        try
        {
          allowedValues = property.GetAllowedValues();
        }
        catch
        {
          continue;
        }

        if (allowedValues == null || allowedValues.Length == 0)
        {
          continue;
        }

        bool isVisibilityProperty =
          (property.PropertyName ?? string.Empty).IndexOf(
            "VISIBILITY",
            StringComparison.OrdinalIgnoreCase) >= 0;
        bool containsReceptacleStates = false;
        foreach (object allowedValue in allowedValues)
        {
          if (LooksLikeReceptacleVisibilityState(
            Convert.ToString(allowedValue)))
          {
            containsReceptacleStates = true;
            break;
          }
        }

        if (isVisibilityProperty)
        {
          AddReceptacleVisibilityStates(
            visibilityStates,
            allowedValues);
          currentVisibilityState =
            (Convert.ToString(property.Value) ?? string.Empty).Trim();
          return;
        }

        if (fallbackProperty == null && containsReceptacleStates)
        {
          fallbackProperty = property;
        }
      }

      if (fallbackProperty == null)
      {
        return;
      }

      object[] fallbackValues = fallbackProperty.GetAllowedValues();
      AddReceptacleVisibilityStates(visibilityStates, fallbackValues);
      currentVisibilityState =
        (Convert.ToString(fallbackProperty.Value) ?? string.Empty).Trim();
    }

    private static void AddReceptacleVisibilityStates(
      List<string> visibilityStates,
      object[] allowedValues)
    {
      foreach (object allowedValue in allowedValues)
      {
        string state = (Convert.ToString(allowedValue) ?? string.Empty).Trim();
        if (state.Length == 0)
        {
          continue;
        }

        bool alreadyAdded = false;
        foreach (string existingState in visibilityStates)
        {
          if (string.Equals(
            existingState,
            state,
            StringComparison.OrdinalIgnoreCase))
          {
            alreadyAdded = true;
            break;
          }
        }

        if (!alreadyAdded)
        {
          visibilityStates.Add(state);
        }
      }
    }

    private static bool LooksLikeReceptacleVisibilityState(string value)
    {
      string state = (value ?? string.Empty).Trim();
      return state.StartsWith("DUPLEX", StringComparison.OrdinalIgnoreCase) ||
        state.StartsWith("QUAD", StringComparison.OrdinalIgnoreCase) ||
        state.StartsWith("SIMPLEX", StringComparison.OrdinalIgnoreCase) ||
        state.StartsWith("SPECIAL", StringComparison.OrdinalIgnoreCase);
    }

    private static bool TryPromptReceptacleVisibilityState(
      Editor editor,
      List<string> visibilityStates,
      string currentVisibilityState,
      out string selectedVisibilityState)
    {
      selectedVisibilityState = currentVisibilityState;
      if (visibilityStates == null || visibilityStates.Count == 0)
      {
        return true;
      }

      PromptKeywordOptions typeOptions = new PromptKeywordOptions(
        $"\nSelect receptacle type <{currentVisibilityState}>: ")
      {
        AllowNone = true
      };
      List<string> keywordNames = new List<string>();
      string defaultKeyword = string.Empty;
      for (int index = 0; index < visibilityStates.Count; index++)
      {
        string state = visibilityStates[index];
        string keywordName = $"ReceptacleType{index + 1}";
        string localName = Regex.IsMatch(
          state,
          @"^[A-Za-z][A-Za-z0-9_-]*$")
          ? state
          : keywordName;
        typeOptions.Keywords.Add(
          keywordName,
          localName,
          state,
          true,
          true);
        keywordNames.Add(keywordName);
        if (string.Equals(
          state,
          currentVisibilityState,
          StringComparison.OrdinalIgnoreCase))
        {
          defaultKeyword = keywordName;
        }
      }

      if (defaultKeyword.Length == 0)
      {
        defaultKeyword = keywordNames[0];
      }
      typeOptions.Keywords.Default = defaultKeyword;

      PromptResult typeResult = editor.GetKeywords(typeOptions);
      if (typeResult.Status == PromptStatus.None)
      {
        return true;
      }
      if (typeResult.Status != PromptStatus.OK)
      {
        return false;
      }

      for (int index = 0; index < visibilityStates.Count; index++)
      {
        if (string.Equals(
            typeResult.StringResult,
            keywordNames[index],
            StringComparison.OrdinalIgnoreCase) ||
          string.Equals(
            typeResult.StringResult,
            visibilityStates[index],
            StringComparison.OrdinalIgnoreCase))
        {
          selectedVisibilityState = visibilityStates[index];
          editor.WriteMessage(
            $"\nReceptacle type set to {selectedVisibilityState}.");
          return true;
        }
      }

      editor.WriteMessage("\nThe selected receptacle type was not recognized.");
      return false;
    }

    private static void InsertReceptacleBlock(
      Database database,
      ObjectId blockDefinitionId,
      Point3d insertionPoint,
      double blockRotation,
      double blockScale,
      string visibilityState)
    {
      using (Transaction transaction =
        database.TransactionManager.StartTransaction())
      {
        BlockTableRecord currentSpace =
          (BlockTableRecord)transaction.GetObject(
            database.CurrentSpaceId,
            OpenMode.ForWrite);
        BlockReference blockReference = new BlockReference(
          insertionPoint,
          blockDefinitionId);
        blockReference.SetDatabaseDefaults(database);
        blockReference.ScaleFactors = new Scale3d(blockScale);
        blockReference.Rotation = blockRotation;

        currentSpace.AppendEntity(blockReference);
        transaction.AddNewlyCreatedDBObject(blockReference, true);

        if (!string.IsNullOrWhiteSpace(visibilityState) &&
            !TrySetReceptacleVisibilityState(
              blockReference,
              visibilityState))
        {
          throw new InvalidOperationException(
            $"The block does not expose receptacle type {visibilityState}.");
        }

        AddDefaultAttributes(
          transaction,
          blockDefinitionId,
          blockReference);
        blockReference.RecordGraphicsModified(true);
        transaction.Commit();
      }
    }

    private static bool TrySetReceptacleVisibilityState(
      BlockReference blockReference,
      string visibilityState)
    {
      if (!blockReference.IsDynamicBlock)
      {
        return false;
      }

      DynamicBlockReferenceProperty fallbackProperty = null;
      object fallbackValue = null;
      foreach (DynamicBlockReferenceProperty property in
        blockReference.DynamicBlockReferencePropertyCollection)
      {
        if (property.ReadOnly)
        {
          continue;
        }

        object matchingValue = null;
        object[] allowedValues;
        try
        {
          allowedValues = property.GetAllowedValues();
        }
        catch
        {
          continue;
        }

        foreach (object allowedValue in allowedValues)
        {
          if (string.Equals(
            Convert.ToString(allowedValue),
            visibilityState,
            StringComparison.OrdinalIgnoreCase))
          {
            matchingValue = allowedValue;
            break;
          }
        }

        if (matchingValue == null)
        {
          continue;
        }

        if ((property.PropertyName ?? string.Empty).IndexOf(
          "VISIBILITY",
          StringComparison.OrdinalIgnoreCase) >= 0)
        {
          property.Value = matchingValue;
          return true;
        }

        if (fallbackProperty == null)
        {
          fallbackProperty = property;
          fallbackValue = matchingValue;
        }
      }

      if (fallbackProperty != null)
      {
        fallbackProperty.Value = fallbackValue;
        return true;
      }
      return false;
    }

    private static void AddCircuitLabelsToReceptacles(
      Database database,
      Editor editor,
      ObjectId[] receptacleIds,
      double paperInchesPerModelFoot,
      string panelName,
      string circuitNumber)
    {
      string panelCircuitLabel = BuildPanelLabel(panelName) + circuitNumber;
      double blockScale = ResolveReceptBlockScale(paperInchesPerModelFoot);
      double textHeight = ResolveHomerunSymbolSize(paperInchesPerModelFoot);
      double noteGap = ReceptNoteGapInPaperInches * blockScale;
      double noteClearance =
        ReceptNoteClearanceInPaperInches * blockScale;
      double noteSearchStep = Math.Max(
        ReceptNoteSearchStepInPaperInches * blockScale,
        textHeight * 0.65);
      double noteMaximumGap = Math.Max(
        noteGap,
        ReceptNoteMaximumGapInPaperInches * blockScale);

      try
      {
        ObjectId noteLayerId = EnsureReceptNoteLayer(database);
        ObjectId textStyleId = EnsureHomerunTextStyle(database);
        int labeledCount = 0;
        int skippedCount = 0;
        int alternatePositionCount = 0;
        List<Extents3d> placedLabelExtents = new List<Extents3d>();

        using (Transaction transaction =
          database.TransactionManager.StartTransaction())
        {
          foreach (ObjectId receptacleId in receptacleIds)
          {
            BlockReference blockReference = transaction.GetObject(
              receptacleId,
              OpenMode.ForRead,
              false) as BlockReference;
            if (blockReference == null ||
                !IsSupportedReceptacleBlock(transaction, blockReference))
            {
              skippedCount++;
              continue;
            }

            BlockTableRecord receptacleSpace = transaction.GetObject(
              blockReference.OwnerId,
              OpenMode.ForWrite,
              false) as BlockTableRecord;
            if (receptacleSpace == null)
            {
              skippedCount++;
              continue;
            }

            Vector3d facingDirection = Vector3d.YAxis.TransformBy(
              blockReference.BlockTransform);
            double planarLength = Math.Sqrt(
              facingDirection.X * facingDirection.X +
              facingDirection.Y * facingDirection.Y);
            if (planarLength < 1e-9)
            {
              skippedCount++;
              continue;
            }

            Vector3d noteDirection = new Vector3d(
              facingDirection.X / planarLength,
              facingDirection.Y / planarLength,
              0.0);
            double facingAngle = Math.Atan2(
              noteDirection.Y,
              noteDirection.X);
            ResolveReceptNoteOrientation(
              facingAngle,
              out double noteRotationDegrees,
              out AttachmentPoint noteAttachment);

            Point3d noteLocation = ResolveReceptNoteLocation(
              blockReference,
              blockReference.Position,
              noteDirection,
              noteGap);
            MText panelLabel = CreateReceptPanelLabel(
              database,
              noteLocation,
              noteRotationDegrees * Math.PI / 180.0,
              textHeight,
              EscapeMTextPlainText(panelCircuitLabel),
              noteLayerId,
              textStyleId,
              noteAttachment);
            receptacleSpace.AppendEntity(panelLabel);
            transaction.AddNewlyCreatedDBObject(panelLabel, true);
            if (blockReference.OwnerId == database.CurrentSpaceId &&
              PlaceReceptPanelLabelWithoutOverlap(
              editor,
              transaction,
              blockReference,
              panelLabel,
              noteDirection,
              noteGap,
              noteClearance,
              noteSearchStep,
              noteMaximumGap,
              placedLabelExtents))
            {
              alternatePositionCount++;
            }

            if (TryGetReceptLabelExtents(panelLabel, out Extents3d labelExtents))
            {
              placedLabelExtents.Add(labelExtents);
            }
            labeledCount++;
          }

          transaction.Commit();
        }

        editor.WriteMessage(
          $"\nAdded circuit label {panelCircuitLabel} to " +
          $"{labeledCount} receptacle(s)." +
          (alternatePositionCount > 0
            ? $" Placed {alternatePositionCount} label(s) in alternate " +
              "positions to avoid nearby objects."
            : string.Empty) +
          (skippedCount > 0
            ? $" Skipped {skippedCount} receptacle(s)."
            : string.Empty));
      }
      catch (System.Exception ex)
      {
        editor.WriteMessage(
          $"\nUnable to circuit selected receptacles: {ex.Message}");
      }
    }

    private static void ResolveReceptNoteOrientation(
      double facingAngle,
      out double noteRotationDegrees,
      out AttachmentPoint noteAttachment)
    {
      double degrees = (facingAngle * 180.0 / Math.PI) % 360.0;
      if (degrees < 0)
      {
        degrees += 360.0;
      }

      if (degrees >= 45.0 && degrees < 135.0)
      {
        // Facing North (+Y)
        noteRotationDegrees = 90.0;
        noteAttachment = AttachmentPoint.MiddleLeft;
      }
      else if (degrees >= 135.0 && degrees < 225.0)
      {
        // Facing West (-X)
        noteRotationDegrees = 0.0;
        noteAttachment = AttachmentPoint.MiddleRight;
      }
      else if (degrees >= 225.0 && degrees < 315.0)
      {
        // Facing South (-Y)
        noteRotationDegrees = 270.0;
        noteAttachment = AttachmentPoint.MiddleLeft;
      }
      else
      {
        // Facing East (+X)
        noteRotationDegrees = 0.0;
        noteAttachment = AttachmentPoint.MiddleLeft;
      }
    }

    private static double ResolveReceptBlockScale(
      double paperInchesPerModelFoot)
    {
      return ReceptModelInchesPerFoot / paperInchesPerModelFoot;
    }

    private static ObjectId EnsureReceptNoteLayer(Database database)
    {
      using (Transaction transaction =
        database.TransactionManager.StartTransaction())
      {
        LayerTable layers = (LayerTable)transaction.GetObject(
          database.LayerTableId,
          OpenMode.ForRead);

        if (layers.Has(ReceptNoteLayerName))
        {
          ObjectId existingId = layers[ReceptNoteLayerName];
          transaction.Commit();
          return existingId;
        }

        layers.UpgradeOpen();
        LayerTableRecord layer = new LayerTableRecord
        {
          Name = ReceptNoteLayerName,
          Color = Color.FromColorIndex(
            ColorMethod.ByAci,
            ReceptNoteLayerColor)
        };
        ObjectId layerId = layers.Add(layer);
        transaction.AddNewlyCreatedDBObject(layer, true);
        transaction.Commit();
        return layerId;
      }
    }

    private static Point3d ResolveReceptNoteLocation(
      BlockReference blockReference,
      Point3d insertionPoint,
      Vector3d noteDirection,
      double gap)
    {
      try
      {
        Extents3d extents = blockReference.GeometricExtents;
        Point3d center = new Point3d(
          (extents.MinPoint.X + extents.MaxPoint.X) / 2.0,
          (extents.MinPoint.Y + extents.MaxPoint.Y) / 2.0,
          insertionPoint.Z);
        double halfWidth =
          (extents.MaxPoint.X - extents.MinPoint.X) / 2.0;
        double halfHeight =
          (extents.MaxPoint.Y - extents.MinPoint.Y) / 2.0;
        double distanceToEdge =
          Math.Abs(noteDirection.X) * halfWidth +
          Math.Abs(noteDirection.Y) * halfHeight;

        return center + noteDirection * (distanceToEdge + gap);
      }
      catch
      {
        return insertionPoint + noteDirection * gap;
      }
    }

    private static bool PlaceReceptPanelLabelWithoutOverlap(
      Editor editor,
      Transaction transaction,
      BlockReference blockReference,
      MText panelLabel,
      Vector3d preferredDirection,
      double gap,
      double clearance,
      double searchStep,
      double maximumGap,
      IList<Extents3d> additionalObstacleExtents)
    {
      double planarLength = Math.Sqrt(
        preferredDirection.X * preferredDirection.X +
        preferredDirection.Y * preferredDirection.Y);
      if (planarLength < 1e-9)
      {
        return false;
      }

      Vector3d forward = new Vector3d(
        preferredDirection.X / planarLength,
        preferredDirection.Y / planarLength,
        0.0);
      Vector3d[] directions = BuildReceptLabelCandidateDirections(forward);

      Point3d bestLocation = panelLabel.Location;
      double bestRotation = panelLabel.Rotation;
      AttachmentPoint bestAttachment = panelLabel.Attachment;
      double bestPenalty = double.MaxValue;
      int bestCandidateIndex = 0;
      int candidateIndex = 0;
      double safeSearchStep = Math.Max(searchStep, 1e-6);
      double safeMaximumGap = Math.Max(gap, maximumGap);
      int radialStepCount = Math.Max(
        0,
        (int)Math.Ceiling((safeMaximumGap - gap) / safeSearchStep));

      for (int stepIndex = 0;
           stepIndex <= radialStepCount;
           stepIndex++)
      {
        double candidateGap = Math.Min(
          safeMaximumGap,
          gap + stepIndex * safeSearchStep);
        for (int directionIndex = 0;
             directionIndex < directions.Length;
             directionIndex++)
        {
          Vector3d direction = directions[directionIndex];
          ResolveReceptNoteOrientation(
            Math.Atan2(direction.Y, direction.X),
            out double rotationDegrees,
            out AttachmentPoint attachment);

          panelLabel.Location = ResolveReceptNoteLocation(
            blockReference,
            blockReference.Position,
            direction,
            candidateGap);
          panelLabel.Rotation = rotationDegrees * Math.PI / 180.0;
          panelLabel.Attachment = attachment;

          if (!TryGetReceptLabelExtents(
            panelLabel,
            out Extents3d candidateExtents))
          {
            ApplyReceptLabelPlacement(
              panelLabel,
              bestLocation,
              bestRotation,
              bestAttachment);
            return false;
          }

          Extents3d clearanceExtents = ExpandReceptLabelExtents(
            candidateExtents,
            clearance);
          ReceptLabelObstacleScore obstacleScore =
            MeasureAdditionalReceptLabelObstacles(
            clearanceExtents,
            additionalObstacleExtents);
          obstacleScore.Add(MeasureDrawingReceptLabelObstacles(
            editor,
            transaction,
            clearanceExtents,
            blockReference.ObjectId,
            panelLabel.ObjectId));

          double distanceFraction = safeMaximumGap <= gap + 1e-9
            ? 0.0
            : (candidateGap - gap) / (safeMaximumGap - gap);
          double candidatePenalty = obstacleScore.BuildPenalty(
            clearanceExtents,
            distanceFraction,
            directionIndex);

          if (candidatePenalty < bestPenalty)
          {
            bestPenalty = candidatePenalty;
            bestLocation = panelLabel.Location;
            bestRotation = panelLabel.Rotation;
            bestAttachment = panelLabel.Attachment;
            bestCandidateIndex = candidateIndex;
          }

          if (obstacleScore.ObstacleCount == 0)
          {
            return candidateIndex != 0;
          }

          candidateIndex++;
        }
      }

      ApplyReceptLabelPlacement(
        panelLabel,
        bestLocation,
        bestRotation,
        bestAttachment);
      return bestCandidateIndex != 0;
    }

    private static Vector3d[] BuildReceptLabelCandidateDirections(
      Vector3d forward)
    {
      double eighthTurn = Math.PI / 4.0;
      double[] angleOffsets =
      {
        0.0,
        -eighthTurn,
        eighthTurn,
        -2.0 * eighthTurn,
        2.0 * eighthTurn,
        -3.0 * eighthTurn,
        3.0 * eighthTurn,
        Math.PI,
      };
      Vector3d[] directions = new Vector3d[angleOffsets.Length];
      for (int index = 0; index < angleOffsets.Length; index++)
      {
        directions[index] = forward.RotateBy(
          angleOffsets[index],
          Vector3d.ZAxis);
      }
      return directions;
    }

    private static void ApplyReceptLabelPlacement(
      MText panelLabel,
      Point3d location,
      double rotation,
      AttachmentPoint attachment)
    {
      panelLabel.Location = location;
      panelLabel.Rotation = rotation;
      panelLabel.Attachment = attachment;
    }

    private static bool TryGetReceptLabelExtents(
      MText panelLabel,
      out Extents3d extents)
    {
      try
      {
        extents = panelLabel.GeometricExtents;
        return true;
      }
      catch
      {
        extents = new Extents3d();
        return false;
      }
    }

    private static Extents3d ExpandReceptLabelExtents(
      Extents3d extents,
      double clearance)
    {
      double safeClearance = Math.Max(0.0, clearance);
      return new Extents3d(
        new Point3d(
          Math.Min(extents.MinPoint.X, extents.MaxPoint.X) - safeClearance,
          Math.Min(extents.MinPoint.Y, extents.MaxPoint.Y) - safeClearance,
          Math.Min(extents.MinPoint.Z, extents.MaxPoint.Z)),
        new Point3d(
          Math.Max(extents.MinPoint.X, extents.MaxPoint.X) + safeClearance,
          Math.Max(extents.MinPoint.Y, extents.MaxPoint.Y) + safeClearance,
          Math.Max(extents.MinPoint.Z, extents.MaxPoint.Z)));
    }

    private static ReceptLabelObstacleScore
      MeasureAdditionalReceptLabelObstacles(
      Extents3d candidateExtents,
      IList<Extents3d> additionalObstacleExtents)
    {
      ReceptLabelObstacleScore score = new ReceptLabelObstacleScore();
      if (additionalObstacleExtents == null)
      {
        return score;
      }

      foreach (Extents3d obstacleExtents in additionalObstacleExtents)
      {
        if (ReceptLabelExtentsIntersect(candidateExtents, obstacleExtents))
        {
          score.AddTextObstacle(
            CalculateReceptLabelIntersectionArea(
              candidateExtents,
              obstacleExtents));
        }
      }
      return score;
    }

    private static ReceptLabelObstacleScore
      MeasureDrawingReceptLabelObstacles(
      Editor editor,
      Transaction transaction,
      Extents3d candidateExtents,
      ObjectId receptacleId,
      ObjectId panelLabelId)
    {
      ReceptLabelObstacleScore score = new ReceptLabelObstacleScore();
      try
      {
        Matrix3d wcsToUcs = editor.CurrentUserCoordinateSystem.Inverse();
        double minX = Math.Min(
          candidateExtents.MinPoint.X,
          candidateExtents.MaxPoint.X);
        double maxX = Math.Max(
          candidateExtents.MinPoint.X,
          candidateExtents.MaxPoint.X);
        double minY = Math.Min(
          candidateExtents.MinPoint.Y,
          candidateExtents.MaxPoint.Y);
        double maxY = Math.Max(
          candidateExtents.MinPoint.Y,
          candidateExtents.MaxPoint.Y);
        double z = panelLabelId.IsNull
          ? candidateExtents.MinPoint.Z
          : 0.5 * (
            candidateExtents.MinPoint.Z + candidateExtents.MaxPoint.Z);

        Point3dCollection crossingPolygon = new Point3dCollection
        {
          new Point3d(minX, minY, z).TransformBy(wcsToUcs),
          new Point3d(maxX, minY, z).TransformBy(wcsToUcs),
          new Point3d(maxX, maxY, z).TransformBy(wcsToUcs),
          new Point3d(minX, maxY, z).TransformBy(wcsToUcs)
        };

        PromptSelectionResult selectionResult =
          editor.SelectCrossingPolygon(crossingPolygon);
        if (selectionResult.Status != PromptStatus.OK ||
            selectionResult.Value == null)
        {
          return score;
        }

        foreach (ObjectId selectedId in selectionResult.Value.GetObjectIds())
        {
          if (selectedId == receptacleId || selectedId == panelLabelId)
          {
            continue;
          }

          Entity entity = transaction.GetObject(
            selectedId,
            OpenMode.ForRead,
            false) as Entity;
          bool isText = entity is DBText ||
            entity is MText ||
            entity is MLeader;
          double overlapArea = 0.0;
          if (entity != null)
          {
            try
            {
              overlapArea = CalculateReceptLabelIntersectionArea(
                candidateExtents,
                entity.GeometricExtents);
            }
            catch
            {
            }
          }

          if (isText)
          {
            score.AddTextObstacle(overlapArea);
          }
          else
          {
            score.AddOtherObstacle(overlapArea);
          }
        }
        return score;
      }
      catch
      {
        // Preserve the original placement behavior if AutoCAD cannot perform
        // a crossing selection in the current view or coordinate system.
        return score;
      }
    }

    private static double CalculateReceptLabelIntersectionArea(
      Extents3d first,
      Extents3d second)
    {
      double overlapWidth = Math.Max(
        0.0,
        Math.Min(first.MaxPoint.X, second.MaxPoint.X) -
          Math.Max(first.MinPoint.X, second.MinPoint.X));
      double overlapHeight = Math.Max(
        0.0,
        Math.Min(first.MaxPoint.Y, second.MaxPoint.Y) -
          Math.Max(first.MinPoint.Y, second.MinPoint.Y));
      return overlapWidth * overlapHeight;
    }

    private static bool ReceptLabelExtentsIntersect(
      Extents3d first,
      Extents3d second)
    {
      double firstMinX = Math.Min(first.MinPoint.X, first.MaxPoint.X);
      double firstMaxX = Math.Max(first.MinPoint.X, first.MaxPoint.X);
      double firstMinY = Math.Min(first.MinPoint.Y, first.MaxPoint.Y);
      double firstMaxY = Math.Max(first.MinPoint.Y, first.MaxPoint.Y);
      double secondMinX = Math.Min(second.MinPoint.X, second.MaxPoint.X);
      double secondMaxX = Math.Max(second.MinPoint.X, second.MaxPoint.X);
      double secondMinY = Math.Min(second.MinPoint.Y, second.MaxPoint.Y);
      double secondMaxY = Math.Max(second.MinPoint.Y, second.MaxPoint.Y);

      return firstMinX <= secondMaxX &&
        firstMaxX >= secondMinX &&
        firstMinY <= secondMaxY &&
        firstMaxY >= secondMinY;
    }

    private sealed class ReceptLabelObstacleScore
    {
      internal int TextObstacleCount { get; private set; }
      internal int OtherObstacleCount { get; private set; }
      internal double TextOverlapArea { get; private set; }
      internal double OtherOverlapArea { get; private set; }

      internal int ObstacleCount =>
        TextObstacleCount + OtherObstacleCount;

      internal void AddTextObstacle(double overlapArea)
      {
        TextObstacleCount++;
        TextOverlapArea += Math.Max(0.0, overlapArea);
      }

      internal void AddOtherObstacle(double overlapArea)
      {
        OtherObstacleCount++;
        OtherOverlapArea += Math.Max(0.0, overlapArea);
      }

      internal void Add(ReceptLabelObstacleScore other)
      {
        if (other == null)
        {
          return;
        }
        TextObstacleCount += other.TextObstacleCount;
        OtherObstacleCount += other.OtherObstacleCount;
        TextOverlapArea += other.TextOverlapArea;
        OtherOverlapArea += other.OtherOverlapArea;
      }

      internal double BuildPenalty(
        Extents3d candidateExtents,
        double distanceFraction,
        int directionIndex)
      {
        double candidateArea = Math.Max(
          1e-9,
          Math.Abs(
            (candidateExtents.MaxPoint.X - candidateExtents.MinPoint.X) *
            (candidateExtents.MaxPoint.Y - candidateExtents.MinPoint.Y)));
        double overlapPenalty =
          (TextOverlapArea + OtherOverlapArea * 4.0) / candidateArea;
        return overlapPenalty * 100.0 +
          TextObstacleCount * 0.5 +
          OtherObstacleCount * 8.0 +
          Math.Max(0.0, distanceFraction) * 2.0 +
          Math.Max(0, directionIndex) * 0.02;
      }
    }

    private sealed class ReceptacleLoadItem
    {
      internal ObjectId ObjectId { get; set; }
      internal Point3d Position { get; set; }
      internal int LoadUnits { get; set; }
    }

    private sealed class RoomReceptacleSelection
    {
      internal string RoomName { get; set; } = string.Empty;
      internal ObjectId SourceBoundaryId { get; set; }
      internal ElectricalDrawingSettingsStore.RoomBoundarySetting SavedRoom
      {
        get;
        set;
      }
      internal List<ObjectId> ReceptacleIds { get; } =
        new List<ObjectId>();
    }

    private sealed class TaggedRoomBoundary
    {
      internal ObjectId ObjectId { get; set; }
      internal string RoomName { get; set; } = string.Empty;
      internal Point3d BasePoint { get; set; }
      internal List<Point2d> RelativeBoundary { get; set; } =
        new List<Point2d>();
    }

    private sealed class PendingRoomCircuitGroup
    {
      internal string RoomName { get; set; } = string.Empty;
      internal ReceptacleCircuitGroup Group { get; set; }
      internal RoomCircuitSummary Summary { get; set; }
    }

    private sealed class RoomCircuitSummary
    {
      internal string RoomName { get; set; } = string.Empty;
      internal List<string> Circuits { get; } = new List<string>();
    }

    private sealed class ReceptacleCircuitGroup
    {
      internal List<ReceptacleLoadItem> Items { get; set; } =
        new List<ReceptacleLoadItem>();
      internal int LoadUnits { get; set; }

      internal ObjectId[] GetObjectIds()
      {
        ObjectId[] objectIds = new ObjectId[Items.Count];
        for (int index = 0; index < Items.Count; index++)
        {
          objectIds[index] = Items[index].ObjectId;
        }
        return objectIds;
      }
    }

    private sealed class ReceptacleGroupingPlan
    {
      internal List<ReceptacleCircuitGroup> Groups { get; set; } =
        new List<ReceptacleCircuitGroup>();
      internal int LoadBalanceScore { get; set; }
      internal double SpatialCost { get; set; }
    }

    private static MText CreateReceptPanelLabel(
      Database database,
      Point3d location,
      double rotation,
      double textHeight,
      string contents,
      ObjectId layerId,
      ObjectId textStyleId,
      AttachmentPoint attachment)
    {
      MText text = new MText();
      text.SetDatabaseDefaults(database);
      text.LayerId = layerId;
      text.ColorIndex = 256;
      text.Location = location;
      text.Contents = contents;
      text.Attachment = attachment;
      text.TextHeight = textHeight;
      text.Width = 0.0;
      text.Rotation = rotation;
      text.Annotative = AnnotativeStates.False;
      text.TextStyleId = textStyleId;
      return text;
    }

    private static void AddDefaultAttributes(
      Transaction transaction,
      ObjectId blockDefinitionId,
      BlockReference blockReference)
    {
      BlockTableRecord blockDefinition =
        (BlockTableRecord)transaction.GetObject(
          blockDefinitionId,
          OpenMode.ForRead);

      foreach (ObjectId entityId in blockDefinition)
      {
        AttributeDefinition attributeDefinition =
          transaction.GetObject(
            entityId,
            OpenMode.ForRead) as AttributeDefinition;

        if (attributeDefinition == null || attributeDefinition.Constant)
        {
          continue;
        }

        AttributeReference attributeReference = new AttributeReference();
        attributeReference.SetAttributeFromBlock(
          attributeDefinition,
          blockReference.BlockTransform);
        attributeReference.TextString = attributeDefinition.TextString;

        blockReference.AttributeCollection.AppendAttribute(attributeReference);
        transaction.AddNewlyCreatedDBObject(attributeReference, true);
      }
    }
  }
}
