using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;
using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using Acies.AutoCAD.Shared;
using System;
using System.IO;
using System.Linq;

namespace AutoCADCleanupTool
{
    public partial class SimplerCommands
    {
        internal static Point3d[] _lastFoundTitleBlockPoly = null;

        [CommandMethod("CLEANTBLK", CommandFlags.Modal)]
        public static void RunCleanTitleBlock()
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            if (_embeddingDocument != null)
            {
                doc.Editor.WriteMessage("\nWait for the current embedding command to finish.");
                return;
            }

            try
            {
                CleanupCommands.ResetStrictTitleBlockProtection();
                _lastFoundTitleBlockPoly = null;
                if (!CleanupCommands.TryKeepTitleBlock(doc, prepareForCleanup: true)) return;

                // Use the same embedding pipeline, including its no-images completion path.
                _chainFinalizeAfterEmbed = true;
                EmbedImages();
            }
            catch (System.Exception ex)
            {
                _chainFinalizeAfterEmbed = false;
                doc.Editor.WriteMessage($"\nCLEANTBLK failed: {ex.Message}");
            }
        }

        private static void FinalizeManualTitleBlock()
        {
            CleanupCommands.SkipBindDuringFinalize = true;
            CleanupCommands.ForceDetachOriginalXrefs = true;
            CleanupCommands.RunFinalizeStagesSynchronously = true;
            try
            {
                CleanupCommands.FinalizeDrawingCommand();
                if (!CleanupCommands.FinalizeStageFailed) RemoveRemainingXrefs();
            }
            finally
            {
                CleanupCommands.SkipBindDuringFinalize = false;
                CleanupCommands.ForceDetachOriginalXrefs = false;
                CleanupCommands.RunFinalizeStagesSynchronously = false;
            }
        }

        [CommandMethod("ZOOMTOLASTTB", CommandFlags.Modal)]
        public static void ZoomToLastTitleBlock()
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            var ed = doc.Editor;
            var db = doc.Database;

            if (_lastFoundTitleBlockPoly == null || _lastFoundTitleBlockPoly.Length == 0)
            {
                ed.WriteMessage("\nNo title block geometry was stored to zoom to.");
                return;
            }

            try
            {
                // Use a transaction to ensure database operations are stable
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    // Step 1: Ensure we are on a layout tab (not the Model tab).
                    // TILEMODE = 0 means a layout tab is active.
                    if (Convert.ToInt16(Application.GetSystemVariable("TILEMODE")) == 1)
                    {
                        ed.WriteMessage("\nSwitching from Model tab to a Layout tab...");
                        Application.SetSystemVariable("TILEMODE", 0);
                    }

                    // Step 2: Ensure we are in Paper Space, not a floating viewport.
                    // CVPORT = 1 refers to the main paper space viewport.
                    // Any other value means a floating model space viewport is active.
                    if (Convert.ToInt16(Application.GetSystemVariable("CVPORT")) != 1)
                    {
                        ed.WriteMessage("\nActivating Paper Space...");
                        ed.SwitchToPaperSpace();
                    }

                    // Optional: A final check to confirm the state.
                    if (Convert.ToInt16(Application.GetSystemVariable("CVPORT")) != 1)
                    {
                        ed.WriteMessage("\nWarning: Failed to switch to Paper Space. Aborting zoom.");
                        return; // Exit if we couldn't switch
                    }

                    tr.Commit(); // Commit transaction if all is well
                }
            }
            catch (System.Exception ex)
            {
                // This might fail if, for example, there are no layouts.
                ed.WriteMessage($"\nCould not activate Paper Space: {ex.Message}");
            }

            ed.WriteMessage("\nZooming to the title block found at the start of the workflow...");
            CleanupCommands.ZoomToTitleBlock(ed, _lastFoundTitleBlockPoly);
            _lastFoundTitleBlockPoly = null; // Clean up the static variable
        }
    }
}
