using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;
using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace AutoCADCleanupTool
{
    public partial class CleanupCommands
    {
        // STAGE 1: Get snapshots, bind, and queue the main cleanup command.
        [CommandMethod("FINALIZE")]
        public static void FinalizeDrawingCommand()
        {
            Document doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            using (doc.LockDocument())
            {
                Database db = doc.Database;
                Editor ed = doc.Editor;
                bool strictProtection = StrictTitleBlockProtectionActive;
                bool useClassicBind = UseClassicBindDuringFinalize;
                bool insertBind = !useClassicBind;
                ObjectId protectedXrefId = ProtectedTitleBlockXrefId;
                StrictTitleBlockBindFailed = false;
                AbortRemainingXrefDetach = false;
                FinalizeStageFailed = false;
                string protectedNameAtScan = ProtectedTitleBlockName;
                string protectedPathAtScan = ProtectedTitleBlockPath;

                _blockIdsBeforeBind.Clear();
                _originalXrefIds.Clear();
                _imageDefsToPurge.Clear();

                SimplerCommands.DetachSpecialXrefs();

                ResolveConvertAndReloadAllXrefs(db, ed);

                ed.WriteMessage("\n--- Stage 1: Analyzing and Binding... ---");
            if (useClassicBind)
            {
                ed.WriteMessage("\nCLEANCAD color-preserve mode: using classic bind so bound layers keep XREF prefixes such as 'xref$0$Layer'.");
            }

            try
            {
                if (strictProtection && protectedXrefId.IsNull)
                {
                    MarkStrictBindFailureAndAbortDetach(
                        ed,
                        db,
                        "protected titleblock XREF id was not initialized",
                        ProtectedTitleBlockName,
                        ProtectedTitleBlockPath,
                        "MissingId");
                    return;
                }

                int bindCount = 0;
                bool protectedDwgRefreshActive = false;

                if (strictProtection)
                {
                    if (!TryGetXrefState(db, protectedXrefId, out XrefState stateBeforeRefresh) ||
                        !stateBeforeRefresh.Exists ||
                        !stateBeforeRefresh.IsExternal)
                    {
                        string statusDetail = stateBeforeRefresh.Exists
                            ? stateBeforeRefresh.StatusText
                            : "Missing";
                        string rawPathDetail = stateBeforeRefresh.Exists
                            ? stateBeforeRefresh.PathName
                            : protectedPathAtScan;
                        MarkStrictBindFailureAndAbortDetach(
                            ed,
                            db,
                            "protected titleblock is not a DWG XREF",
                            protectedNameAtScan,
                            rawPathDetail,
                            statusDetail);
                        return;
                    }

                    protectedNameAtScan = stateBeforeRefresh.Name ?? protectedNameAtScan;
                    protectedPathAtScan = stateBeforeRefresh.PathName ?? protectedPathAtScan;

                    if (!stateBeforeRefresh.IsDwg)
                    {
                        ed.WriteMessage(
                            $"\nCLEANCAD strict mode: protected titleblock '{protectedNameAtScan}' is not a DWG XREF. Skipping the pre-bind refresh/rebind path for this reference.");
                    }
                    else
                    {
                        protectedDwgRefreshActive = true;

                        if (!stateBeforeRefresh.IsResolved)
                        {
                            ed.WriteMessage(
                                $"\nProtected titleblock '{protectedNameAtScan}' is unresolved. Attempting one XREF reload...");
                            TryReloadXrefDefinition(db, ed, protectedXrefId);
                        }

                        string refreshFailure;
                        if (!TryRefreshProtectedTitleBlockForBind(
                            db,
                            ed,
                            ref protectedXrefId,
                            ref protectedNameAtScan,
                            ref protectedPathAtScan,
                            ProtectedTitleBlockLayoutName,
                            out refreshFailure))
                        {
                            MarkStrictBindFailureAndAbortDetach(
                                ed,
                                db,
                                $"failed to refresh protected titleblock before bind ({refreshFailure})",
                                protectedNameAtScan,
                                protectedPathAtScan,
                                "RefreshFailed");
                            return;
                        }

                        if (!TryGetXrefState(db, protectedXrefId, out XrefState refreshedState) ||
                            !refreshedState.Exists ||
                            !refreshedState.IsExternal ||
                            !refreshedState.IsResolved ||
                            !refreshedState.IsDwg ||
                            refreshedState.IsOverlay)
                        {
                            MarkStrictBindFailureAndAbortDetach(
                                ed,
                                db,
                                "protected titleblock did not become an attached, bindable DWG XREF after refresh",
                                protectedNameAtScan,
                                protectedPathAtScan,
                                refreshedState.StatusText);
                            return;
                        }

                        protectedNameAtScan = refreshedState.Name;
                        protectedPathAtScan = refreshedState.PathName;
                        EnableStrictTitleBlockProtection(
                            protectedXrefId,
                            refreshedState.Name,
                            refreshedState.PathName,
                            ProtectedTitleBlockLayoutName);
                        ed.WriteMessage(
                            $"\nCLEANCAD strict mode: titleblock '{refreshedState.Name}' was refreshed and queued for bind.");
                    }
                }

                using (Transaction trans = db.TransactionManager.StartTransaction())
                {
                    BlockTable bt = trans.GetObject(db.BlockTableId, OpenMode.ForRead) as BlockTable;
                    foreach (ObjectId btrId in bt)
                    {
                        _blockIdsBeforeBind.Add(btrId);
                        var btr = trans.GetObject(btrId, OpenMode.ForRead) as BlockTableRecord;
                        if (btr == null)
                        {
                            continue;
                        }

                        if ((!btr.IsFromExternalReference && !btr.IsFromOverlayReference) || !btr.IsResolved)
                        {
                            continue;
                        }

                        if (IsDwgXrefDefinition(btr))
                        {
                            _originalXrefIds.Add(btrId);
                        }
                    }

                    trans.Commit();
                }

                ed.WriteMessage($"\nFound {_blockIdsBeforeBind.Count} total blocks and {_originalXrefIds.Count} DWG XREFs to bind.");

                if (_originalXrefIds.Count > 0)
                {
                    var idsToBind = new ObjectIdCollection(_originalXrefIds.ToArray());
                    if (!SkipBindDuringFinalize)
                    {
                        if (useClassicBind)
                        {
                            ed.WriteMessage($"\nBinding {idsToBind.Count} DWG reference(s) using classic bind to preserve XREF layer colors...");
                        }
                        else
                        {
                            ed.WriteMessage($"\nBinding {idsToBind.Count} DWG reference(s)...");
                        }

                        bool bindThrew = false;
                        var savedText = SimplerCommands.CaptureXrefJustifiedText(db, _originalXrefIds);
                        try
                        {
                            db.BindXrefs(idsToBind, insertBind);
                            bindCount = idsToBind.Count;
                        }
                        catch (System.Exception bindEx)
                        {
                            bindThrew = true;
                            ed.WriteMessage(
                                $"\nBulk BindXrefs threw '{bindEx.GetType().Name}: {bindEx.Message}'. Will attempt binding XREFs individually...");

                            var unresolvedOrExternal = new List<(ObjectId Id, string Name)>();
                            using (var tr = db.TransactionManager.StartTransaction())
                            {
                                foreach (ObjectId id in idsToBind)
                                {
                                    if (!id.IsValid || id.IsErased) continue;
                                    var btr = tr.GetObject(id, OpenMode.ForRead) as BlockTableRecord;
                                    if (btr == null || !IsDwgXrefDefinition(btr)) continue;
                                    unresolvedOrExternal.Add((id, btr.Name ?? "unknown"));
                                }
                                tr.Commit();
                            }

                            int individualSuccessCount = 0;
                            foreach (var item in unresolvedOrExternal)
                            {
                                try
                                {
                                    var singleColl = new ObjectIdCollection(new[] { item.Id });
                                    db.BindXrefs(singleColl, insertBind);
                                    individualSuccessCount++;
                                    ed.WriteMessage($"\nSuccessfully bound individual XREF '{item.Name}'.");
                                }
                                catch (System.Exception ex)
                                {
                                    string modeStr = insertBind ? "insert-bind" : "classic bind";
                                    ed.WriteMessage($"\nFailed to bind individual XREF '{item.Name}' with {modeStr}: {ex.Message}");

                                    if (!insertBind)
                                    {
                                        try
                                        {
                                            ed.WriteMessage($"\nRetrying bind for '{item.Name}' using insert-bind fallback...");
                                            var singleColl = new ObjectIdCollection(new[] { item.Id });
                                            db.BindXrefs(singleColl, true);
                                            individualSuccessCount++;
                                            ed.WriteMessage($"\nSuccessfully bound individual XREF '{item.Name}' using insert-bind fallback.");
                                        }
                                        catch (System.Exception exInsert)
                                        {
                                            ed.WriteMessage($"\nFailed to bind individual XREF '{item.Name}' with insert-bind fallback: {exInsert.Message}");
                                        }
                                    }
                                }
                            }
                            bindCount = individualSuccessCount;
                            ed.WriteMessage($"\nIndividual bind completed: successfully bound {individualSuccessCount} reference(s).");
                        }

                        int restoredText = SimplerCommands.RestoreXrefJustifiedText(db, savedText);
                        if (restoredText > 0)
                            ed.WriteMessage($"\nKept {restoredText} justified XREF text position(s) as they plotted before binding.");

                        TryRunCopyFromXrefSourceFallback(db, ed, protectedXrefId);

                        if (bindThrew)
                        {
                            ed.WriteMessage(
                                "\nBulk bind exception was handled by individual bind and/or per-xref copy fallback; continuing post-bind validation.");
                        }
                    }
                    else
                    {
                        ed.WriteMessage("\nSkipping XREF binding per configuration; will detach originals only.");
                    }
                }

                if (protectedDwgRefreshActive && !SkipBindDuringFinalize)
                {
                    if (TryGetXrefState(db, protectedXrefId, out XrefState postBindState) &&
                        postBindState.Exists &&
                        postBindState.IsExternal)
                    {
                        MarkStrictBindFailureAndAbortDetach(
                            ed,
                            db,
                            "titleblock XREF remained external after bind",
                            postBindState.Name,
                            postBindState.PathName,
                            postBindState.StatusText);
                        return;
                    }

                    ed.WriteMessage("\nCLEANCAD strict mode: titleblock bind verification passed.");
                }

                if (bindCount > 0 || ForceDetachOriginalXrefs || _originalXrefIds.Count > 0)
                {
                    if (RunFinalizeStagesSynchronously)
                    {
                        ed.WriteMessage("\nBind complete or skipped. Running cleanup process synchronously...");
                        FinalizeCleanupCommand();
                    }
                    else
                    {
                        ed.WriteMessage("\nBind complete or skipped. Queueing cleanup process...");
                        doc.SendStringToExecute("_-FINALIZE-CLEANUP ", true, false, false);
                    }
                }
                else
                {
                    ed.WriteMessage("\nNo bindable DWG references found.");
                }
            }
            catch (System.Exception ex)
            {
                FinalizeStageFailed = true;
                ed.WriteMessage($"\nAn error occurred during bind: {ex.Message}");
                if (strictProtection)
                {
                    MarkStrictBindFailureAndAbortDetach(
                        ed,
                        db,
                        "bind process threw an exception",
                        ProtectedTitleBlockName,
                        ProtectedTitleBlockPath,
                        ex.GetType().Name);
                }
            }
            finally
            {
                SkipBindDuringFinalize = false;
                UseClassicBindDuringFinalize = false;
                EnableModelspaceXrefCopyFallback = false;
            }
            }
        }

        private static void TryRunCopyFromXrefSourceFallback(Database db, Editor ed, ObjectId protectedXrefId)
        {
            var stillExternal = new List<ObjectId>();
            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    foreach (var id in _originalXrefIds)
                    {
                        if (!id.IsValid || id.IsErased) continue;
                        if (!protectedXrefId.IsNull && id == protectedXrefId) continue;
                        var btr = tr.GetObject(id, OpenMode.ForRead) as BlockTableRecord;
                        if (btr == null) continue;
                        if (!IsDwgXrefDefinition(btr)) continue;
                        stillExternal.Add(id);
                    }
                    tr.Commit();
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nUnable to scan post-bind XREF state: {ex.Message}");
                return;
            }

            if (stillExternal.Count == 0)
            {
                ed.WriteMessage("\nAll DWG XREFs bound successfully.");
                return;
            }

            if (!EnableModelspaceXrefCopyFallback)
            {
                ed.WriteMessage(
                    $"\n{stillExternal.Count} DWG XREF(s) remained external after bind; copy-fallback disabled, leaving them attached.");
                return;
            }

            ed.WriteMessage(
                $"\n--- Stage 1b: Per-xref copy fallback for {stillExternal.Count} unbound modelspace XREF(s) ---");

            int embedded, failed;
            List<XrefEmbedFailure> failures;
            TryEmbedFailedModelspaceXrefs(db, stillExternal, out embedded, out failed, out failures);

            ed.WriteMessage($"\nXREF copy-fallback summary: {embedded} embedded, {failed} failed.");
            if (failures != null)
            {
                foreach (var f in failures)
                {
                    ed.WriteMessage($"\n   * '{f.XrefName}' [{f.Category}]: {f.Reason}");
                }
            }
        }

        private static void MarkStrictBindFailureAndAbortDetach(
            Editor ed,
            Database db,
            string failureDetail,
            string blockName,
            string rawPath,
            string statusText)
        {
            MarkStrictTitleBlockBindFailure();

            string safeBlock = string.IsNullOrWhiteSpace(blockName) ? "<unknown>" : blockName;
            string safeRawPath = string.IsNullOrWhiteSpace(rawPath) ? "<empty>" : rawPath;
            string resolvedPath = ResolveXrefPathForComparison(db, rawPath);
            string safeResolvedPath = string.IsNullOrWhiteSpace(resolvedPath) ? "<unresolved>" : resolvedPath;
            string safeStatus = string.IsNullOrWhiteSpace(statusText) ? "Unknown" : statusText;

            ed.WriteMessage(
                $"\nCLEANCAD strict mode failed: {failureDetail}. Titleblock: '{safeBlock}'. Status: {safeStatus}. Raw path: {safeRawPath}. Resolved path: {safeResolvedPath}.");
            ed.WriteMessage("\nCLEANCAD strict mode: downstream XREF detachment is now aborted for this run.");
        }

        private static bool TryRefreshProtectedTitleBlockForBind(
            Database db,
            Editor ed,
            ref ObjectId protectedXrefId,
            ref string protectedName,
            ref string protectedPath,
            string protectedLayoutName,
            out string failureReason)
        {
            failureReason = string.Empty;

            if (db == null || protectedXrefId.IsNull)
            {
                failureReason = "missing protected xref id";
                return false;
            }

            string sourceName = protectedName ?? string.Empty;
            string sourcePath = protectedPath ?? string.Empty;

            try
            {
                ObjectIdCollection refIds = null;
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    var oldBtr = tr.GetObject(protectedXrefId, OpenMode.ForRead, false, true) as BlockTableRecord;
                    if (oldBtr == null || oldBtr.IsErased)
                    {
                        failureReason = "protected xref definition is missing";
                        tr.Commit();
                        return false;
                    }

                    if (!oldBtr.IsFromExternalReference && !oldBtr.IsFromOverlayReference)
                    {
                        failureReason = "protected xref is no longer external";
                        tr.Commit();
                        return false;
                    }

                    if (!IsDwgXrefDefinition(oldBtr))
                    {
                        failureReason = "protected xref is not a DWG reference";
                        tr.Commit();
                        return false;
                    }

                    sourceName = oldBtr.Name ?? sourceName;
                    sourcePath = oldBtr.PathName ?? sourcePath;
                    refIds = oldBtr.GetBlockReferenceIds(true, true);
                    if (refIds == null || refIds.Count == 0)
                    {
                        failureReason = "protected xref has no block references to preserve";
                        tr.Commit();
                        return false;
                    }
                    tr.Commit();
                }

                string attachPath = ResolveXrefPathForComparison(db, sourcePath);
                if (string.IsNullOrWhiteSpace(attachPath))
                {
                    attachPath = NormalizeXrefPathToken(sourcePath);
                }

                if (string.IsNullOrWhiteSpace(attachPath))
                {
                    failureReason = "no usable source path";
                    return false;
                }

                string uniqueName = GetUniqueXrefBlockName(db, sourceName);
                ObjectId newXrefId = db.AttachXref(attachPath, uniqueName);
                if (newXrefId.IsNull)
                {
                    failureReason = "AttachXref returned null id";
                    return false;
                }

                int retargetedRefs = 0;

                using (var tr = db.TransactionManager.StartTransaction())
                {
                    foreach (ObjectId refId in refIds)
                    {
                        var br = tr.GetObject(refId, OpenMode.ForWrite, false, true) as BlockReference;
                        if (br == null || br.IsErased) continue;

                        var layer = tr.GetObject(br.LayerId, OpenMode.ForRead, false) as LayerTableRecord;
                        bool relock = false;
                        if (layer != null && layer.IsLocked)
                        {
                            layer.UpgradeOpen();
                            layer.IsLocked = false;
                            relock = true;
                        }

                        br.BlockTableRecord = newXrefId;
                        retargetedRefs++;

                        if (relock && layer != null)
                        {
                            layer.IsLocked = true;
                        }
                    }

                    tr.Commit();
                }

                int carriedLayers = CopyXrefLayerOverrides(db, sourceName, uniqueName);
                if (carriedLayers > 0)
                {
                    ed.WriteMessage(
                        $"\nCarried this drawing's overrides for {carriedLayers} '{sourceName}' layer(s) to the refreshed titleblock.");
                }

                try
                {
                    db.DetachXref(protectedXrefId);
                }
                catch (System.Exception detachEx)
                {
                    failureReason = $"failed to detach original titleblock xref ({detachEx.Message})";
                    return false;
                }

                if (!TryGetXrefState(db, newXrefId, out XrefState promotedState) ||
                    !promotedState.Exists ||
                    !promotedState.IsExternal ||
                    !promotedState.IsResolved ||
                    !promotedState.IsDwg)
                {
                    failureReason = "promoted xref state invalid";
                    return false;
                }

                protectedXrefId = newXrefId;
                protectedName = promotedState.Name;
                protectedPath = promotedState.PathName;

                EnableStrictTitleBlockProtection(
                    protectedXrefId,
                    protectedName,
                    protectedPath,
                    protectedLayoutName);

                ed.WriteMessage(
                    $"\nRefreshed protected titleblock XREF '{sourceName}' with a fresh attached definition '{protectedName}' using '{protectedPath}'. Repointed {retargetedRefs} reference(s).");

                return true;
            }
            catch (System.Exception ex)
            {
                failureReason = ex.Message;
                return false;
            }
        }

        /// <summary>
        /// With VISRETAIN, the host keeps its own color/linetype/lineweight/visibility for
        /// each 'xref|layer'. A fresh attachment starts from the xref file's values, so
        /// copy the host's settings across before the original definition is detached.
        /// </summary>
        private static int CopyXrefLayerOverrides(Database db, string oldXrefName, string newXrefName)
        {
            if (!db.Visretain || string.IsNullOrWhiteSpace(oldXrefName) || string.IsNullOrWhiteSpace(newXrefName))
                return 0;

            string oldPrefix = oldXrefName + "|";
            string newPrefix = newXrefName + "|";
            int copied = 0;
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var layers = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
                var linetypes = (LinetypeTable)tr.GetObject(db.LinetypeTableId, OpenMode.ForRead);
                foreach (ObjectId id in layers)
                {
                    var oldLayer = (LayerTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    if (!oldLayer.Name.StartsWith(oldPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                    string newName = newPrefix + oldLayer.Name.Substring(oldPrefix.Length);
                    if (!layers.Has(newName)) continue;

                    var newLayer = (LayerTableRecord)tr.GetObject(layers[newName], OpenMode.ForWrite);
                    // Dependent linetypes are renamed with the xref; others are shared.
                    ObjectId linetypeId = oldLayer.LinetypeObjectId;
                    var linetype = (LinetypeTableRecord)tr.GetObject(linetypeId, OpenMode.ForRead);
                    if (linetype.Name.StartsWith(oldPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        string newLinetype = newPrefix + linetype.Name.Substring(oldPrefix.Length);
                        linetypeId = linetypes.Has(newLinetype) ? linetypes[newLinetype] : newLayer.LinetypeObjectId;
                    }

                    newLayer.Color = oldLayer.Color;
                    newLayer.LinetypeObjectId = linetypeId;
                    newLayer.LineWeight = oldLayer.LineWeight;
                    newLayer.Transparency = oldLayer.Transparency;
                    newLayer.IsPlottable = oldLayer.IsPlottable;
                    newLayer.IsOff = oldLayer.IsOff;
                    if (db.Clayer != newLayer.ObjectId) newLayer.IsFrozen = oldLayer.IsFrozen;
                    copied++;
                }
                tr.Commit();
            }
            return copied;
        }

        private static string GetUniqueXrefBlockName(Database db, string preferred)
        {
            string baseName = string.IsNullOrWhiteSpace(preferred)
                ? "ProtectedTitleBlock"
                : preferred.Trim();
            string candidate = baseName;

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) as BlockTable;
                if (bt == null)
                {
                    tr.Commit();
                    return candidate;
                }

                if (!bt.Has(candidate))
                {
                    tr.Commit();
                    return candidate;
                }

                string suffixBase = baseName + "_TB_ATTACHED";
                if (!bt.Has(suffixBase))
                {
                    tr.Commit();
                    return suffixBase;
                }

                int i = 2;
                while (bt.Has(suffixBase + "_" + i))
                {
                    i++;
                }

                tr.Commit();
                return suffixBase + "_" + i;
            }
        }

        private static bool IsDwgXrefDefinition(BlockTableRecord btr)
        {
            if (btr == null) return false;
            return btr.IsFromExternalReference || btr.IsFromOverlayReference;
        }

        private static void TryReloadXrefDefinition(Database db, Editor ed, ObjectId xrefId)
        {
            if (db == null || xrefId.IsNull) return;

            try
            {
                db.ReloadXrefs(new ObjectIdCollection(new[] { xrefId }));
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\nUnable to reload protected titleblock XREF: {ex.Message}");
            }
        }

        private static bool TryGetXrefState(Database db, ObjectId xrefId, out XrefState state)
        {
            state = XrefState.Missing;
            if (db == null || xrefId.IsNull) return false;

            try
            {
                using (var tr = db.TransactionManager.StartTransaction())
                {
                    if (!xrefId.IsValid || xrefId.IsErased)
                    {
                        tr.Commit();
                        state = XrefState.Missing;
                        return false;
                    }

                    var btr = tr.GetObject(xrefId, OpenMode.ForRead, false, true) as BlockTableRecord;
                    if (btr == null || btr.IsErased)
                    {
                        tr.Commit();
                        state = XrefState.Missing;
                        return false;
                    }

                    state = new XrefState
                    {
                        Exists = true,
                        IsExternal = btr.IsFromExternalReference || btr.IsFromOverlayReference,
                        IsOverlay = btr.IsFromOverlayReference,
                        IsResolved = btr.IsResolved,
                        IsDwg = IsDwgXrefDefinition(btr),
                        Name = btr.Name ?? string.Empty,
                        PathName = btr.PathName ?? string.Empty,
                        StatusText = btr.XrefStatus.ToString()
                    };

                    tr.Commit();
                    return true;
                }
            }
            catch
            {
                state = XrefState.Missing;
                return false;
            }
        }

        private static void ResolveConvertAndReloadAllXrefs(Database db, Editor ed)
        {
            if (db == null || ed == null) return;

            string hostFile = db.Filename;
            string hostDir = null;
            try
            {
                hostDir = Application.GetSystemVariable("DWGPREFIX") as string;
            }
            catch { }

            if (string.IsNullOrWhiteSpace(hostDir) || !Directory.Exists(hostDir))
            {
                try
                {
                    hostDir = Path.GetDirectoryName(hostFile);
                }
                catch { }
            }

            if (string.IsNullOrWhiteSpace(hostDir) || !Directory.Exists(hostDir))
            {
                ed.WriteMessage("\nCLEANCAD: Host drawing folder could not be determined; skipping XREF path resolution.");
                return;
            }

            var idsToReload = new List<ObjectId>();

            using (var tr = db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                foreach (ObjectId btrId in bt)
                {
                    if (!btrId.IsValid || btrId.IsErased) continue;
                    var btr = tr.GetObject(btrId, OpenMode.ForRead) as BlockTableRecord;
                    if (btr == null || (!btr.IsFromExternalReference && !btr.IsFromOverlayReference)) continue;

                    string savedPath = btr.PathName ?? string.Empty;
                    string xrefName = btr.Name ?? "unknown";

                    // Determine if path is relative
                    bool isAbsolute = false;
                    if (!string.IsNullOrWhiteSpace(savedPath))
                    {
                        try
                        {
                            isAbsolute = Path.IsPathRooted(savedPath);
                        }
                        catch { }
                    }

                    string absolutePath = savedPath;
                    if (!isAbsolute && !string.IsNullOrWhiteSpace(savedPath))
                    {
                        try
                        {
                            absolutePath = Path.GetFullPath(Path.Combine(hostDir, savedPath));
                        }
                        catch { }
                    }

                    // Check if file exists. If not, find it via search candidates.
                    bool exists = false;
                    if (!string.IsNullOrWhiteSpace(absolutePath))
                    {
                        try
                        {
                            exists = File.Exists(absolutePath);
                        }
                        catch { }
                    }

                    if (!exists)
                    {
                        string xrefFileName = string.Empty;
                        try { xrefFileName = Path.GetFileName(savedPath); } catch { }
                        if (string.IsNullOrWhiteSpace(xrefFileName)) xrefFileName = xrefName;
                        if (!xrefFileName.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase)) xrefFileName += ".dwg";

                        var candidates = new List<string>
                        {
                            Path.Combine(hostDir, xrefFileName),
                            Path.GetFullPath(Path.Combine(hostDir, "..", "Xrefs", xrefFileName)),
                            Path.GetFullPath(Path.Combine(hostDir, "Xrefs", xrefFileName)),
                            Path.GetFullPath(Path.Combine(hostDir, "..", "..", "Xrefs", xrefFileName))
                        };

                        foreach (var path in candidates)
                        {
                            try
                            {
                                if (File.Exists(path))
                                {
                                    absolutePath = path;
                                    exists = true;
                                    break;
                                }
                            }
                            catch { }
                        }
                    }

                    if (exists)
                    {
                        try
                        {
                            // If the path changed (e.g. from relative to absolute, or resolved to a candidate), update it.
                            if (string.Compare(btr.PathName, absolutePath, StringComparison.OrdinalIgnoreCase) != 0 || !btr.IsResolved)
                            {
                                btr.UpgradeOpen();
                                btr.PathName = absolutePath;
                                idsToReload.Add(btrId);
                                ed.WriteMessage($"\nCLEANCAD: XREF '{xrefName}' path resolved/made absolute to: '{absolutePath}'");
                            }
                        }
                        catch (System.Exception ex)
                        {
                            ed.WriteMessage($"\nCLEANCAD: Failed to update path for XREF '{xrefName}': {ex.Message}");
                        }
                    }
                    else
                    {
                        ed.WriteMessage($"\nCLEANCAD: [Warning] Could not locate drawing file for XREF '{xrefName}'.");
                    }
                }
                tr.Commit();
            }

            if (idsToReload.Count > 0)
            {
                ed.WriteMessage($"\nCLEANCAD: Reloading {idsToReload.Count} resolved XREF(s)...");
                try
                {
                    db.ReloadXrefs(new ObjectIdCollection(idsToReload.ToArray()));
                    ed.WriteMessage("\nCLEANCAD: XREF reload complete.");
                }
                catch (System.Exception ex)
                {
                    ed.WriteMessage($"\nCLEANCAD: Failed to reload XREFs: {ex.Message}");
                }
            }
        }

        private struct XrefState
        {
            internal bool Exists;
            internal bool IsExternal;
            internal bool IsOverlay;
            internal bool IsResolved;
            internal bool IsDwg;
            internal string Name;
            internal string PathName;
            internal string StatusText;

            internal static XrefState Missing => new XrefState
            {
                Exists = false,
                IsExternal = false,
                IsOverlay = false,
                IsResolved = false,
                IsDwg = false,
                Name = string.Empty,
                PathName = string.Empty,
                StatusText = "Missing"
            };
        }
    }
}
