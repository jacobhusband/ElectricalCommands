using System;
using System.Collections.Generic;
using Autodesk.AutoCAD.DatabaseServices;

namespace AutoCADCleanupTool
{
    // Cleanup can erase layers or bind XREFs. Restore surviving layers by their original IDs.
    internal sealed class TemporaryLayerAccess : IDisposable
    {
        private readonly Database database;
        private readonly ObjectId current;
        private readonly Dictionary<ObjectId, (bool Frozen, bool Off, bool Locked)> states =
            new Dictionary<ObjectId, (bool, bool, bool)>();

        public TemporaryLayerAccess(Database database)
        {
            this.database = database;
            current = database.Clayer;
            using (var tr = database.TransactionManager.StartTransaction())
            {
                foreach (ObjectId id in (LayerTable)tr.GetObject(database.LayerTableId, OpenMode.ForRead))
                {
                    var layer = (LayerTableRecord)tr.GetObject(id, OpenMode.ForRead);
                    states.Add(id, (layer.IsFrozen, layer.IsOff, layer.IsLocked));
                }
                tr.Commit();
            }
        }

        public void Dispose()
        {
            using (var tr = database.TransactionManager.StartTransaction())
            {
                if (current.IsValid && !current.IsErased && database.Clayer != current)
                    database.Clayer = current;
                foreach (var entry in states)
                {
                    if (!entry.Key.IsValid || entry.Key.IsErased) continue;
                    var layer = (LayerTableRecord)tr.GetObject(entry.Key, OpenMode.ForRead);
                    var state = entry.Value;
                    if (layer.IsFrozen == state.Frozen && layer.IsOff == state.Off && layer.IsLocked == state.Locked)
                        continue;
                    layer.UpgradeOpen();
                    if (layer.IsFrozen != state.Frozen) layer.IsFrozen = state.Frozen;
                    if (layer.IsOff != state.Off) layer.IsOff = state.Off;
                    if (layer.IsLocked != state.Locked) layer.IsLocked = state.Locked;
                }
                tr.Commit();
            }
        }
    }
}
