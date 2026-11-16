using Autodesk.AutoCAD.DatabaseServices;
using System;
using System.Collections.Generic;
using System.Linq;

namespace AutoCADCleanupTool
{
    public partial class SimplerCommands
    {
        // Core Console has no object enablers for add-ons such as Express Tools ARCTEXT or
        // Civil 3D settings, so their objects load as proxies, and AutoCAD refuses to bind
        // an XREF that contains one. Staged XREF copies drop them before sheets are bound:
        // unused block definitions holding proxies are purged, other proxy entities become
        // the proxy graphics they already plot as, and non-graphic proxy objects are
        // unhooked from their dictionaries so binding never clones them.
        private sealed class ProxyFindings
        {
            internal readonly List<Tuple<ObjectId, ObjectId>> Entities = new List<Tuple<ObjectId, ObjectId>>();
            internal readonly List<Tuple<ObjectId, ObjectId, string>> Objects = new List<Tuple<ObjectId, ObjectId, string>>();
        }

        private static ProxyFindings FindProxies(Database db, Transaction tr)
        {
            var found = new ProxyFindings();
            var visited = new HashSet<ObjectId>();
            Action<ObjectId> visitDictionary = null;
            Action<DBObject> visitExtension = owner =>
            {
                if (owner != null && !owner.ExtensionDictionary.IsNull) visitDictionary(owner.ExtensionDictionary);
            };
            visitDictionary = dictionaryId =>
            {
                if (!visited.Add(dictionaryId) || dictionaryId.IsErased) return;
                if (!(tr.GetObject(dictionaryId, OpenMode.ForRead) is DBDictionary dictionary)) return;
                visitExtension(dictionary);
                foreach (DBDictionaryEntry entry in dictionary)
                {
                    if (entry.Value.IsNull || entry.Value.IsErased) continue;
                    DBObject value = tr.GetObject(entry.Value, OpenMode.ForRead);
                    if (value is ProxyObject) found.Objects.Add(Tuple.Create(entry.Value, dictionaryId, entry.Key));
                    else if (value is DBDictionary) visitDictionary(entry.Value);
                    else visitExtension(value);
                }
            };

            visitDictionary(db.NamedObjectsDictionaryId);
            foreach (ObjectId tableId in new[] { db.LayerTableId, db.TextStyleTableId, db.LinetypeTableId, db.DimStyleTableId,
                                                 db.RegAppTableId, db.UcsTableId, db.ViewTableId, db.ViewportTableId })
            {
                var table = (SymbolTable)tr.GetObject(tableId, OpenMode.ForRead);
                visitExtension(table);
                foreach (ObjectId recordId in table) visitExtension(tr.GetObject(recordId, OpenMode.ForRead));
            }
            var blocks = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            visitExtension(blocks);
            foreach (ObjectId blockId in blocks)
            {
                var block = (BlockTableRecord)tr.GetObject(blockId, OpenMode.ForRead);
                visitExtension(block);
                // Nested XREF contents live in their own staged files.
                if (block.IsFromExternalReference || block.IsFromOverlayReference || block.IsDependent) continue;
                foreach (ObjectId entityId in block)
                {
                    DBObject entity = tr.GetObject(entityId, OpenMode.ForRead);
                    if (entity is ProxyEntity) found.Entities.Add(Tuple.Create(entityId, blockId));
                    visitExtension(entity);
                }
            }
            return found;
        }

        private static object CountProxies(Database db)
        {
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var found = FindProxies(db, tr);
                tr.Commit();
                return new { proxyEntities = found.Entities.Count, proxyObjects = found.Objects.Count };
            }
        }

        private static object StripProxies(Database db)
        {
            var entityClasses = new List<string>();
            var objectClasses = new List<string>();
            var removedBlocks = new List<string>();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var found = FindProxies(db, tr);
                // Proxies often sit in unused block definitions (e.g. an old stamp). They
                // draw nowhere; erase the whole definition as PURGE would, since such
                // proxies usually refuse to be erased one by one.
                var owners = new ObjectIdCollection();
                foreach (ObjectId id in found.Entities.Select(e => e.Item2).Distinct())
                    if (!((BlockTableRecord)tr.GetObject(id, OpenMode.ForRead)).IsLayout) owners.Add(id);
                if (owners.Count > 0) db.Purge(owners);
                var unused = new HashSet<ObjectId>(owners.Cast<ObjectId>());
                foreach (ObjectId blockId in unused)
                {
                    var block = (BlockTableRecord)tr.GetObject(blockId, OpenMode.ForWrite);
                    removedBlocks.Add(block.Name);
                    block.Erase();
                }
                foreach (var item in found.Entities)
                {
                    if (unused.Contains(item.Item2))
                    {
                        entityClasses.Add(((ProxyEntity)tr.GetObject(item.Item1, OpenMode.ForRead, true)).OriginalClassName);
                        continue;
                    }
                    var proxy = (ProxyEntity)tr.GetObject(item.Item1, OpenMode.ForRead);
                    string name = $"{proxy.OriginalClassName} {item.Item1.Handle}";
                    if (proxy.GraphicsMetafileType != GraphicsMetafileType.FullGraphics)
                        throw new InvalidOperationException($"Proxy entity {name} has no stored graphics to keep, so it cannot be replaced without losing what it shows. No drawings were cleaned.");
                    var parts = new DBObjectCollection();
                    proxy.Explode(parts);
                    var block = (BlockTableRecord)tr.GetObject(item.Item2, OpenMode.ForWrite);
                    foreach (DBObject part in parts)
                    {
                        if (part is Entity entity)
                        {
                            block.AppendEntity(entity);
                            tr.AddNewlyCreatedDBObject(entity, true);
                        }
                        else part.Dispose();
                    }
                    proxy.UpgradeOpen();
                    try { proxy.Erase(); }
                    catch (Autodesk.AutoCAD.Runtime.Exception ex)
                    {
                        throw new InvalidOperationException($"Proxy entity {name} does not allow erasing ({ex.ErrorStatus}). No drawings were cleaned.");
                    }
                    entityClasses.Add(proxy.OriginalClassName);
                }
                foreach (var item in found.Objects)
                {
                    var dictionary = (DBDictionary)tr.GetObject(item.Item2, OpenMode.ForWrite);
                    if (!dictionary.Contains(item.Item3)) continue;
                    dictionary.Remove(item.Item3);
                    var proxy = (ProxyObject)tr.GetObject(item.Item1, OpenMode.ForRead);
                    objectClasses.Add(proxy.OriginalClassName);
                    // Unhooked is enough for binding; erase too where the proxy permits it.
                    try { proxy.UpgradeOpen(); proxy.Erase(); }
                    catch (Autodesk.AutoCAD.Runtime.Exception) { }
                }
                var remaining = FindProxies(db, tr);
                if (remaining.Entities.Count > 0 || remaining.Objects.Count > 0)
                    throw new InvalidOperationException($"{remaining.Entities.Count} proxy entities and {remaining.Objects.Count} proxy objects remain after removal. No drawings were cleaned.");
                tr.Commit();
            }
            Func<List<string>, object> summarize = names => names.GroupBy(n => n).OrderByDescending(g => g.Count())
                .ToDictionary(g => g.Key, g => g.Count());
            return new { proxyEntities = entityClasses.Count, entityClasses = summarize(entityClasses),
                         removedUnusedBlocks = removedBlocks,
                         removedObjects = objectClasses.Count, objectClasses = summarize(objectClasses) };
        }
    }
}
