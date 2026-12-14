using System;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;

namespace Acies.AutoCAD.Shared
{
    internal sealed class DrawingSpace : IDisposable
    {
        private readonly Document document;
        private readonly string layout;
        private readonly bool modelTab;
        private readonly ObjectId floatingViewport;

        public DrawingSpace(Document document)
        {
            this.document = document;
            layout = LayoutManager.Current.CurrentLayout;
            modelTab = document.Database.TileMode;
            if (!modelTab && Convert.ToInt16(Application.GetSystemVariable("CVPORT")) > 1)
                floatingViewport = document.Editor.CurrentViewportObjectId;
        }

        public void Dispose()
        {
            if (document != Application.DocumentManager.MdiActiveDocument) return;
            var manager = LayoutManager.Current;
            if (manager.CurrentLayout != layout) manager.CurrentLayout = layout;
            if (modelTab) return;

            var editor = document.Editor;
            bool inViewport = Convert.ToInt16(Application.GetSystemVariable("CVPORT")) > 1;
            if (floatingViewport.IsNull || floatingViewport.IsErased)
            {
                if (inViewport) editor.SwitchToPaperSpace();
                return;
            }

            if (!inViewport) editor.SwitchToModelSpace();
            if (editor.CurrentViewportObjectId == floatingViewport) return;
            using (var tr = document.Database.TransactionManager.StartOpenCloseTransaction())
            {
                var viewport = (Viewport)tr.GetObject(floatingViewport, OpenMode.ForRead);
                Application.SetSystemVariable("CVPORT", viewport.Number);
                tr.Commit();
            }
        }
    }
}
