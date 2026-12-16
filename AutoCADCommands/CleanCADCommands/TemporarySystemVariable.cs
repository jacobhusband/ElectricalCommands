using System;
using Application = Autodesk.AutoCAD.ApplicationServices.Core.Application;

namespace AutoCADCleanupTool
{
    internal sealed class TemporarySystemVariable : IDisposable
    {
        private readonly string name;
        private readonly object original;

        public TemporarySystemVariable(string name, object value)
        {
            this.name = name;
            original = Application.GetSystemVariable(name);
            Application.SetSystemVariable(name, value);
        }

        public void Dispose()
        {
            Application.SetSystemVariable(name, original);
        }
    }
}
