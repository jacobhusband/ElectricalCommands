using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.PlottingServices;
using Autodesk.AutoCAD.Runtime;

namespace ElectricalCommands
{
    public partial class PlotCommands
    {
        private static void PlotToPdf(string paperSize, string message)
        {
            var doc = Application.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            var ed = doc.Editor;
            ed.WriteMessage(message);

            try
            {
                if (doc.Database.TileMode)
                {
                    ed.WriteMessage("\nSelect a paper-space layout before plotting.");
                    return;
                }
                if (PlotFactory.ProcessPlotState != ProcessPlotState.NotPlotting)
                {
                    ed.WriteMessage("\nAnother plot is running. Retry when it finishes.");
                    return;
                }

                var layouts = LayoutManager.Current;
                string layoutName = layouts.CurrentLayout;
                var layoutId = layouts.GetLayoutId(layoutName);
                using var settings = new PlotSettings(false);
                using (var tr = doc.Database.TransactionManager.StartTransaction())
                {
                    settings.CopyFrom((Layout)tr.GetObject(layoutId, OpenMode.ForRead));
                    tr.Commit();
                }

                var validator = PlotSettingsValidator.Current;
                validator.SetPlotConfigurationName(settings, "DWG To PDF.pc3", null);
                validator.RefreshLists(settings);
                var media = validator.GetCanonicalMediaNameList(settings).Cast<string>()
                    .FirstOrDefault(key => string.Equals(validator.GetLocaleMediaName(settings, key),
                        paperSize, StringComparison.OrdinalIgnoreCase) || string.Equals(key,
                        paperSize.Replace(' ', '_'), StringComparison.OrdinalIgnoreCase));
                if (media == null) throw new InvalidOperationException("PDF paper size unavailable: " + paperSize);
                validator.SetCanonicalMediaName(settings, media);
                validator.SetPlotPaperUnits(settings, PlotPaperUnit.Inches);
                validator.SetPlotRotation(settings, PlotRotation.Degrees090);
                validator.SetPlotType(settings, Autodesk.AutoCAD.DatabaseServices.PlotType.Layout);
                validator.SetUseStandardScale(settings, true);
                validator.SetStdScaleType(settings, StdScaleType.StdScale1To1);
                validator.SetPlotOrigin(settings, Point2d.Origin);
                validator.SetCurrentStyleSheet(settings, "510-monochrome.ctb");
                settings.PlotPlotStyles = true;
                settings.PrintLineweights = true;
                settings.ScaleLineweights = false;
                settings.DrawViewportsFirst = true;
                settings.PlotHidden = false;

                using var info = new PlotInfo { Layout = layoutId, OverrideSettings = settings };
                using var check = new PlotInfoValidator { MediaMatchingPolicy = MatchingPolicy.MatchEnabled };
                check.Validate(info);

                string directory = (string)Application.GetSystemVariable("DWGPREFIX");
                if (string.IsNullOrWhiteSpace(directory))
                    directory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                string name = Path.GetFileNameWithoutExtension(doc.Name) + "-" + layoutName;
                name = string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
                string stem = Path.Combine(directory, name);
                string temporary = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".pdf");
                try
                {
                    using (var engine = PlotFactory.CreatePublishEngine())
                    using (var page = new PlotPageInfo())
                    {
                        engine.BeginPlot(null, null);
                        engine.BeginDocument(info, doc.Name, null, 1, true, temporary);
                        engine.BeginPage(page, info, true, null);
                        engine.BeginGenerateGraphics(null);
                        engine.EndGenerateGraphics(null);
                        engine.EndPage(null);
                        engine.EndDocument(null);
                        engine.EndPlot(null);
                    }
                    if (new FileInfo(temporary).Length == 0)
                        throw new IOException("The PDF driver produced an empty file.");

                    for (int copy = 1; ; copy++)
                    {
                        string path = (copy == 1 ? stem : stem + " (" + copy + ")") + ".pdf";
                        try
                        {
                            File.Move(temporary, path);
                        }
                        catch (IOException) when (File.Exists(path)) { continue; }

                        ed.WriteMessage("\nPlotted PDF to " + path);
                        try
                        {
                            using var host = Process.GetCurrentProcess();
                            if (!host.ProcessName.Equals("accoreconsole", StringComparison.OrdinalIgnoreCase))
                                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true, Verb = "open" })?.Dispose();
                        }
                        catch (System.Exception ex)
                        {
                            ed.WriteMessage("\nCould not open the PDF viewer: " + ex.Message);
                        }
                        break;
                    }
                }
                finally
                {
                    if (File.Exists(temporary)) File.Delete(temporary);
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage("\nPDF plot failed: " + ex.Message);
            }
        }

        [CommandMethod("P36", CommandFlags.Modal)]
        public static void Plot36x48()
        {
            PlotToPdf("ARCH full bleed E (36.00 x 48.00 Inches)", "\nStarting 36x48 PDF plot sequence...");
        }

        [CommandMethod("P30", CommandFlags.Modal)]
        public static void Plot30x42()
        {
            PlotToPdf("ARCH full bleed E1 (30.00 x 42.00 Inches)", "\nStarting 30x42 PDF plot sequence...");
        }

        [CommandMethod("P24", CommandFlags.Modal)]
        public static void Plot24x36()
        {
            PlotToPdf("ARCH full bleed D (24.00 x 36.00 Inches)", "\nStarting 24x36 PDF plot sequence...");
        }

        [CommandMethod("P22", CommandFlags.Modal)]
        public static void Plot22x34()
        {
            PlotToPdf("ANSI full bleed D (22.00 x 34.00 Inches)", "\nStarting 22x34 PDF plot sequence...");
        }
    }
}
