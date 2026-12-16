using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using AcApplication = Autodesk.AutoCAD.ApplicationServices.Application;

namespace ElectricalCommands
{
  // Selection reactors only schedule work. Prompting and command dispatch wait
  // for Idle and never interrupt a running command or modal AREALABEL window.
  internal static class AreaLabelSelection
  {
    private static readonly Dictionary<Document, HashSet<ObjectId>> Seen =
      new Dictionary<Document, HashSet<ObjectId>>();
    private static Document _pending;
    private static bool _started;
    private static bool _prompting;

    internal static void Start()
    {
      if (_started || IsDisabled()) return;
      _started = true;
      var documents = AcApplication.DocumentManager;
      foreach (Document document in documents) Attach(document);
      documents.DocumentCreated += OnCreated;
      documents.DocumentToBeDestroyed += OnDestroyed;
      AcApplication.Idle += OnIdle;
    }

    internal static void Stop()
    {
      if (!_started) return;
      AcApplication.Idle -= OnIdle;
      AcApplication.DocumentManager.DocumentCreated -= OnCreated;
      AcApplication.DocumentManager.DocumentToBeDestroyed -= OnDestroyed;
      foreach (Document document in Seen.Keys.ToList()) Detach(document);
      _pending = null;
      _started = false;
    }

    private static bool IsDisabled()
    {
      string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        "Documents", "ProjectManagementApp", "autocad_disabled_commands.txt");
      return File.Exists(path) && File.ReadLines(path)
        .Any(line => string.Equals(line.Trim(), "AREALABEL", StringComparison.OrdinalIgnoreCase));
    }

    private static void Attach(Document document)
    {
      if (Seen.ContainsKey(document)) return;
      Seen[document] = new HashSet<ObjectId>();
      document.ImpliedSelectionChanged += OnSelectionChanged;
    }

    private static void Detach(Document document)
    {
      document.ImpliedSelectionChanged -= OnSelectionChanged;
      Seen.Remove(document);
      if (_pending == document) _pending = null;
    }

    private static void OnCreated(object sender, DocumentCollectionEventArgs e) => Attach(e.Document);
    private static void OnDestroyed(object sender, DocumentCollectionEventArgs e) => Detach(e.Document);

    private static void OnSelectionChanged(object sender, EventArgs e)
    {
      if (!_prompting) _pending = sender as Document;
    }

    private static void OnIdle(object sender, EventArgs e)
    {
      Document document = _pending;
      _pending = null;
      if (document == null || _prompting || document != AcApplication.DocumentManager.MdiActiveDocument ||
          !Seen.ContainsKey(document)) return;
      try
      {
        if (!string.IsNullOrEmpty(document.CommandInProgress) || !document.Editor.IsQuiescent)
        {
          Seen[document].Clear();
          return;
        }
        PromptSelectionResult selection = document.Editor.SelectImplied();
        var selected = new HashSet<ObjectId>();
        if (selection.Status == PromptStatus.OK && selection.Value != null)
        {
          using (Transaction transaction = document.Database.TransactionManager.StartOpenCloseTransaction())
          {
            foreach (ObjectId id in selection.Value.GetObjectIds())
            {
              if (id.IsNull || !id.IsValid || id.IsErased) continue;
              var entity = transaction.GetObject(id, OpenMode.ForRead) as Entity;
              if (AreaLabelBlockStore.IsRoomBlock(entity, transaction)) selected.Add(id);
            }
          }
        }
        bool newlySelected = selected.Except(Seen[document]).Any();
        Seen[document] = selected;
        if (!newlySelected) return;
        _prompting = true;
        try
        {
          if (MessageBox.Show("Open the AREALABEL window to edit the selected room label(s)?",
              "AREALABEL", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
              MessageBoxDefaultButton.Button2) == DialogResult.Yes)
            document.SendStringToExecute("AREALABEL ", true, false, false);
        }
        finally { _prompting = false; }
      }
      catch
      {
        // Closing drawings and stale selections must never disrupt AutoCAD.
        _prompting = false;
      }
    }
  }
}
