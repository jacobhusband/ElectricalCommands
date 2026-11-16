using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using Autodesk.AutoCAD.Runtime;

[assembly: ExtensionApplication(typeof(ElectricalCommands.Loader.CommandSwitches))]

namespace ElectricalCommands.Loader
{
  /// <summary>
  /// Unregisters the ACIES commands the user switched off, so the names are free
  /// for their own aliases and scripts. The list is one command name per line in
  /// %USERPROFILE%\Documents\ProjectManagementApp\autocad_disabled_commands.txt, written by the ACIES
  /// desktop app (Tools > AutoCAD Plugins > Commands). A missing or empty file
  /// leaves every command on. The AutoLISP loader reads the same file.
  /// </summary>
  public sealed class CommandSwitches : IExtensionApplication
  {
    private const string ModulePrefix = "AutoCADCommands.";

    private static readonly HashSet<string> Scanned =
      new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private static HashSet<string> disabled;
    private static bool idleHooked;
    private static int removedCount;

    public static string SettingsPath
    {
      get
      {
        // The desktop app's data folder, which the other plugins read too. Not
        // SpecialFolder.MyDocuments: that may be redirected to OneDrive.
        return Path.Combine(
          Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
          "Documents",
          "ProjectManagementApp",
          "autocad_disabled_commands.txt");
      }
    }

    public void Initialize()
    {
      try
      {
        // The headless console runs the desktop app's automation, which needs
        // every command, and it has no acmgd.dll to unregister them with.
        if (!string.Equals(
          Process.GetCurrentProcess().ProcessName,
          "acad",
          StringComparison.OrdinalIgnoreCase))
        {
          return;
        }

        disabled = ReadDisabled(SettingsPath);
        if (disabled.Count == 0)
        {
          return;
        }

        // A plugin's commands are registered just after its assembly loads, so
        // the work waits for AutoCAD to go idle.
        AppDomain.CurrentDomain.AssemblyLoad += OnAssemblyLoad;
        HookIdle();
      }
      catch
      {
        // Never block AutoCAD from starting over a command switch.
      }
    }

    public void Terminate()
    {
    }

    internal static HashSet<string> ReadDisabled(string path)
    {
      HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
      if (!File.Exists(path))
      {
        return names;
      }

      foreach (string raw in File.ReadAllLines(path))
      {
        string name = raw.Trim();
        if (name.Length > 0 && !name.StartsWith("#", StringComparison.Ordinal))
        {
          names.Add(name);
        }
      }
      // Ignore old settings for entry points needed by automation and editor callbacks.
      // Embed the list so it also works when a script NETLOADs just this DLL.
      using (Stream stream = typeof(CommandSwitches).Assembly.GetManifestResourceStream(
        "ElectricalCommands.RequiredCommands"))
      using (StreamReader reader = new StreamReader(stream))
      {
        string line;
        while ((line = reader.ReadLine()) != null)
        {
          names.Remove(line.Trim());
        }
      }
      return names;
    }

    private static void OnAssemblyLoad(object sender, AssemblyLoadEventArgs args)
    {
      try
      {
        if (IsPluginAssembly(args.LoadedAssembly))
        {
          HookIdle();
        }
      }
      catch
      {
      }
    }

    private static bool IsPluginAssembly(Assembly assembly)
    {
      if (assembly == null || assembly.IsDynamic || assembly == typeof(CommandSwitches).Assembly)
      {
        return false;
      }
      string name = assembly.GetName().Name ?? string.Empty;
      return name.StartsWith(ModulePrefix, StringComparison.OrdinalIgnoreCase);
    }

    // Kept separate so the AutoCAD UI assembly is only touched once Initialize
    // knows this is full AutoCAD.
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void HookIdle()
    {
      if (idleHooked)
      {
        return;
      }
      idleHooked = true;
      Autodesk.AutoCAD.ApplicationServices.Application.Idle += OnIdle;
    }

    private static void OnIdle(object sender, EventArgs e)
    {
      Autodesk.AutoCAD.ApplicationServices.Application.Idle -= OnIdle;
      idleHooked = false;
      try
      {
        int before = removedCount;
        foreach (Assembly assembly in AppDomain.CurrentDomain.GetAssemblies())
        {
          if (IsPluginAssembly(assembly) && Scanned.Add(assembly.FullName))
          {
            removedCount += RemoveDisabledCommands(assembly);
          }
        }

        if (removedCount > before)
        {
          Report();
        }
      }
      catch
      {
      }
    }

    private static int RemoveDisabledCommands(Assembly assembly)
    {
      int removed = 0;
      const BindingFlags flags =
        BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance |
        BindingFlags.Static | BindingFlags.DeclaredOnly;

      foreach (Type type in LoadableTypes(assembly))
      {
        MethodInfo[] methods;
        try
        {
          methods = type.GetMethods(flags);
        }
        catch
        {
          continue;
        }

        foreach (MethodInfo method in methods)
        {
          object[] attributes;
          try
          {
            attributes = method.GetCustomAttributes(typeof(CommandMethodAttribute), false);
          }
          catch
          {
            continue;
          }

          foreach (CommandMethodAttribute attribute in attributes)
          {
            if (!disabled.Contains(attribute.GlobalName))
            {
              continue;
            }

            try
            {
              // AutoCAD files a command with no group under its assembly's full name.
              string group = attribute.GroupName ?? assembly.FullName;
              Autodesk.AutoCAD.Internal.Utils.RemoveCommand(group, attribute.GlobalName);
              removed++;
            }
            catch
            {
            }
          }
        }
      }
      return removed;
    }

    private static IEnumerable<Type> LoadableTypes(Assembly assembly)
    {
      try
      {
        return assembly.GetTypes();
      }
      catch (ReflectionTypeLoadException ex)
      {
        List<Type> types = new List<Type>();
        foreach (Type type in ex.Types)
        {
          if (type != null)
          {
            types.Add(type);
          }
        }
        return types;
      }
      catch
      {
        return new Type[0];
      }
    }

    private static void Report()
    {
      Autodesk.AutoCAD.ApplicationServices.Document document =
        Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument;
      if (document == null || removedCount == 0)
      {
        return;
      }
      document.Editor.WriteMessage(
        "\nACIES commands: " + removedCount +
        " switched off. Change them in the ACIES app under Tools > AutoCAD Plugins.\n");
    }
  }
}
