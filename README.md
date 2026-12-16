# ACIES AutoCAD plugins

Download compiled plugins from [GitHub Releases](https://github.com/jacobhusband/ElectricalCommands/releases/latest). No source build is needed to install them.

## Install or update

1. Close AutoCAD.
2. In the ACIES desktop application, open **Tools > AutoCAD Plugins** and click **Install** or **Update** for **ACIES Commands**.
3. Choose which commands you want on (see below), then restart AutoCAD.

All plugins ship in one bundle, `ElectricalCommands.bundle`. Releases up to v0.3.0 shipped a bundle per plugin (`ElectricalCommands.<Plugin>.bundle`); the desktop application removes those when it installs the combined bundle. Left in place, AutoCAD would load every command twice.

For manual installation, download the `ElectricalCommands-v<version>.zip` release asset. Create or open `%APPDATA%\Autodesk\ApplicationPlugins\ElectricalCommands.bundle` and extract the ZIP contents into that folder, replacing existing files when updating. `PackageContents.xml`, `version.txt`, `commands.json`, and `Contents` must sit directly inside the `.bundle` folder. Delete any `ElectricalCommands.<Plugin>.bundle` folders from an earlier release. Restart AutoCAD after installation.

The bundle contains separate builds for AutoCAD 2021–2024 (.NET Framework 4.8) and AutoCAD 2025+ (.NET 8). Runtime testing in the intended AutoCAD version is still recommended.

## Switching commands on or off

Every command is on after installation. To turn some off, open **Tools > AutoCAD Plugins** in the ACIES desktop application and click **Commands** (the same window opens right after a first install). Commands are grouped by plugin; clear a command, or a whole group, and click **Save**. The change applies the next time AutoCAD starts.

A command that is off is not defined in AutoCAD at all, so its name is free for your own aliases, scripts, or another plugin's command. Buttons on the Electrical Drafting palette that run a switched-off command report an unknown command.

The choice is stored outside the bundle, in `%USERPROFILE%\Documents\ProjectManagementApp\autocad_disabled_commands.txt` in the desktop application's data folder (one command name per line, `#` for comments), so it survives updates and can be edited by hand. Deleting the file turns everything back on. Commands added by a later release start on.

A few commands are always on and are not listed: commands that other commands run in sequence (the steps of `FINALIZE`), the `-` command-line variants, and headless helpers. The headless console (`accoreconsole.exe`), which the desktop application uses for batch work, always has every .NET command.

Run `CLEANTBLK` on a working copy of a title block in AutoCAD. It uses the saved
project boundary or prompts for two corners, explodes local blocks, removes
model-space objects outside the boundary, embeds images and detaches XREFs.
`CLEANTBLK2` remains reserved for automation with an `ACIES_CLEAN_JOB` request.

The November 2026 command cleanup retired 90 disabled command names and their
unused implementations. Where a removed name was only an alias, the enabled
canonical command remains (for example `TEXTADD`, `SETSCALE`, and `OPENLAYERS`).
The drafting palette uses those canonical names.

`AutoCADCommands/required-commands.txt` records nine entry points retained for
batch cleanup, the desktop lighting planner, Control Schedule editor callbacks,
and shared title-block configuration. The packager omits them from command
switches, and the .NET loader ignores stale disabled settings for these names.
Keep that list in sync with the workflows that invoke these commands. Packaging
fails if a required command is no longer compiled.

## Scaled text with a leader

Run `TXTL` from GeneralCommands. Set the drawing scale with `SETSCALE` first, then
enter the text, pick the leader tip, and drag the text into place. The live
preview accepts `North`, `East`, `South`, and `West` for text direction, plus
`Arrow` and `Circle` for the leader end. TXTL uses TXT's text height and style
and places editable MText and a separate Leader on the current layer.
Escape cancels before either object is placed; one Undo removes both objects.

## Note tables

Run `NOTETABLE` from GeneralCommands to type keyed notes and general notes in a
window and draw them as tables. Each tab is one list of notes, numbered with
hexagon keyed-note symbols or plain "1." numbers. Add a tab for each plan as
needed. The tabs are saved in `NoteTables.json` in the drawing's folder, so
every sheet in that folder shares them. The first run in a drawing whose name
contains power, lighting (light, ltg), site, roof, demo, systems, fire, or sld
adds a keyed-note tab for that plan, such as "Power Plan".

`KNT` and `GNT` open the same window on a keyed-note or general-note tab.
**Import From Text** adds notes from MText or DBText, and **Import From
Table** adds the notes of an existing note table. **Create Table** saves the
tabs and then places the current tab's table, either in a drawn boundary or at
a picked corner. It can also replace the imported table in place or erase the
imported text. **Update Table** saves the tabs, then asks you to pick any
existing note table and redraws it with the current tab's notes and numbering.
The redrawn table keeps the old one's position, width, overflow and text size,
and one Undo restores the old table. `-KNT` and `-GNT` keep the original command-line versions,
including renumbering a selected table in place.

Note tables use the LFS and EQS text: ARIALNARROW-1-8 in color 4, with a
1/4" "KEYED NOTES" or "GENERAL NOTES" title over 3/32" notes (scaled for
model space). Each note's first line is centered on its keyed-note hexagon, and
notes are 1/8" apart. Renumbering with `-KNT` or `-GNT` reapplies this styling.

## Room labels

Run `AREALABEL`, select room polylines, and optionally enter room names in the
review window. Default names can be saved immediately and edited later; blank
names use the room's default name. Saving places the name and square footage together inside each room
boundary and combines the label and boundary into a block. Concave and curved
rooms use an interior center with clearance for the entire text; long names
shrink to fit. Open boundaries use their implicit closing segment for placement
and area, preserving the original open polyline geometry.

Room blocks are non-explodable and placed on the dedicated locked layer
`ACIES_AREALABEL_LOCKED`. These native protections remain in the DWG without
the plugin; they can still be deliberately changed with AutoCAD's layer and
block tools. With ACIES Commands installed and AREALABEL enabled, selecting a
room block while AutoCAD is idle offers to reopen the review window with that
room selected. Declining leaves it selected and does not repeat the prompt
until a room is newly selected. Ordinary object selections and running commands
do not prompt.

Later saves update the existing block. Copied room blocks retain their names
and groups and can be renamed independently. Legacy room polylines are migrated
on save. Removing a room in the window restores its plain boundary and removes
its label when saved; Cancel leaves the drawing unchanged. Groups, saved base
points and relative room locations, and the optional `AreaLabel.json` and
`AreaLabelGroups.json` exports remain available.

Native regression checks run in an isolated AutoCAD Core Console drawing:

```powershell
.\tests\AreaLabelProbe\Run.ps1
```

## Build and publish

Set the next version in `version.props`, then build into an empty staging directory:

```powershell
.\build-all-bundles.ps1 -SourceRoot build\release-bundles -OutputRoot AutoCADCommands\dist
```

Use `-DotnetPath <path-to-dotnet.exe>` when the SDK is not on PATH. The build copies every plugin into one ElectricalCommands.bundle; inish-bundle.ps1 (called by uild.ps1) then writes its PackageContents.xml, ersion.txt, AutoLISP files, and commands.json, the list of commands the desktop application lets a user switch off. That list is read from the [CommandMethod] attributes and (defun c:...) forms in the source, with descriptions from each plugin's *_descriptions.json. Packaging requires a matching manifest version and existing entry-point modules. The ZIP, ElectricalCommands-v<version>.zip, has the flat layout expected by the desktop installer and a BOM-free version marker.

Building without -SourceRoot installs the bundle straight into %APPDATA%\Autodesk\ApplicationPlugins. Add -RemoveLegacyBundles to uild.ps1 to delete per-plugin bundles left there by v0.3.0 or earlier.

Commit and push the release source, set `GITHUB_TOKEN` with repository release write access, then publish:

```powershell
.\publish-release.ps1 -NotesFile RELEASE_NOTES.md
```

The publisher creates a draft tied to the current commit, uploads and checks asset sizes, then publishes it as the latest release. An interrupted draft can be retried. Published versions cannot be overwritten; increment the version for subsequent updates.
