ACIES AutoCAD plugins v0.4.0

All plugins now ship as one bundle, ElectricalCommands.bundle, in place of the ten per-plugin bundles of v0.3.0 and earlier.

- One plugin to install: Tools > AutoCAD Plugins in the ACIES desktop application now lists a single entry. Installing it removes the older per-plugin bundles, which would otherwise make AutoCAD load every command twice. This needs ACIES Scheduler 2.4.0 or newer.
- Command switches: Tools > AutoCAD Plugins > Commands lists the commands by module and lets you switch off the ones you do not use, which frees those names for your own aliases and scripts. Commands the desktop application's automation relies on stay on.
- Fewer command names: the short aliases were removed, and each remaining command has one name. If you used an alias, add it to your own acad.pgp or switch to the full name.
- Removed commands: ADDNOTE, BINDALLXREFS, ETAGOCR, QUICKXREF, SUMTEXT, PLOTSHEET, PLOTMOVE, PROJECTAUDIT (use DYNAMICCHECKLIST), LFSOPEN, the room template commands (RTCAPTURE, RTPLACE, RTLIST), and the interactive CLEANCAD and CLEANTBLK.

Commands in this release:

- General drafting: AREALABEL, CHECKLIST, CHECKLISTS, DATA, DISCONNECT, EQUIPMENTTAG, GENERALNOTETABLE, HOMERUN, HRSETTINGS, JBOX, KEYNOTETABLE, KN, KNL, LAYGREEN, LAYRED, NEWLAYER, NOTETABLE, OBJMASK, OPENLAYERS, PROJECTCHECKLIST, R, R90, R180, R270, R360, SETPANELLOCATION, SETPANELNAME, SETPANELSCHEDULE, SETSCALE, SWITCH, SWW, TXT, TXTL, VPFROMREG
- Text: CIRCUITREMAP, TEXTADD, TEXTCOUNT, TEXTINCREMENT, TEXTREPLACE, TEXTSELECT
- Plotting: P22, P24, P30, P36
- Clean CAD: EMBEDIMAGES, EMBEDPDFS, FINALIZE, CLEANPS, VP2PL, SETTITLEBLOCK
- Title 24: T24, IMGSHEETS, PDFSHEETS
- Lighting fixture schedule: LFS
- Control schedule: CONTROLSCHEDULE
- Project audit: DYNAMICCHECKLIST
- AutoLISP: CLEANUP, REV, SUMLENGTHS

To install or update: close AutoCAD, open Tools > AutoCAD Plugins in the ACIES desktop application, and click Install or Update. Restart AutoCAD afterward.

For manual installation, download ElectricalCommands-v0.4.0.zip and extract its contents into %APPDATA%\Autodesk\ApplicationPlugins\ElectricalCommands.bundle, so that PackageContents.xml, version.txt, commands.json, and Contents sit directly inside the .bundle folder. Delete any ElectricalCommands.<Plugin>.bundle folders left beside it by an earlier version. Restart AutoCAD.

The package includes .NET Framework 4.8 and .NET 8 plugin builds.
