# Building ChartForge from source

PowerPoint can't load VBA from a text file directly, and it has no UI for custom ribbons. Building is therefore two steps: PowerPoint packages the code, then a script adds the ribbon and turns the package into an add-in.

You need PowerPoint (Mac or Windows) and Python 3 (standard library only).

## 1. Package the code in PowerPoint

1. Remove any loaded ChartForge add-in (**Tools → PowerPoint Add-ins…**, then **−**) and restart PowerPoint. This leaves only one VBA project, so the import can't go into the wrong one.
2. Create a blank presentation.
3. Open the editor: **Tools → Macro → Visual Basic Editor** (Mac) or **Alt+F11** (Windows).
4. In the **Project** panel, click **VBAProject (Presentation1)**.
5. **File → Import File…** and choose `src/ChartForge.bas`. A **ChartForge** module appears under *Modules*.
6. **Debug → Compile VBAProject.** It should finish without an error.
7. Close the editor. **File → Save As…**, choose **PowerPoint Macro-Enabled Presentation (.pptm)** and save as `ChartForge.pptm`.

## 2. Build the add-in

```bash
python3 tools/build_addin.py path/to/ChartForge.pptm
```

This writes `ChartForge.ppam` next to the `.pptm`. The script:

- adds `ribbon/customUI.xml` as the package's ribbon definition, and
- switches the package's main content type from *macro-enabled presentation* to *add-in*.

Load the result as described in [INSTALL.md](INSTALL.md).

## Build native installers

Use the `.ppam` built above as input on each platform. Run these commands from the repository root, replacing `1.2.3` with the release version.

**macOS** uses the system `pkgbuild` and `hdiutil` tools.

```bash
python3 tools/build_installer.py /path/to/ChartForge.ppam 1.2.3
```

The output is `dist/ChartForge-1.2.3.dmg`, containing `ChartForge.pkg`.

**Windows** needs Python 3 and Inno Setup 6. If `ISCC.exe` is on PATH, you can omit `--iscc`.

```powershell
py -3 tools/build_installer.py C:\path\to\ChartForge.ppam 1.2.3 --iscc "C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
```

The output is `dist\ChartForge-1.2.3-Setup.exe`.

These commands produce unsigned installers. For public distribution, sign the macOS package and notarize the distribution with Apple, and Authenticode-sign the Windows setup executable. Before releasing, install and load the add-in on both platforms, run the PowerPoint smoke test below, then check upgrade and removal using [INSTALL.md](INSTALL.md).

## Making changes

- **Chart behaviour:** edit `src/ChartForge.bas`. Layouts are in `LayoutColumns`, `LayoutWaterfall`, `LayoutMekko` and `LayoutGantt`; colours and the default font are constants at the top.
- **Ribbon buttons:** edit `ribbon/customUI.xml`. Each button's `onAction` must match a `Public Sub AF_…(control As IRibbonControl)` in the module.
- Keep `src/ChartForge.bas` ASCII-only with CRLF line endings (`.gitattributes` enforces CRLF); the VBA importer is picky about both.

After changing the code, rebuild from step 1. After changing only the ribbon, rerun step 2 on your existing `.pptm`.

## Smoke test in PowerPoint

1. Open a presentation in Normal view and click **Chart library**. Check that a new slide follows the current slide and contains seven labelled sample charts without overlaps.
2. On each example, use **Edit data**, change a value, and click **Update**. Resize the chart group and click **Update** again. Check that the chart keeps its type, new data, and resized bounds.
3. Apply **Forest** to a column chart, a waterfall, and a Gantt. Check that the bars change colour and that the column chart's legend matches its series. Switch one chart back to **Classic**.
4. Change a chart's font, number format, and label settings. Copy its style and apply it to a chart in another open presentation. Check the target's formatting and confirm that its data, chart type, and growth arrow stay in place.
5. Save and reopen the target presentation. Select the styled chart and click **Update**. Check that its applied style survives.
6. Switch a column chart with positive, negative and zero values to **Horizontal bar** and back. Verify that the same data and series colours carry across.
7. Add a target above the highest value on a stacked chart, then try zero and a negative target. Update the chart and check that the target remains in range. Remove it and check that the chart rescales.
8. Save a named style, quit PowerPoint, and apply the style to another chart after restarting. Check that different styles remain independently selectable.
9. Copy a range with headers from Excel and use **Paste from Excel**. Check that the chart is editable and that there is no leftover table. Repeat with clipboard content that cannot be pasted as a table and check that the slide is unchanged.
10. On a Gantt with dates around today, try blank, 0%, 50%, and 100% completion values. Toggle the Today line, then save and reopen the chart and click **Update**. Check that progress and the Today setting persist.
