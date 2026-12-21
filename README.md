## Usage

1. Download the latest [release](https://github.com/therepos/wordUI/releases/wordUI/latest/download/wordUI.zip).
2. Unzip it and double-click `wordUIsetup.cmd`, then press `1` to install (or update). Press `2` to remove.
3. The add-in is placed in `%APPDATA%\Microsoft\Word\Startup` and loads when Word starts.

The installer is shared with the Excel add-ins: it is `scripts/setup.ps1` in [therepos/excelUI](https://github.com/therepos/excelUI), packed into `wordUIsetup.cmd` when a release is made.

## Build

`src/dotm/wordUI.dotm` is built by the `Build Add-in` workflow. Edit the sources and push to `main`:

- `src/bas/*.bas`: the VBA modules.
- `src/ribbon/customUI14.xml`: the ribbon. A button runs the macro named in its `tag`.

The workflow imports the sources into the add-in, compiles the VBA, commits the new `wordUI.dotm` and starts a release. If the code does not compile, the add-in is left as it is.

## Compile check

On a Windows PC with Word, paste this into PowerShell to compile every module of `main` in Word without building anything by hand:

```powershell
irm https://raw.githubusercontent.com/therepos/wordUI/main/scripts/compile-check.ps1 | iex
```

It prints `PASS`, or the file and line of the compile error. To check a branch before merging it: `& ([scriptblock]::Create((irm <same URL>))) -Branch my-branch`. Nothing is saved or installed. Word needs "Trust access to the VBA project object model" turned on once (File > Options > Trust Center > Trust Center Settings > Macro Settings).

## Structure

```
wordUI
├── .github
│   └── workflows
├── .scraps
├── docs
├── scripts
└── src
    └── bas
    └── dotm
    └── ribbon
```

## Resources

- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
- [ImageMSO Gallery](https://bert-toolkit.com/imagemso-list.html)


