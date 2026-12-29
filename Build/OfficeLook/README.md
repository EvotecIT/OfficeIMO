# Office look files

This tool writes Word, Excel and PowerPoint files for features where Office itself decides how the result looks.
A file can open without a repair message and still look wrong, and tests don't notice that. These files are for looking at in real Office.

All content is made up. Every page, sheet or slide shows one feature. It has a code (such as `XC05`), a name, and a sentence that says what should be visible.

## Create the files

```powershell
dotnet run --project Build/OfficeLook -c Release -- --output <folder>
```

The tool prints each page that it could not write, and then ends with exit code 1. It also writes `pages.md`, the list of all pages with the expected look.

## Check them

Open each file in desktop Office for Windows and compare every page with its own "Should show" text. Knowledge of the code isn't needed.

1. Write down any message while the file opens: a repair offer, a question about updating fields, Protected View that doesn't go away.
2. Look at the page. Note the code and what differs: missing parts, black or white areas, wrong colors, overlaps, cut text, empty boxes instead of symbols.
3. Take a picture of each page that differs. A good page needs no picture.
4. Don't save the files. Office repairs some faults silently when it saves.

Some pages need more than a look:

| Pages | What to do |
| --- | --- |
| `WF` | Click into the controls and open the lists. Double-click the embedded workbook. |
| `WR01`, `WR02` | Look at the contents before updating fields. |
| `XF06`, `XF07` | Scroll, and open the folded group. |
| `XT04` to `XT06` | Open the list, select the cell, hover over the comment, click a slicer button. |
| `XP` | Look first, then click a slicer or timeline button. Then refresh the pivot table and check that nothing changes. |
| `XH` | Use File > Print. The header pictures don't show in Normal view. |
| `PR`, `PA` | Run the slide show and click once per slide. On the Transitions or Animations tab, the named effect should be marked. |
| `PS` with sound | Play it in the slide show, and double-click the workbook. |

## Not covered

- PowerPoint SmartArt and charts in `.xls` files, which are checked on their own.
- Video, because there is no made-up clip in the repository.
- Word SmartArt layouts that the library has no template for.

## Pages

The codes start with `W` for Word, `X` for Excel and `P` for PowerPoint. `pages.md`, next to the created files, lists every page with its file and expected look.
