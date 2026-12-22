# Match Vanes add-in for Excel

Works in desktop Excel on Windows and Mac. It does not work in Excel for the web.

## Install (Windows)
1. Copy `VaneMatch.xlam` to the computer. Right-click it > Properties > tick **Unblock** if shown > OK.
2. In Excel: File > Options > Add-ins > Manage: **Excel Add-ins** > Go > Browse, and pick the file.
3. Tick it in the list and press OK. **Match Vanes** appears at the end of the **Data** tab.

On a Mac: Tools > Excel Add-ins > Browse.

If your company blocks the `.xlam`, open the VBA editor (Alt+F11), use File > Import File on
`VaneMatch.bas`, then run `MatchVanes` with Alt+F8.

## Use
1. Put the vanes in three columns: `id`, `cc`, `cv`. With those headers, column order does not
   matter. Without them, the first three columns are used in that order.
2. Click a cell in the list, press **Match Vanes**, and confirm the range.
3. After up to 5 seconds a new "Vane Order" sheet lists the slots. Your data is not changed.

"Area to next" is `cc` of that vane + `cv` of the vane in the next slot. The last slot wraps to
the first. These cells are formulas, so you can swap vanes by hand and see the effect.

## Rebuild
Edit `VaneMatch.bas`, then run `python3 build_xlam.py`.
