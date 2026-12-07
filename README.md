# ContourLookup for Excel Online

This is a JavaScript Custom Functions add-in. It is not VBA. It exposes:

`=ENGINE.CONTOURLOOKUP(Xq,Yq,XRange,YRange,ZRange)`

Example for the supplied gasoline-engine workbook:

`=ENGINE.CONTOURLOOKUP(3000,100,'Operating Points'!A2:A72,'Operating Points'!B2:B72,'Operating Points'!D2:D72)`

## What it does

- Bilinear interpolation from the four corners of the enclosing X/Y rectangle.
- Accepts equally sized X, Y and Z ranges (single column or single row).
- Ignores rows with blanks/non-numeric cells.
- Returns `#N/A` if the query is outside the available X/Y bounds, if any required corner is missing, or if duplicate coordinate pairs make a corner ambiguous.
- Does not extrapolate.

**Important data-layout note:** the three ranges must contain matching XYZ records. The function determines the closest lower/upper X and Y values, then requires all four coordinate pairs to exist. If the supplied dataset is a sparse/scattered cloud rather than a complete local grid, use an IDW method instead.

## Install in Excel for the web

The add-in code must be served from HTTPS. The manifest alone is not enough: the JavaScript, HTML and JSON metadata URLs in it must be reachable by Excel.

### Easiest personal hosting route: GitHub Pages

1. Sign in to GitHub and create a new **public** repository named `contourlookup-addin`.
2. Upload the complete contents of this ZIP to the repository root, preserving the `public` folder and its contents. Include `manifest.xml`, `README.md`, and the two icon PNG files.
3. In the repository, open **Settings → Pages**. Choose **Deploy from a branch**, select `main` and `/ (root)` if you uploaded the files at root.  
   - Keep the `public` folder in place; the URLs in the supplied manifest point to `/public/...`.
4. Wait for GitHub Pages to publish. Your files should be available at:
   - `https://YOUR-USERNAME.github.io/contourlookup-addin/public/functions.html`
   - `https://YOUR-USERNAME.github.io/contourlookup-addin/public/functions.js`
   - `https://YOUR-USERNAME.github.io/contourlookup-addin/public/functions.json`
5. Open `manifest.xml` in a text editor. Replace every `YOUR-USERNAME` with your GitHub username. Save it.
6. Confirm the three URLs above load in a browser. The JSON URL should display JSON; the JS URL should display JavaScript; the HTML URL should display a small runtime page.
7. In Excel for the web, open your workbook. Select **Home → Add-ins → More Settings → Upload My Add-in** (wording can vary).
8. Browse to the edited `manifest.xml`, choose **Upload**, then close the add-ins dialog.
9. In a cell, start typing `=ENGINE.`. Choose `CONTOURLOOKUP` from autocomplete, or enter the formula below.

## Test formula

For the workbook supplied in this conversation, use:

`=ENGINE.CONTOURLOOKUP(3000,100,'Operating Points'!A2:A72,'Operating Points'!B2:B72,'Operating Points'!D2:D72)`

If your Excel uses semicolons as argument separators, replace commas with semicolons.

## Troubleshooting

- **ENGINE.CONTOURLOOKUP is not recognized:** verify the add-in is uploaded and enabled; refresh Excel; verify the manifest URLs are public HTTPS URLs and load without a 404.
- **#NAME?**: Excel has not registered the add-in/function. Remove and re-upload the add-in, then refresh.
- **#N/A**: the requested point is outside the data bounds or one of the four surrounding X/Y corner pairs is absent/duplicated.
- **#VALUE!**: check that the three input ranges have the same number of cells and correspond row by row.
- **#BUSY!**: refresh Excel and check that the add-in has `ReadWriteDocument` permission in the manifest.

## Important

- The sample workbook's performance values are synthetic/illustrative, not measured engine test data.
- This package is a starter add-in source package; it is not already hosted. You must publish the three files over HTTPS and replace the username placeholders before uploading the manifest.
- Some Microsoft 365 organizations restrict custom add-ins or sideloading. If **Upload My Add-in** is unavailable, ask your Microsoft 365 administrator whether custom add-in sideloading is allowed.

## Microsoft documentation

- Custom functions overview: https://learn.microsoft.com/office/dev/add-ins/excel/custom-functions-overview
- Custom functions quick start: https://learn.microsoft.com/office/dev/add-ins/quickstarts/excel-custom-functions-quickstart
