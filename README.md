# Spreadsheet to Documents

Turn every row of a spreadsheet into its own PDF or Word document, then download them all in one ZIP file.

[**Open the app**](https://pizzapup.github.io/spreadsheet-to-docs/)

Your spreadsheet never leaves your computer. Everything happens in your web browser, and nothing is uploaded or tracked.

## What you get

Each document lists one row of your spreadsheet, with each column's name followed by its value:

```
First name
Alex
Last name
Example
Department
Operations
```

You get one document for each row you include. You can leave out any rows you don't want.

## How to use it

**Choose a file.** Drop in a CSV or Excel (`.xlsx`) file

<details>
<summary>Tidy your data (optional)</summary>

\*\* Your spreadsheet appears as a table you can edit.

Data Operations:

|  |  |  |
| --- | --- | --- |
| Type | Edit directly in the cell. |  |
| Trim Spaces | Remove extra spaces from text. |  |
| Find & Replace | Find and replace text |  |
| Handle Blanks | Determine how to handle cells that have empty, blank, or null values. | Fill blanks with specified value; Skip blanks (do not include in output) |
| Dates | Standardize dates | options |
| Numbers | Standardize numeric values (including currency and percentages) within a specific cell, a full column, or the entire dataset. |  |
| Phone Numbers |  |  |

|  |  |  |
| --- | --- | --- |
| Edit History |  |  |
| Undo, Redo, Revert |  |  |
| Highlight Changes |  |  |

|  |  |  |
| --- | --- | --- |
| Save |  |  |
| File Naming |  |
| Export file type |  |  |
| ZIP file |  |  |

- **Fix cells.** Click any cell and type.
- **Choose columns and rows.** Leave out columns or rows you don't want in the documents.
- **Rename columns.** The column name becomes the label in each document.
- **Clean up values.** Trim extra spaces, find and replace text, and fill in or skip blank cells.
- **Standardize formats.** Make dates, phone numbers, numbers, currency and percentages look the same throughout a column.
- **Undo mistakes.** Undo, redo, or revert everything from the History menu. Turn on **Highlight changes** to see what you've edited.
- **Save your edits.** Export the cleaned-up data as CSV or XLSX.
</details>

3. **Name the outputted files.** Build names from your columns, like `{Last name}-{First name}`.
4. **Choose PDF and/or Word.** Click the file type next to the name to switch. Pick a layout and style below it.
5. **Click Generate ZIP.** Your documents download together.

## Tidying your data



## Layout and style

Choose how each name and value is arranged:

- **Name, then value on the next line** (the default)
- **Name, then value, with a blank line between**
- **Name: value on one line**
- **Values only**

Then pick a style: **Plain**, **Bold names**, **Headings** or **Classic (Times)**. In Word files these use standard Word styles (Normal, Heading 2 and Strong), so you can restyle everything from Word's Styles gallery.

## Naming your files

Type `{` to insert a column into the file name. For example, `{Last name}-{First name}` makes `Example-Alex.pdf`.

- Characters that aren't allowed in file names are replaced automatically.
- If two files would get the same name, the app can add a number (`Smith`, `Smith-2`). You choose how.
- Use `{number}` to number files in order.
- Open the file name options (⚙) to change capitalization, shorten long names, or swap out spaces.

You can also add other files, like a cover letter, to the ZIP.

## Good to know

- Works with CSV (comma, tab or semicolon separated) and Excel `.xlsx` files. Older `.xls` files aren't supported.
- For Excel files, the first sheet is used and the first row must be your column headings. Formulas show their saved results.
- PDFs use a standard built-in font, so some non-English characters may not appear.
- Word documents contain plain text without special styling.
- Very large spreadsheets may be slow, depending on your computer.

## Run it yourself

The app is plain HTML and JavaScript with nothing to install. From the project folder:

```sh
python3 -m http.server 8000
```

Then open http://localhost:8000. To run the tests (requires Node.js 20 or newer), use `npm test`.

To host your own copy, push to `main`. The included workflow tests the app and publishes it to GitHub Pages. In your repository's Settings → Pages, set the source to GitHub Actions.
