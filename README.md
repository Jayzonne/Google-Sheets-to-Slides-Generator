<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/banner-dark.png">
    <img src="docs/banner-light.png" alt="Sheets to Slides: one checked row, one finished slide" width="100%">
  </picture>
</p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-16202b" alt="MIT license"></a>
  <img src="https://img.shields.io/badge/platform-Google_Sheets-16202b" alt="Google Sheets">
  <a href="https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator/stargazers"><img src="https://img.shields.io/github/stars/Jayzonne/Google-Sheets-to-Slides-Generator?color=f5c738&label=stars" alt="GitHub stars"></a>
</p>

<p align="center"><b>English</b> · <a href="README.fr.md">Français</a></p>

Badges, client sheets, team profiles: the same slide, fifty times, with a different name on each. Copying and pasting takes an afternoon, and there is always a typo.

**This tool fills the slides from your spreadsheet.** Design one slide, tick the rows you want, and get a Google Slides file with one slide per row.

> ⭐ **Is this a tool you'd use?** [Star the repository](https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator) to help other people find it.

## Tick the rows, get the slides

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/demo-en-dark.gif">
  <img src="docs/demo-en-light.gif" alt="Rows are ticked in the sheet, Generate slides is chosen, and one slide appears per row" width="100%">
</picture>

Only ticked rows are used, in the order of the sheet. A summary asks you to confirm before anything is created.

## Design it once

Your template is an ordinary Google Slides file. Where a value should go, write the column name in double braces: `{{firstName}}`, `{{company}}`. Add a column to the sheet and you have a new placeholder.

## Add photos and logos

Choose **Add image**, then give the column that holds a Drive file ID or a web address. The picture takes the place, size and rotation of its placeholder. It can fit inside (`CONTAIN`), fill the space (`COVER`) or stretch (`STRETCH`).

*The animation is an illustration with sample data.*

## Install

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/install-en-dark.png">
  <img src="docs/install-en-light.png" alt="The four set-up steps in pictures" width="100%">
</picture>

You need a Google account.

1. In a new Google Sheet, open **Extensions → Apps Script**.
2. Create one file for each `.gs` file in this repository, paste its content and save.
3. Reload the sheet. In the new **Manage the sheet** menu, choose **Restruct the template**.
4. In the `Configuration` tab, fill in `TEMPLATE_SLIDES_ID` and `OUTPUT_FOLDER_ID`. Both IDs are in the address of the file and of the folder.
5. Fill the `database` tab, tick some rows, then choose **Generate slides**.

## Settings

| Setting | What it does | Default |
| --- | --- | --- |
| `TEMPLATE_SLIDES_ID` | The Google Slides template | |
| `OUTPUT_FOLDER_ID` | The Drive folder for the result | |
| `SOURCE_SHEET_NAME` | The tab that holds your data | `database` |
| `OUTPUT_FILE_NAME` | The name of the new file | `Generated Slides - {{date}}` |
| `START_ROW` | The first row of data | `2` |
| `TEMPLATE_SLIDE_INDEX` | The slide of the template to copy | `1` |

## Good to know

- **Restruct the template** deletes the `Configuration` and `database` tabs, then creates them again. Copy your data first.
- Your template is never changed: each run works on a new copy.
- Only one slide of the template is used as the model.
- Column A is reserved for the **To generate** boxes. They stay ticked after a run.
- For exact layering, don't group an image placeholder with other shapes.

## How it works

Seven Apps Script files, with no library and no server. The script copies your template, duplicates the model slide for each ticked row, replaces the placeholders, then removes the model.

## Contribute

[Open an issue](https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator/issues) if a placeholder isn't replaced or an image lands in the wrong place.


## License

[MIT](LICENSE)

<a href="https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/star-en-dark.png">
    <img src="docs/star-en-light.png" alt="Star this project on GitHub" width="100%">
  </picture>
</a>
