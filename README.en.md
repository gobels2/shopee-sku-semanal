# shopee-sku-semanal

A script, and a Claude Code skill, for people who sell on Shopee Brazil and want the paid units of each SKU.

Português: [README.md](README.md)

![A Shopee export with 7 rows and a plain sum of 29 becomes a CSV with 4 SKUs and 17 paid units](assets/cover.png)

Point it at Shopee's `parentskudetail` export and it will:

1. **Remove the double count.** The listing row that only repeats the sum of its variations does not count.
2. **Merge the listings of one SKU.** The units add, and the ID of the live listing stays.
3. **Write a CSV.** One row for each SKU, best seller first, ready for Excel in Portuguese.

Runs on your computer. No account. No API key. Python alone, with nothing more to install.

## Why this exists

Shopee's export has one row for the listing and one row for each variation. If you sum the column, you count the same sale twice. One SKU can also be in more than one listing.

I built this because I need this number every week. It is for people who sell on Shopee and control stock or restocking by SKU.

![Before: the sheet with the repeated rows marked and a sum of 29. After: the CSV with 4 SKUs and 17 units](assets/antes-depois.png)

In the example of the picture, the plain sum gives 29. The correct number is 17. The data is invented and is in the [exemplos](exemplos) folder.

## What you need

- [Python](https://www.python.org/downloads/) 3.9 or newer. I tested with 3.12. On Windows, select "Add python.exe to PATH" in the installer.
- [Git](https://git-scm.com/downloads), to copy the repository.
- The product performance export of Shopee's Seller Centre, in Portuguese. The file name starts with `parentskudetail` and ends with `.xlsx`.
- [Claude Code](https://claude.com/claude-code), only if you want to use it as a skill.

## Install

```
git clone https://github.com/gobels2/shopee-sku-semanal "$HOME/.claude/skills/shopee-sku-semanal"
```

To check, run:

```
ls "$HOME/.claude/skills/shopee-sku-semanal"
```

It worked when the list shows the file `sku_unicos.py`.

### Never used a terminal?

**Windows**

1. Press the Windows key, type `powershell` and press Enter.
2. Copy the first block above, right-click in the window to paste it, and press Enter.
3. Wait until the window shows a new empty line. Do the same with the second block and look for `sku_unicos.py` in the list.

If the window says that the term `git` is not recognized, Git is missing. Install [Git](https://git-scm.com/downloads), close the window, open a new one and repeat the steps.

**macOS**

1. Press Command and Space, type `terminal` and press Enter.
2. Copy the first block above, press Command and V to paste it, and press Enter.
3. Wait until the window shows a new empty line. Do the same with the second block and look for `sku_unicos.py` in the list.

If the terminal says that it did not find `git`, or asks to install developer tools, Git is missing. Install it, open a new window and repeat the steps.

## Use

### With Claude Code

Open Claude Code, drag the file into the conversation and write:

```
aqui está a exportação da Shopee
```

That is Portuguese for "here is the Shopee export". Claude runs the script, shows the summary and says where the CSV is.

### Without Claude

First, test with the example:

```
cd "$HOME/.claude/skills/shopee-sku-semanal"
python sku_unicos.py exemplos/parentskudetail.exemplo.xlsx --saida teste.csv
```

On macOS, write `python3` in place of `python`. The script speaks Portuguese. You see the rows read, the SKUs, the paid units with the plain sum beside them, and the path of the CSV:

```
Linhas lidas: 7
SKUs: 4
Unidades pagas: 17 (a soma simples da coluna daria 29)
CSV: teste.csv
```

Then use your own file. Type `python sku_unicos.py`, a space, and drag the export into the terminal window. The path appears by itself. Press Enter.

The CSV goes beside the export, with the same name and the ending `.sku-unicos.csv`. To choose another place, use `--saida`.

## What it does not do

- It does not enter your Shopee account. You download the export.
- It does not read the export in another language. The column titles must be in Portuguese.
- It does not calculate revenue, fees or margin. Only units of paid orders.
- It does not guess. If a column is missing, or if the ID or the units of a row are not a whole number, it stops, gives the reason in one line and writes no CSV. Units written as `1.234` or `1,234` are 1234, because the separator marks the thousands.
- It does not merge SKUs with different spelling. `BONE-01` and `bone-01` are two SKUs.
- It does not control Excel. When Excel opens the CSV, it removes the leading zeros of a SKU that has only digits.

## How it works

There are three rules:

1. The listing row that repeats the sum of its variations does not count. A listing with no variation keeps its row.
2. A variation with no SKU uses the SKU of the listing.
3. The listings of one SKU become one row. The units add. The ID is the one of the live listing. If more than one is live, or none, it is the one that sold most.

A listing with no SKU at all gets its own row, with the name `(sem SKU)`, and the summary says so.

The row `(diferença no anúncio)`, "difference in the listing", holds the units that are in the listing row and in no variation. If the listing row has less than the sum, the variations count, and in both cases the summary says so.

To run the tests: `python -m unittest`

## Credits and licence

MIT. See [LICENSE](LICENSE).

- Bricolage Grotesque: the font in the pictures, SIL OFL 1.1 licence

The Ohna name, mark and cover art are not part of the MIT licence.

Built by [Leo Göbel](https://github.com/gobels2) with Claude Code · [ohna.net](https://ohna.net)
