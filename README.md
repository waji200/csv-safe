# csv-safe

**Excel turns `00501` into `501`, and part `3-4` into the fourth of March.** See what it would do to your CSV, and get a file that it leaves alone.

[![The page, with a table in which every cell that Excel would change is marked](assets/screenshot.png)](https://waji200.github.io/csv-safe/)

**[Open csv-safe](https://waji200.github.io/csv-safe/)** and drop a file on it. Nothing is uploaded. Or in a terminal:

```sh
npx github:waji200/csv-safe orders.csv
```

## Why

When you double-click a CSV, Excel guesses what every cell is. If it guesses wrong and you save, the original is gone. This happens to

- postcodes, phone numbers and staff numbers that start with a zero or a plus
- card, tracking and ID numbers of 16 digits or more, whose last digits become zeros
- part numbers like `3-4`, codes like `2E5`, and genes like `MARCH1`
- cells that start with `=`, which run as a formula, even when a stranger typed them into your sign-up form
- names like Zoë, when the file is UTF-8 and doesn't say so

csv-safe shows each of those cells and what it would become. Then it writes a real `.xlsx`, in which text is marked as text. Columns with only plain numbers stay numbers, so sums and sorting still work.

## In a script

```sh
npx --yes github:waji200/csv-safe export.csv --check
```

exits with 1 when Excel would damage something. For your own code there's a small library without dependencies:

```js
import { harm, parse, toXlsx } from 'csv-safe'

harm('00501')                       // { kind: 'zeros', becomes: '501', lost: true }
const bytes = await toXlsx(parse(csv))
```

It works in browsers and in Node.js 20 and up.

## Good to know

- It describes Excel with English settings. In other languages other things turn into dates, for example `1.2` in German.
- Recent versions of Excel ask before they do some of this, and have switches for it under Data in the options. The people you send your file to may not.
- The delimiter and the encoding are guessed. In the terminal, `--delimiter` overrules the guess.
- The files were opened with LibreOffice and openpyxl to check them.

MIT © Wajahat Baig
