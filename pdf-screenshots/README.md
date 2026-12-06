# pdf-screenshots

A Windows command-line tool that converts each page of a PDF into a
consistently sized JPEG image.

## Install

```
uv tool install .
```

## Run

```
pdf-screenshots
```

## Run without prompts

Give a PDF path to skip the picker and prompts (used by translate-doc's Batch mode):

```
pdf-screenshots "C:\Books\my book.pdf" --output "C:\Books\out\01_pages" --yes
pdf-screenshots "C:\Books\my book.pdf" --page-count
```

Options: `--output`, `--width` (900), `--height` (1300), `--quality` (85),
`--yes` (overwrite existing page images), `--page-count` (print the count and exit).
Exit code 0 means success.
