# MergeIntoPDF

A single-file script with two modes:

- **Merge**: combine a folder of PDFs, images, videos, audio files and spreadsheets into one PDF, each item labeled with its filename, with a table of contents, bookmarks and page numbers.
- **Shrink**: reduce the size of an existing PDF whose weight comes from very high-resolution images.

## Requirements

- Python 3.9+
- [`uv`](https://docs.astral.sh/uv/) (the script declares its own dependencies), or install manually:
  `pip3 install "pymupdf>=1.25.3" pillow opencv-python-headless`
- LibreOffice, only if you merge XLSX/XLS/XLSM files: `brew install --cask libreoffice`

## Usage

```bash
# Merge a folder
./mtpdf.py FOLDER OUTPUT.pdf

# Merge and compress images
./mtpdf.py FOLDER OUTPUT.pdf --compress ebook

# Shrink one existing PDF (writes BIG_compressed.pdf next to it)
./mtpdf.py BIG.pdf

# Shrink with explicit output and settings
./mtpdf.py BIG.pdf SMALLER.pdf --max-dpi 120 --quality 70
```

The mode is chosen from the first argument: a folder merges, a `.pdf` file shrinks. Without `uv`, use `python3 mtpdf.py ...`.

## Compression options

Compression is lossy. It is **off by default when merging** and **on (`ebook`) when shrinking a single PDF**.

| Option | Meaning |
| --- | --- |
| `--compress screen` | 100 DPI, JPEG quality 60 (smallest) |
| `--compress ebook` | 150 DPI, JPEG quality 75 |
| `--compress print` | 300 DPI, JPEG quality 85 |
| `--max-dpi N` | Cap image resolution at N DPI (overrides the preset) |
| `--quality Q` | JPEG quality 1-100 (overrides the preset) |

If you give `--max-dpi` or `--quality` without a preset, the missing value defaults to 150 DPI / quality 75.

### What gets compressed

- **Images inside PDFs** (both modes): images above the DPI limit are downsampled and recompressed. Text, vector graphics and lower-resolution images are untouched.
- **Photos and video frames you merge** (merge mode): downscaled to the size they are actually drawn on the page. The page layout is identical with or without compression.
- **Always, in merge mode**: unused objects are dropped and streams are deflated. This is lossless.

### Behavior and caveats

- For images already inside a PDF, MuPDF downsamples in halving steps, so the result lands between the target and roughly twice the target DPI (a ~590 DPI image with `--max-dpi 150` ends up around 295 DPI). Directly embedded photos are resized exactly.
- Going below ~100 DPI prints a warning: scanned text can become hard to read.
- Shrink mode reports before/after sizes. If the result is not smaller (size comes from fonts, embedded files, or images already at low resolution), **no file is written** and the original is kept.
- Shrink mode never overwrites its input.
- Digitally signed PDFs lose their signature when rewritten (a warning is shown if signature fields are found). This is also true of merging.
- Password-protected PDFs are rejected; remove the password first. In merge mode they are skipped and reported.
- Recompressed images are converted to JPEG where possible.

## Merge-mode behavior

- Files are sorted naturally (`file2` before `file10`).
- EXIF orientation is respected. Landscape images fill the page width; portrait images keep their natural size and are only shrunk to fit.
- Videos show their first frame with a play badge and a caption; audio files get a placeholder page.
- PDFs and converted spreadsheets get a title page followed by their original pages.
- A file that fails is skipped, any partial pages are rolled back, and it is listed in a red summary at the end.
- If the output file sits inside the input folder, it is excluded from the next run.

## License

GPL-3.0, see [LICENSE](LICENSE).