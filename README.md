# MergeIntoPDF

A small command-line tool that combines a folder of mixed files into a single,
navigable PDF. Every item is labeled with its original filename, and the
result starts with a table of contents and has PDF bookmarks and page numbers.

## Supported inputs

| Type | Extensions | How it appears in the output |
|------|------------|------------------------------|
| Images | `.png` `.jpg` `.jpeg` | One page per image, EXIF orientation respected. Landscape images fill the page width; portrait images keep their natural size (shrunk only if too big). |
| Videos | `.mp4` `.mov` `.m4v` `.avi` `.mkv` | First frame, with a play-button badge and a caption saying it is a video clip. |
| PDFs | `.pdf` | A title page, followed by the original pages. |
| Spreadsheets | `.xlsx` `.xls` `.xlsm` | Converted to PDF with LibreOffice, then handled like a PDF. |
| Audio | `.qta` | A placeholder page with a speaker icon, pointing to the digital version. |

Files are processed in natural order (`file2` before `file10`). A file that
fails to process is skipped and reported in red at the end; it does not stop
the run.

> The text printed on the generated pages (table of contents, captions, page
> numbers) is in Italian.

## Requirements

- Python 3.9 or newer
- [PyMuPDF](https://pymupdf.readthedocs.io/), [Pillow](https://python-pillow.org/)
  and [opencv-python-headless](https://pypi.org/project/opencv-python-headless/)
- [LibreOffice](https://www.libreoffice.org/), only needed for spreadsheets
  (`brew install --cask libreoffice` on macOS)

The script carries its dependencies as inline metadata, so with
[uv](https://docs.astral.sh/uv/) you can simply run it and they are installed
on demand:

```
uv run mtpdf.py INPUT_FOLDER OUTPUT.pdf
```

Or install them yourself:

```
pip3 install pymupdf pillow opencv-python-headless
python3 mtpdf.py INPUT_FOLDER OUTPUT.pdf
```

## Usage

```
mtpdf.py [-h] [--image-scale PERCENT] [--max-dpi DPI]
         [--jpeg-quality 1-95]
         input_folder output
```

### Options

| Option | Default | Description |
|--------|---------|-------------|
| `--image-scale PERCENT` | `100` | Resize images and video frames to `PERCENT` of their original width and height before embedding. Must be greater than 0 and at most 100. |
| `--max-dpi DPI` | off | Downsample only images whose effective resolution on the page is higher than `DPI`. Images already at or below it are left alone. |
| `--jpeg-quality 1-95` | `92` | JPEG quality of the embedded images. |

With no options the tool behaves as before, apart from the lossless output
compression described below.

## Reducing the size of the output

All three options only affect images and video frames. **The page layout is
always computed from the original image dimensions**, so these options change
the file size but never how a page looks: images are not drawn smaller, only
stored with fewer pixels.

**`--max-dpi` (recommended starting point).** A 4000×3000 phone photo placed
on an A4 page is effectively around 550 dpi, far more than a screen or printer
needs. `--max-dpi` reduces only the images that are oversized for their
placement. Typical values:

- `150` for on-screen reading and everyday office printing
- `200` to `300` for good-quality printing

**`--image-scale`.** A blunt, predictable percentage. Note that it scales
width *and* height, so `--image-scale 50` keeps only 25% of the pixels and the
images typically get around four times smaller, not two. If you combine it
with `--max-dpi`, the stronger reduction wins.

**`--jpeg-quality`.** Often the biggest lever after resolution. Values around
80 to 85 are usually visually indistinguishable from 92 and noticeably
smaller. Going below about 60 starts to show artifacts.

**Always on:** the final PDF is saved with unused objects removed and streams
deflate-compressed, at no cost in quality.

Examples:

```
# Sensible all-rounder for sharing by email
uv run mtpdf.py ./input out.pdf --max-dpi 150 --jpeg-quality 80

# Shrink everything to half the width and height
uv run mtpdf.py ./input out.pdf --image-scale 50

# Aggressive
uv run mtpdf.py ./input out.pdf --max-dpi 110 --jpeg-quality 70
```

When the run finishes, the tool prints the size of the resulting file so you
can compare settings quickly.

### Limitations

- PDFs, and spreadsheets converted to PDF, are inserted exactly as they are.
  If most of your output size comes from scanned PDFs, these options will not
  shrink it. Compress those separately before merging.
- Downscaling is lossy and cannot be undone: keep your originals.
- Images are always re-encoded as JPEG, so transparency in PNGs is not
  preserved.

## License

Released under the GNU General Public License v3.0. See [LICENSE](LICENSE).