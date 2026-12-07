# Pictures

{meth}`xlcraft.Sheet.insert_picture` inserts a picture over the cells, as Excel's Insert > Pictures
> Place over Cells does, and returns its name (`Picture 2`, `Picture 4`, ... as Excel numbers
them). PNG, GIF, JPEG, TIFF, EMF and placeable WMF files are taken; BMP, WebP and SVG are refused.

## Size

The size Excel gives a picture is a value that follows the workbook's platform (`platform=` on
{func}`xlcraft.open` and {func}`xlcraft.new`), captured from both platforms' dialogs:

| | Windows | Mac |
|---|---|---|
| a picture's own resolution | as stored: a JPEG's EXIF resolution first, then its JFIF density in dots an inch; a PNG's `pHYs`; a TIFF's resolution | the same, in whole dots an inch |
| no resolution (GIF, PNG without `pHYs`, JPEG without units) | 96 dpi | 144 dpi |
| rounding | to the nearest EMU | each side floored to whole points |
| EMF | its frame in its device's pixels, floored, plus one, at 96 an inch | the same count, a point each |
| WMF | its units through its units an inch: xlcraft's choice, as Excel sizes it through the screen's reported resolution, which differs between machines | its units through its units an inch |

`width=` and `height=` (in points) replace that size; one of them alone keeps the aspect ratio.

## Place

The picture is anchored to the cells it covers from the cell's top-left corner, moving with them
but keeping its size (a two-cell anchor, `editAs="oneCell"`), with its aspect ratio locked; its
far corner is measured on the sheet's column widths and row heights for the platform
(`xlformat.SheetGrid`), as Excel measures them.

## Pictures of high resolution

Excel's Insert Picture dialog marks a raster picture for print (`cstate="print"`) when its pixels
over the size it is shown at come to 220.5 an inch or more, across or down. Excel for Windows shows
a picture at its file's own resolution; Excel for Mac at whole points, cut, so there the picture's
pixel size counts as well (captures `picture_dpi`, `picture_routes`, `picture_marks`,
`picture_bands` and `picture_edges` in xlio). xlcraft marks it by the same rule.

**Known deviation.** Excel stores a marked picture resampled to about 220 ppi, as a JPEG or a
smaller PNG, where that is smaller than the file given, and as given otherwise. xlcraft keeps the
picture's bytes as given in every case, since resampling needs an image library; the picture's
size, place and mark are still Excel's.
