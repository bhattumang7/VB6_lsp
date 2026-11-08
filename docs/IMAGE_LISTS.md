# Image lists in .NET resource files (.resx)

A WinForms form keeps each `ImageList` control's pictures as one base64 entry of its `.resx` file, named
`<list>.ImageStream`. `read-imagelists` and `extract-imagelists` read those entries and write every picture
as a PNG with its transparency applied.

## Commands

```powershell
# JSON index of every image list in the file (no image files written)
vb6-lsp read-imagelists Form1.resx [--designer Form1.Designer.cs]

# Write each image as <dir>/<list>/<index>[_<key>].png and the same index as <dir>/index.json
vb6-lsp extract-imagelists Form1.resx out/ [--designer Form1.Designer.cs]
```

`--designer` is the designer source file of the form. Key names live only there
(`list.Images.SetKeyName(index, "KEY")`); without it, images are identified by index and the `key` of each
image is `null`. The designer file is also read for `ImageSize`, `ColorDepth` and `TransparentColor`
assignments, which win over `<list>.<Property>` entries in the `.resx`.

### Index fields

Per list: `name`, `count`, `width`, `height`, `bits_per_pixel` (of the stored strip), `has_mask`,
`transparency`, `declared` (`image_size`, `color_depth`, `transparent_color` as written in the sources, `null`
when not set), `unknown_transparent_color`, `keyed`, `extra_keys` (key names for indexes beyond the images in
the stream) and `images` (`index`, `key`, and with `extract-imagelists` the relative `file`).
A list that cannot be read has `name` and `error` only; the other lists are still written.

`transparency` says where the alpha channel came from:

| value        | meaning                                                                          |
|--------------|----------------------------------------------------------------------------------|
| `mask`       | the stream's mask strip (1 = transparent)                                        |
| `alpha`      | the alpha channel of a 32-bit strip                                              |
| `colour-key` | the declared `TransparentColor`, for a stream with neither mask nor alpha        |
| `none`       | the images are opaque                                                            |

A `TransparentColor` of `Transparent` (the default) never produces a colour key. A colour name the reader does
not know (a system colour such as `Control`) is reported in `unknown_transparent_color` and not applied.

## Stream format

1. The `.resx` entry is base64 text of a binary-serialized object with one member, `Data`, a byte array.
2. `Data` begins with the four bytes `MSFt` followed by run-length coding: `(count, value)` byte pairs, each
   expanding to `count` copies of `value`. A `Data` array that begins directly with the list signature
   (`IL`, version 1.01) is read as it is.
3. The expanded bytes are a native image list stream: a 28-byte header (signature `IL`, version, image count,
   capacity, grow, image width, image height, background colour, flags, four overlay indexes), then the colour
   strip, then (flag `0x0001`) the mask strip.
4. Each strip is a complete bitmap with its file header and info header, uncompressed (`BI_RGB`, or
   `BI_BITFIELDS` for 16 and 32 bits per pixel), bottom-up or top-down, at 1, 4, 8, 16, 24 or 32 bits per pixel.
   Images lie in the strip left to right, then top to bottom; the number of columns is the strip width divided by
   the image width.

## Not supported

Run-length coded bitmaps (`BI_RLE4`, `BI_RLE8`), core (12-byte) bitmap info headers and other bit depths are
reported as a per-list `error` rather than guessed at; none of them is written by the image list control.
