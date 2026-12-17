# Template design spec

Sizes and positions are in inches on a 13.333 × 7.5 slide. `specs/classroom.json` is a full example.

- `fonts`: `heading` and `body`.
- `colors`: the 12 theme colors as hex without `#`: `dk1`, `lt1`, `dk2`, `lt2`, `accent1` to `accent6`, `hlink`, `folHlink`. Everywhere else, use their names (`tx1`, `bg1`, `tx2` and `bg2` stand for the first four).
- `decor`: named sets of shapes that layouts can share.
- `layouts`: each has a `name`, `placeholders` and optionally `type`, `background`, `decor` (set names), `shapes`, `footer` (its text color) and `sample` (example content by placeholder name).

Placeholder: `type` (`title`, `ctrTitle`, `subTitle`, `body`, `obj`, `pic`, `chart`, `tbl`), `name`, `x`, `y`, `w`, `h`, `prompt`, and optionally `size`, `color`, `bold`, `font` (`heading`), `align`, `anchor`, `bullet` (`bullet`, `number`) and `gap`.

Shape: `shape` (a PowerPoint preset such as `rect`, `roundRect` or `ellipse`, or one of the kinds below), `x`, `y`, `w`, `h`, and optionally `fill`, `line` (outline color), `width` (outline in points, default 1.5) and `adj`. Without `fill` or `line`, that part is not drawn. Other kinds:

- `path`: a line or outline through `points` (`[[x, y], ...]`), with optional `closed` and `smooth`. It needs no `x`, `y`, `w` or `h`.
- `drawing`: line art from `shared/drawings.json`, by `name`, at `x`, `y` and width `w`. Optional `main`, `ink` and `paper` set its colors (default `accent2`, `tx1`, `bg1`), and `flip` mirrors it. Available: `laptop`, `books`, `globe`, `cup`, `plant`, `window`, `cat`, `plane`, `tablet`, `bulb`, `notebook`, `mug`, and the small marks `plus`, `ring`, `wave`, `spark`.
- `pencil`: a colored pencil. A `pencil` always reaches the bottom edge, so it has no `h`.

To add a drawing, put it in `shared/drawings.json`: `size` is its own coordinate space and `parts` are shapes or paths, back to front. Parts use `main`, `ink` and `paper` as colors and have an `ink` outline by default. Draw original art; do not trace a reference. `specs/study-desk.json` shows scenes built from drawings.
