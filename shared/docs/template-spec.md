# Template design spec

Sizes and positions are in inches on a 13.333 × 7.5 slide. `specs/classroom.json` is a full example.

- `fonts`: `heading` and `body`.
- `colors`: the 12 theme colors as hex without `#`: `dk1`, `lt1`, `dk2`, `lt2`, `accent1` to `accent6`, `hlink`, `folHlink`. Everywhere else, use their names (`tx1`, `bg1`, `tx2` and `bg2` stand for the first four).
- `decor`: named sets of shapes that layouts can share.
- `layouts`: each has a `name`, `placeholders` and optionally `type`, `background`, `decor` (set names), `shapes`, `footer` (its text color) and `sample` (example content by placeholder name).

Placeholder: `type` (`title`, `ctrTitle`, `subTitle`, `body`, `obj`, `pic`, `chart`, `tbl`), `name`, `x`, `y`, `w`, `h`, `prompt`, and optionally `size`, `color`, `bold`, `font` (`heading`), `align`, `anchor`, `bullet` (`bullet`, `number`) and `gap`.

Shape: `shape` (a PowerPoint preset such as `rect`, `roundRect`, `ellipse`, or `pencil`), `x`, `y`, `w`, `h`, `fill` and optionally `adj`. A `pencil` always reaches the bottom edge, so it has no `h`.
