# ADR 0059: Units of the Numbers in a Workbook

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0052](0052-units-of-the-numbers-in-a-workbook.md)
* Relevant Components: [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::Elements`](../../lib/xlsxrb/elements/drawing.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb), [`Xlsxrb::Ooxml::Writer`](../../lib/xlsxrb/ooxml/writer/drawing_xml.rb)

---

This ADR supersedes [ADR 0052](0052-units-of-the-numbers-in-a-workbook.md). It says in rule 2 which numbers have no fraction, and restates the other rules of ADR 0052, which are unchanged.

## Context

DrawingML stores a length in English Metric Units (12,700 to a point), an angle in 60,000ths of a degree, and a percentage in thousandths of a percent. The keywords for images, shapes, and charts passed most numbers to the file as they were given, so a caller wrote the stored unit: `line_width: 12_700` for a line of one point, `rotation: 5_400_000` for a quarter turn, `fill_alpha: 50_000` for half opacity.

Not every keyword did. The line width of a chart series is given in points and multiplied on the way out, while the line width of a plot area, of an axis, and of a wall is written as it is given. The font size of a chart title is in hundredths of a point, and the font size of a legend is in points. The rotation of a chart title is in 60,000ths of a degree, and the rotation of a 3-D view is in degrees. The same name had two units in three places: the font size, the line width, and the rotation.

The rest of the API uses the units a person reads in Excel: a font size and a row height in points, a text rotation in degrees, a zoom in percent.

ADR 0047 decided this for the numbers of images, shapes, and charts. A length outside of them was left in a stored unit: `split_pane(x_split:, y_split:)` takes the position of the split in twentieths of a point, as the file holds it. Its documentation said points in `Xlsxrb.build`, twips in the value object, and nothing in a stream. A caller who wrote `x_split: 100` for 100 points got a split at 5 points.

ADR 0052 extended this to the split of a sheet. Its rule 2 says that every number may have a fraction, in the keywords of charts too. The file holds some numbers of a chart as whole numbers of the unit that the keyword takes, such as the gap between bars in percent, and `gap_width: 50.5` raises `ArgumentError` since 0.4.0. The rule said that it is taken.

A number in the stored unit cannot be checked by eye, and a number in the wrong unit is not an error: `rotation: 90` writes a turn of 0.0015 degrees, and the file opens.

## Options Considered

### Option A: Keep the stored units and document them

Rejected. The documentation of each keyword would state a different unit for the same name, and a caller still converts by hand. The three names with two units would stay.

### Option B: Put the unit in every name

A name such as `line_width_pt` or `rotation_deg` states its unit, as `width_emu` does.

Rejected. Every name with a number would change, the names in a nested keyword would repeat the unit of their neighbors, and the rest of the API (`size`, `height`, `text_rotation`) names no unit.

### Option C: A unit object or a suffix method

A caller could write `width: 1.pt` or `width: Xlsxrb.points(1)`.

Rejected. It adds a type to every number and a second way to write one, where a plain number in one unit per kind of quantity says the same.

### Option D: Leave the split of a sheet in its stored unit

`x_split` has the name of the attribute in the file, and the name could stand for the number as well.

Rejected. A frozen pane gives the same attribute as a number of columns, so the name does not tell a unit. The column width and the row height next to it are in the units Excel shows.

### Option E: Round a number where the file holds whole numbers of its unit

`gap_width: 50.5` could be written as 50 or 51.

Rejected. The number that is read is another one than the caller gave, by up to half of the unit that the caller sees. The rounding of rule 2 changes a number by less than what Excel shows.

### Option F: One unit for each kind of quantity (Selected)

An angle is in degrees, a length in points, and a percentage in percent, in every keyword and in everything a workbook returns. The conversion to the stored unit happens where the value is checked, and the conversion back where it is read.

## Principles and Rules

1. One unit for each kind of quantity:
   An angle is in degrees, a length is in points, and a percentage is in percent, where 100 is the whole. This holds for the keywords of images, shapes, and charts, for the split of a sheet (`split_pane`), and for what their value objects return.
2. A number may have a fraction:
   An Integer and a Float are both taken where the file holds the number in a finer unit than that of rule 1. A value is rounded to the nearest stored unit when it is written, and a value that is read is a Float.
   Where the file holds whole numbers of the unit of rule 1, such as the gap width, the overlap, and the hole size of a chart in percent and the rotation of its 3-D view in degrees, an Integer is taken, a Float raises `ArgumentError`, and a value that is read is an Integer.
3. A name that states its unit keeps it:
   `width_emu` and `height_emu` are in English Metric Units, as their names say.
4. An anchor offset is a length:
   The offsets of an anchor inside its cell (`from_column_offset`, `from_row_offset`, `to_column_offset`, `to_row_offset`) are in points.
5. A ratio that places something is not a percentage:
   The coordinates of a chart layout stay fractions from 0 to 1.
6. A number is checked against the range of its unit where it is given:
   A width is from 0 to 1584 points, an angle from -360 to 360 degrees, an opacity from 0 to 100 percent. Where no narrower range applies, the range is that of the stored type. A value outside the range raises `ArgumentError` that names the keyword, the range, and the unit.
7. An angle that the schema stores from 0 up to a full turn is stored in that range:
   -90 degrees is written as 270 degrees.
8. A new name takes the new unit from the start:
   A keyword that is added, or renamed, takes its number in the unit of rule 1 from the release that adds it. The name it replaces keeps its old unit for as long as it is accepted, so a call does not change its meaning without changing its spelling.
9. A name that keeps its name changes its unit in a minor release, and the change is announced before:
   No warning can be given for it, because the old and the new value are both numbers. The release before states the name, the old unit, and the new unit in the changelog. From the release that changes the unit, the range check of rule 6 rejects the large values of the stored unit, such as `rotation: 5_400_000`. A small value in the stored unit cannot be told from a value in the new unit and is taken in the new unit.
10. The split of a frozen pane is not a length:
   `freeze_pane` takes a number of rows and columns.
11. A number that does not follow the rule yet is behind, not exempt.

## Consequences

* A caller writes `line: { width: 1.5 }`, `color: { rgb: "FF0000", alpha: 50 }`, and `gradient: { angle: 90 }`, and reads the same numbers back.
* `split_pane(x_split: 100)` splits the sheet 100 points from its left edge.
* The same name has the same unit in every part of a chart.
* A number given in the stored unit by habit is rejected where it is outside the range of the new unit, and silently means something else where it is inside. The changelog entry of rule 9 is the only notice for a name that keeps its name.
* A value read from a file can have a fraction that the caller did not write: 9,525 English Metric Units are 0.75 points.
* A value is rounded to the stored unit, so a number that is written and read back can differ from the one given by less than one stored unit.
