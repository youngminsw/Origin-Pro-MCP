# Figure Design Origin

Rebuild a finished matplotlib figure as an Origin graph of the same pixel size, so the two images can be compared element by element. Every value and call in this skill was run on Origin Pro 2020 through the `origin-pro` MCP server and checked against the matplotlib image by measuring pixels.

## When To Use

Use this when a figure already exists as a matplotlib draft and the user wants the same figure as an Origin graph, or asks which Origin value matches a matplotlib font size, line width, marker size, or error bar.

## Workflow

1. Settle the design in matplotlib first. The matplotlib draft is the reference.
2. Ask the user before building the Origin copy.
3. Copy the draft exactly: the same data, axis limits, tick positions, colors, symbols, and text.
4. Build every panel of one figure in one tool. The Origin export is 2% taller than the matplotlib image, so panels from both tools differ in height.
5. Export both images 1200 px wide and compare them as described in [Pixel Check](#pixel-check). After each change of a value, export and measure again.

## Size Pairing

| | matplotlib | Origin |
| --- | --- | --- |
| Canvas | `figsize=(8, 6)` | default page of a new graph |
| Export | `savefig(dpi=150)` gives 1200 × 900 px | `export_graph(width=1200)` gives 1200 × 918 px |
| Plot area | `fig.add_axes([0.17, 0.15, 0.76, 0.80])` | `set_layer_geometry(left=17, top=5, width=76, height=80)` |

Origin measures `top` from the top of the page: `top = 100 − 100 × (bottom + height)`.

Keep the default page of a new graph. Every Origin value in this skill belongs to that page size.

The pairs were measured against this matplotlib style:

```python
plt.rcParams.update({
    "font.family": "Arial", "font.weight": "bold",
    "axes.labelsize": 25, "axes.labelweight": "bold",
    "xtick.labelsize": 22, "ytick.labelsize": 22,
    "xtick.direction": "in", "ytick.direction": "in",
    "xtick.major.size": 6, "ytick.major.size": 6,
    "xtick.major.width": 1.8, "ytick.major.width": 1.8,
    "axes.linewidth": 1.8,
    "mathtext.default": "regular",
})
```

## Value Table

`<ds>` is a dataset name. `set <ds> ...` lines go through `run_labtalk(script=..., window="<graph>")`.

| Item | matplotlib | Origin |
| --- | --- | --- |
| Axis title | 25 pt bold | `set_graph_font(target="axes", font_size=35, bold=True)` |
| Tick labels | 22 pt bold | `set_graph_font(target="tick", font_size=33, bold=True)`. The tool applies `font_size − 4`, so the labels are 29 pt |
| Frame | `axes.linewidth` 1.8 | `axis(op="frame", frame="closed", frame_width=2.7)` |
| Ticks | inward, bottom and left | `axis(op="tick", axis="both", tick_direction="in", show_minor=False)`, then `tick_direction="none"` for `top` and for `right` |
| Gap between tick labels and axis | default | `set_tick_labels(axis="both", offset_pct=20)` |
| x title position | default | `XB.y = y_from − k × (80 / layer height) × (y_to − y_from)` with `k = 0.106`, and `k = 0.136` for a title with a superscript |
| Solid line | `lw` | `set_plot_style(line_width=3.33 × lw)`: 1.5 → 5, 2.5 → 8.3 |
| Dashed line `--` | `lw` | `set_plot_style(line_width=4 × lw)`, then `set <ds> -d 5` |
| Square, circle, diamond | `ms` | `set <ds> -z <1.4 × ms>`: 11 → 15, 7 → 10, 4.5 → 6 |
| Triangle up, triangle down | `ms` | `set <ds> -z <1.1 × ms>`: 11 → 12, 7 → 8 |
| Error bar line | `elinewidth` | `set_plot_style(error_bar_width=1.33 × elinewidth)`: 1.5 → 2, 2.5 → 3.3 |
| Error bar cap | `capsize=6` | `set_plot_style(error_cap_width=13)` |
| Bar edge | `linewidth` 1.2, 1.0 | `set <ds> -pbw 2`, `set <ds> -pbw 1.5` |
| Bar width | width `w` at spacing `s` | `set <ds> -vg <100 × (1 − w / s)>` |
| Hatch `///` | `hatch="///"` | `set <ds> -pfp 3`, `set <ds> -pfc color(r,g,b)`, `set <ds> -pfw 2` |
| Color of a line or scatter series | hex | `set_plot_style(rgb="r,g,b")` |
| Color of a bar | edge, face | `set <ds> -c color(r,g,b)` for the edge, `set <ds> -cf color(r,g,b)` for the fill |
| Legend | added when the panels are assembled | `set_legend(visible=False)`; on a dual Y graph `legend.show=0;` on each layer |

Sizes measured in the 1200 px exports:

| Element | matplotlib | Origin |
| --- | --- | --- |
| Frame line | 4 px | 4 px |
| Tick label digit height | 32 px | 32 px |
| Axis title height | 50 px | 50 px |
| Square, `ms` 11 and `-z 15` | 24 × 24 px | 24 × 24 px |
| Square, `ms` 7 and `-z 10` | 16 × 16 px | 16 × 16 px |
| Circle, `ms` 11 and `-z 15` | 25 × 25 px | 26 × 27 px |
| Circle, `ms` 4.5 and `-z 6` | 11 × 11 px | 11 × 11 px |
| Diamond, `ms` 11 and `-z 15` | 34 × 34 px | 33 × 34 px |
| Triangle, `ms` 11 and `-z 12` | 24 × 23 px | 25 × 23 px |
| Solid line, `lw` 2.5 and 8.3 | 5 px | 5 px |
| Dashed line, `lw` 2.5 and 10 with `-d 5` | 5 px thick, dash 19 px, gap 8 px | 6 px thick, dash 18 px, gap 12 px |

## Rules For Every Graph

- A dataset is named `<book>_<column letter>`. The second column of the book `Data` is `Data_B`, the third is `Data_C`.
- `set_plot_style(plot_index=n)` counts data plots in the order they were added. Error bar plots are left out of the count.
- `layer.plot<n>` in LabTalk counts every plot, error bar plots included. With one error column per series, the second series is `layer.plot3`.
- Send one flag in each `set` command and pass `window="<graph>"` to `run_labtalk`.
- Set symbol shape, fill, and size through LabTalk: `-k 1` square, `-k 2` circle, `-k 3` triangle up, `-k 4` triangle down, `-k 5` diamond; `-kf 0` filled, `-kf 1` open; `-z` size. `set_plot_style(symbol_shape=1, symbol_size=15, open_symbol=False)` sets the same three values: in the test run the two routes gave the same image, pixel for pixel.
- Write the axis titles first and the fonts last. A title written after the font call loses its bold.
- A `null` cell in `set_worksheet_data` is a missing value and breaks a line at that row.
- Follow the order of the calls in each recipe: plots, `set_plot_style`, LabTalk symbol flags, titles and ranges, legend, layer geometry, the finish block, the x title position, export.

## Finish Block

Run this block on every graph after the build block of its recipe:

```text
axis(graph_name="Fig1", op="frame", frame="closed", frame_width=2.7)
axis(graph_name="Fig1", op="tick", axis="both", tick_direction="in", show_minor=False)
axis(graph_name="Fig1", op="tick", axis="top", tick_direction="none")
axis(graph_name="Fig1", op="tick", axis="right", tick_direction="none")
set_tick_labels(graph_name="Fig1", axis="both", offset_pct=20)
set_graph_font(graph_name="Fig1", font_name="Arial", font_size=35, target="axes", bold=True)
set_graph_font(graph_name="Fig1", font_name="Arial", font_size=33, target="tick", bold=True)
```

## Recipes

Each recipe has a build block, then the finish block above, then a closing block.

### Line And Symbol With Error Bars

matplotlib side: `errorbar(fmt="s-", ms=11, lw=1.5, elinewidth=1.5, capsize=6, capthick=1.5)` with markers `s`, `o`, `^`, `D`; limits −28 to 528 on both axes.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[0,100,200,300,400,500],[20,65,110,155,200,245],[13,13,13,13,13,13],[50,105,160,215,270,325],[13,13,13,13,13,13],[80,145,210,275,340,405],[13,13,13,13,13,13],[110,185,260,335,410,485],[13,13,13,13,13,13]]", column_names="x,y1,e1,y2,e2,y3,e3,y4,e4")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line+symbol", y_error_col=3)
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=4, plot_type="line+symbol", y_error_col=5)
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=6, plot_type="line+symbol", y_error_col=7)
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=8, plot_type="line+symbol", y_error_col=9)
set_plot_style(graph_name="Fig1", plot_index=1, rgb="33,102,172", line_width=5, error_bar_width=2, error_cap_width=13)
set_plot_style(graph_name="Fig1", plot_index=2, rgb="214,96,77", line_width=5, error_bar_width=2, error_cap_width=13)
set_plot_style(graph_name="Fig1", plot_index=3, rgb="26,152,80", line_width=5, error_bar_width=2, error_cap_width=13)
set_plot_style(graph_name="Fig1", plot_index=4, rgb="136,204,238", line_width=5, error_bar_width=2, error_cap_width=13)
run_labtalk(script="set Data_B -k 1;", window="Fig1")
run_labtalk(script="set Data_B -kf 0;", window="Fig1")
run_labtalk(script="set Data_B -z 15;", window="Fig1")
run_labtalk(script="set Data_D -k 2;", window="Fig1")
run_labtalk(script="set Data_D -kf 0;", window="Fig1")
run_labtalk(script="set Data_D -z 15;", window="Fig1")
run_labtalk(script="set Data_F -k 3;", window="Fig1")
run_labtalk(script="set Data_F -kf 0;", window="Fig1")
run_labtalk(script="set Data_F -z 12;", window="Fig1")
run_labtalk(script="set Data_H -k 5;", window="Fig1")
run_labtalk(script="set Data_H -kf 0;", window="Fig1")
run_labtalk(script="set Data_H -z 15;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="Depth (nm)")
axis(graph_name="Fig1", op="labels", axis="y", label="Intensity (a.u.)")
axis(graph_name="Fig1", op="range", axis="x", range_min=-28, range_max=528)
axis(graph_name="Fig1", op="range", axis="y", range_min=-28, range_max=528)
run_labtalk(script="layer.x.inc=100;", window="Fig1")
run_labtalk(script="layer.y.inc=100;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
run_labtalk(script="XB.y=-86.9;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/line_symbol.png", width=1200)
```

### Scatter With Dashed Fit Lines

matplotlib side: markers `s` and `^` at `ms=11`; fit lines `"--"` at `lw=2.5`; y title `Rate (nm s$^{-1}$)`.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[10,30,50,70,90],[36,62,95,128,160],[10,30,50,70,90],[45,110,160,215,270]]", column_names="x1,y1,x2,y2")
create_worksheet(book_name="Fit")
set_worksheet_data(book_name="Fit", sheet_name="Sheet1", columns="[[10,90],[33,161],[10,90],[48,272]]", column_names="fx1,fy1,fx2,fy2")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=3, y_col=4, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Fit", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Fit", data_sheet="Sheet1", x_col=3, y_col=4, plot_type="line")
set_plot_style(graph_name="Fig1", plot_index=1, rgb="33,102,172")
set_plot_style(graph_name="Fig1", plot_index=2, rgb="214,96,77")
set_plot_style(graph_name="Fig1", plot_index=3, rgb="33,102,172", line_width=10)
set_plot_style(graph_name="Fig1", plot_index=4, rgb="214,96,77", line_width=10)
run_labtalk(script="set Data_B -k 1;", window="Fig1")
run_labtalk(script="set Data_B -kf 0;", window="Fig1")
run_labtalk(script="set Data_B -z 15;", window="Fig1")
run_labtalk(script="set Data_D -k 3;", window="Fig1")
run_labtalk(script="set Data_D -kf 0;", window="Fig1")
run_labtalk(script="set Data_D -z 12;", window="Fig1")
run_labtalk(script="set Fit_B -d 5;", window="Fig1")
run_labtalk(script="set Fit_D -d 5;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="Pressure (Pa)")
axis(graph_name="Fig1", op="labels", axis="y", label="Rate (nm s\+(-1))")
axis(graph_name="Fig1", op="range", axis="x", range_min=-2, range_max=102)
axis(graph_name="Fig1", op="range", axis="y", range_min=-10, range_max=340)
run_labtalk(script="layer.x.inc=25;", window="Fig1")
run_labtalk(script="layer.y.inc=100;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
run_labtalk(script="XB.y=-47.1;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/scatter_fit.png", width=1200)
```

### Grouped Bars With Hatch And Error Bars

matplotlib side: `bar(x ± 0.2, y, width=0.368, edgecolor="black", linewidth=1.2, yerr=0.18)` with `elinewidth=2.5, capsize=6, capthick=2.5, ecolor="black"`; second series overlaid with a white `hatch="///"`; x tick labels 300, 400, 500; x tick marks hidden.

Put the bar offsets into the x columns. The bar gap is `100 × (1 − 0.368 / 1) = 63`. The category labels come from a formula on the x tick values 0, 1, 2.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[-0.2,0.8,1.8],[3.0,3.6,4.2],[0.18,0.18,0.18],[0.2,1.2,2.2],[2.6,3.0,3.5],[0.18,0.18,0.18]]", column_names="xa,a,ea,xb,b,eb")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="column", y_error_col=3)
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=4, y_col=5, plot_type="column", y_error_col=6)
set_plot_style(graph_name="Fig1", plot_index=1, error_bar_width=3.3, error_cap_width=13)
set_plot_style(graph_name="Fig1", plot_index=2, error_bar_width=3.3, error_cap_width=13)
run_labtalk(script="set Data_B -vg 63;", window="Fig1")
run_labtalk(script="set Data_B -c color(0,0,0);", window="Fig1")
run_labtalk(script="set Data_B -cf color(33,102,172);", window="Fig1")
run_labtalk(script="set Data_B -pbw 2;", window="Fig1")
run_labtalk(script="set Data_C -c color(0,0,0);", window="Fig1")
run_labtalk(script="set Data_E -vg 63;", window="Fig1")
run_labtalk(script="set Data_E -c color(0,0,0);", window="Fig1")
run_labtalk(script="set Data_E -cf color(214,96,77);", window="Fig1")
run_labtalk(script="set Data_E -pbw 2;", window="Fig1")
run_labtalk(script="set Data_F -c color(0,0,0);", window="Fig1")
run_labtalk(script="set Data_E -pfp 3;", window="Fig1")
run_labtalk(script="set Data_E -pfc color(255,255,255);", window="Fig1")
run_labtalk(script="set Data_E -pfw 2;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="Temperature (K)")
axis(graph_name="Fig1", op="labels", axis="y", label="Signal (a.u.)")
axis(graph_name="Fig1", op="range", axis="x", range_min=-0.52, range_max=2.52)
axis(graph_name="Fig1", op="range", axis="y", range_min=0, range_max=5.2)
run_labtalk(script="layer.x.inc=1;", window="Fig1")
run_labtalk(script="layer.y.inc=2;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
axis(graph_name="Fig1", op="tick", axis="x", tick_direction="none")
run_labtalk(script='layer.x.label.formula$="300+100*x";', window="Fig1")
run_labtalk(script="XB.y=-0.551;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/grouped_bars.png", width=1200)
```

### Histogram With A Density Curve

matplotlib side: `bar(centers, density, width=5, edgecolor="black", linewidth=1.0)` and a curve `"--"` at `lw=2.8`; y tick labels with two decimals.

Compute the density of each bin first and plot it at the bin centers as columns with no gap.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[22.5,27.5,32.5,37.5,42.5,47.5,52.5,57.5],[0.006,0.018,0.038,0.050,0.044,0.026,0.012,0.006]]", column_names="center,density")
create_worksheet(book_name="Curve")
set_worksheet_data(book_name="Curve", sheet_name="Sheet1", columns="[[20,25,30,35,40,45,50,55,60],[0.004,0.011,0.027,0.045,0.049,0.036,0.019,0.008,0.003]]", column_names="x,y")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="column")
add_plot_to_graph(graph_name="Fig1", data_book="Curve", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line")
set_plot_style(graph_name="Fig1", plot_index=2, rgb="11,59,102", line_width=11.2)
run_labtalk(script="set Curve_B -d 5;", window="Fig1")
run_labtalk(script="set Data_B -vg 0;", window="Fig1")
run_labtalk(script="set Data_B -c color(0,0,0);", window="Fig1")
run_labtalk(script="set Data_B -cf color(33,102,172);", window="Fig1")
run_labtalk(script="set Data_B -pbw 1.5;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="Grain size (nm)")
axis(graph_name="Fig1", op="labels", axis="y", label="Density")
axis(graph_name="Fig1", op="range", axis="x", range_min=18, range_max=62)
axis(graph_name="Fig1", op="range", axis="y", range_min=0, range_max=0.06)
run_labtalk(script="layer.x.inc=10;", window="Fig1")
run_labtalk(script="layer.y.inc=0.02;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
set_tick_labels(graph_name="Fig1", axis="y", decimal_places=2)
run_labtalk(script="XB.y=-0.00636;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/histogram.png", width=1200)
```

### Lines Only

matplotlib side: three solid lines at `lw=2.5`.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[0,100,200,300,400,500],[15,65,115,165,215,265],[100,174,248,322,396,470],[185,283,381,479,577,675]]", column_names="x,y1,y2,y3")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=3, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=4, plot_type="line")
set_plot_style(graph_name="Fig1", plot_index=1, rgb="17,65,96", line_width=8.3)
set_plot_style(graph_name="Fig1", plot_index=2, rgb="96,121,66", line_width=8.3)
set_plot_style(graph_name="Fig1", plot_index=3, rgb="235,154,96", line_width=8.3)
axis(graph_name="Fig1", op="labels", axis="x", label="Depth (nm)")
axis(graph_name="Fig1", op="labels", axis="y", label="Signal (a.u.)")
axis(graph_name="Fig1", op="range", axis="x", range_min=0, range_max=500)
axis(graph_name="Fig1", op="range", axis="y", range_min=0, range_max=750)
run_labtalk(script="layer.x.inc=100;", window="Fig1")
run_labtalk(script="layer.y.inc=250;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
run_labtalk(script="XB.y=-79.5;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/lines.png", width=1200)
```

### Dual Y Axis

matplotlib side: `fig.add_axes([0.16, 0.15, 0.66, 0.78])` with `twinx()`; left series `"s-"`, right series `"o-"`, both `ms=11, lw=2.5`; each y axis, its tick labels, and its title in the color of its series.

The right axis is the `y2` axis of layer 2. Style the right series and the right axis with `page.active=2;` at the start of each LabTalk line and `doc -uw;` at the end. The line width of the right series uses the LabTalk unit of 200 per point: `-w 1660` is 8.3 pt.

```text
create_worksheet(book_name="Data")
set_worksheet_data(book_name="Data", sheet_name="Sheet1", columns="[[0,50,100,150,200,250,300],[20,73,108,147,203,250,290],[480,400,333,285,208,130,60]]", column_names="t,rho,mag")
create_graph(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line+symbol")
set_plot_style(graph_name="Fig1", plot_index=1, rgb="33,102,172", line_width=8.3)
run_labtalk(script="set Data_B -k 1;", window="Fig1")
run_labtalk(script="set Data_B -kf 0;", window="Fig1")
run_labtalk(script="set Data_B -z 15;", window="Fig1")
add_second_y_axis(graph_name="Fig1", data_book="Data", data_sheet="Sheet1", x_col=1, y_col=3, plot_type="line+symbol", color="214,96,77")
run_labtalk(script="page.active=2; set Data_C -k 2; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; set Data_C -kf 0; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; set Data_C -z 15; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; set Data_C -c color(214,96,77); doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; set Data_C -cf color(214,96,77); doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; set Data_C -w 1660; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; legend.show=0;", window="Fig1")
run_labtalk(script="page.active=1; legend.show=0;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="right", label="Magnetization (emu/g)")
run_labtalk(script="page.active=1;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="Temperature (K)")
axis(graph_name="Fig1", op="labels", axis="y", label="Resistivity (μΩ cm)")
axis(graph_name="Fig1", op="range", axis="x", range_min=-15, range_max=315)
axis(graph_name="Fig1", op="range", axis="y", range_min=-15, range_max=315)
run_labtalk(script="layer.x.inc=100;", window="Fig1")
run_labtalk(script="layer.y.inc=100;", window="Fig1")
set_layer_geometry(graph_name="Fig1", left=16, top=7, width=66, height=78)
```

```text
run_labtalk(script="page.active=1; XB.y=-50.9;", window="Fig1")
run_labtalk(script="page.active=1; YL.color=color(33,102,172);", window="Fig1")
run_labtalk(script="page.active=1; layer.y.color=color(33,102,172);", window="Fig1")
run_labtalk(script="page.active=1; layer.y.label.color=color(33,102,172);", window="Fig1")
run_labtalk(script="page.active=2; layer.x.from=-15; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.x.to=315; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y.from=-25; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y.to=525; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y.inc=100; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.thickness=2.7; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.ticks=1; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.label.pt=29; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.label.bold=1; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.label.offsetH=-20; doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.color=color(214,96,77); doc -uw;", window="Fig1")
run_labtalk(script="page.active=2; layer.y2.label.color=color(214,96,77); doc -uw;", window="Fig1")
run_labtalk(script='page.active=2; yr.text$="\b(Magnetization (emu/g))";', window="Fig1")
run_labtalk(script="page.active=2; YR.color=color(214,96,77);", window="Fig1")
run_labtalk(script="page.active=2; YR.fsize=35;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/dual_y.png", width=1200)
```

`layer.y2.ticks=1` leaves only the inward major ticks on the right axis. `layer.y2.label.offsetH=-20` moves the right tick labels toward the axis.

### Heatmap

matplotlib side: `fig.add_axes([0.15, 0.15, 0.66, 0.78])`, `imshow(Z, origin="lower", extent=[0, 6, 0, 40], aspect="auto", cmap="viridis", vmin=0, vmax=15)`.

`mdim` takes the centers of the first and last cells: for 6 columns over 0 to 6, `x1=0.5` and `x2=5.5`. `colormap(levels=64)` makes the color steps fine and resets the palette, so the palette call follows it again.

```text
create_matrix(book_name="Map", rows=4, cols=6)
set_matrix_data(book_name="Map", data="[[14,13,12,15,11,13],[10,12,9,11,8,10],[6,7,9,5,8,6],[2,4,3,1,5,2]]")
run_labtalk(script="mdim cols:=6 rows:=4 x1:=0.5 x2:=5.5 y1:=5 y2:=35;", window="Map")
create_matrix_plot(matrix_book="Map", plot_type="heatmap", graph_name="Fig1", z_label="Counts")
colormap(graph_name="Fig1", palette="Viridis", z_min=0, z_max=15)
colormap(graph_name="Fig1", levels=64)
colormap(graph_name="Fig1", palette="Viridis")
axis(graph_name="Fig1", op="labels", axis="x", label="Fluence (×10\+(16) cm\+(-2))")
axis(graph_name="Fig1", op="labels", axis="y", label="Depth (Å)")
axis(graph_name="Fig1", op="range", axis="x", range_min=0, range_max=6)
run_labtalk(script="layer.y.from=0; layer.y.to=40; doc -uw;", window="Fig1")
run_labtalk(script="layer.x.inc=2; doc -uw;", window="Fig1")
run_labtalk(script="layer.y.inc=10; doc -uw;", window="Fig1")
run_labtalk(script="layer.x.label.rotate=0; doc -uw;", window="Fig1")
set_layer_geometry(graph_name="Fig1", left=15, top=7, width=66, height=78)
```

```text
run_labtalk(script="XB.y=-5.57;", window="Fig1")
run_labtalk(script="Spectrum1.levels.major=3; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.levels.from=0; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.levels.to=15; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.levels.inc=1; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.levels.inc$=5; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.labels.autodisp=0; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.labels.numdisp=1; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.labels.decplaces=0; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.title=0; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.left=5338; doc -uw;", window="Fig1")
run_labtalk(script="Spectrum1.top=344; doc -uw;", window="Fig1")
run_labtalk(script='label -n cbl "\b(Counts)";', window="Fig1")
run_labtalk(script="cbl.fsize=35; doc -uw;", window="Fig1")
run_labtalk(script="cbl.rotate=90; doc -uw;", window="Fig1")
run_labtalk(script="cbl.attach=0; doc -uw;", window="Fig1")
run_labtalk(script="cbl.left=6046; doc -uw;", window="Fig1")
run_labtalk(script="cbl.top=2265-cbl.height/2; doc -uw;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/heatmap.png", width=1200)
```

The color scale is the object `Spectrum1`. `Spectrum1.left`, `Spectrum1.top`, `cbl.left`, and `cbl.top` are in page units: the default page is 6432 wide and 4923 high, so 5338 is 83% of the width, 344 is 7% of the height, and 2265 is the middle of the layer. The title of the scale is a separate text object, `cbl`, rotated by 90 degrees. The numbers of the scale keep Origin's own size. When they must match the tick labels, hide the scale and its title and add the color scale when the panels are assembled:

```text
run_labtalk(script="Spectrum1.show=0; doc -uw;", window="Fig1")
run_labtalk(script="cbl.show=0; doc -uw;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/heatmap_no_scale.png", width=1200)
```

### Box Plot With Jitter

matplotlib side: box and median `lw=2.2`, whisker and caps `lw=1.8`, jitter `"o"` at `ms=4.5, alpha=0.6`, mean `"D"` at `ms=11` with a white face and `mew=1.8`; box width 0.34; x tick labels 3 and 5; x tick marks hidden.

Draw each box from line datasets. One dataset holds the box outline and the median, a second holds the whisker and its caps, with a `null` row between the pieces. The mean is a white filled diamond under an open diamond in the series color; `-kh` sets the edge thickness of the open diamond. The jitter symbols are plots 2 and 7, so their transparency is set on `layer.plot2` and `layer.plot7`: `transparency = 100 × (1 − alpha)`.

```text
create_worksheet(book_name="Box1")
set_worksheet_data(book_name="Box1", sheet_name="Sheet1", columns="[[-0.17,0.17,0.17,-0.17,-0.17,null,-0.17,0.17],[0.41,0.41,1.02,1.02,0.41,null,0.74,0.74],[0,0,null,-0.085,0.085,null,-0.085,0.085],[0.17,1.28,null,0.17,0.17,null,1.28,1.28],[0.25,0.31,0.36,0.28,0.34,0.39,0.27,0.33],[0.22,0.45,0.61,0.74,0.83,0.97,1.08,1.21],[0],[0.72],[0],[0.72]]", column_names="bx,by,wx,wy,jx,jy,mx,my,mx2,my2")
create_worksheet(book_name="Box2")
set_worksheet_data(book_name="Box2", sheet_name="Sheet1", columns="[[0.83,1.17,1.17,0.83,0.83,null,0.83,1.17],[0.89,0.89,1.74,1.74,0.89,null,1.35,1.35],[1,1,null,0.915,1.085,null,0.915,1.085],[0.42,2.33,null,0.42,0.42,null,2.33,2.33],[1.25,1.31,1.36,1.28,1.34,1.39,1.27,1.33],[0.50,0.86,1.10,1.33,1.52,1.71,1.95,2.24],[1],[1.38],[1],[1.38]]", column_names="bx,by,wx,wy,jx,jy,mx,my,mx2,my2")
create_graph(graph_name="Fig1", data_book="Box1", data_sheet="Sheet1", x_col=3, y_col=4, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Box1", data_sheet="Sheet1", x_col=5, y_col=6, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Box1", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Box1", data_sheet="Sheet1", x_col=7, y_col=8, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Box1", data_sheet="Sheet1", x_col=9, y_col=10, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Box2", data_sheet="Sheet1", x_col=3, y_col=4, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Box2", data_sheet="Sheet1", x_col=5, y_col=6, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Box2", data_sheet="Sheet1", x_col=1, y_col=2, plot_type="line")
add_plot_to_graph(graph_name="Fig1", data_book="Box2", data_sheet="Sheet1", x_col=7, y_col=8, plot_type="scatter")
add_plot_to_graph(graph_name="Fig1", data_book="Box2", data_sheet="Sheet1", x_col=9, y_col=10, plot_type="scatter")
set_plot_style(graph_name="Fig1", plot_index=1, rgb="214,96,77", line_width=6)
set_plot_style(graph_name="Fig1", plot_index=2, rgb="214,96,77")
set_plot_style(graph_name="Fig1", plot_index=3, rgb="214,96,77", line_width=7.3)
set_plot_style(graph_name="Fig1", plot_index=4, rgb="255,255,255")
set_plot_style(graph_name="Fig1", plot_index=5, rgb="214,96,77")
set_plot_style(graph_name="Fig1", plot_index=6, rgb="33,102,172", line_width=6)
set_plot_style(graph_name="Fig1", plot_index=7, rgb="33,102,172")
set_plot_style(graph_name="Fig1", plot_index=8, rgb="33,102,172", line_width=7.3)
set_plot_style(graph_name="Fig1", plot_index=9, rgb="255,255,255")
set_plot_style(graph_name="Fig1", plot_index=10, rgb="33,102,172")
run_labtalk(script="set Box1_F -k 2;", window="Fig1")
run_labtalk(script="set Box1_F -kf 0;", window="Fig1")
run_labtalk(script="set Box1_F -z 6;", window="Fig1")
run_labtalk(script="set Box1_H -k 5;", window="Fig1")
run_labtalk(script="set Box1_H -kf 0;", window="Fig1")
run_labtalk(script="set Box1_H -z 15;", window="Fig1")
run_labtalk(script="set Box1_J -k 5;", window="Fig1")
run_labtalk(script="set Box1_J -kf 1;", window="Fig1")
run_labtalk(script="set Box1_J -z 15;", window="Fig1")
run_labtalk(script="set Box1_J -kh 28;", window="Fig1")
run_labtalk(script="set Box2_F -k 2;", window="Fig1")
run_labtalk(script="set Box2_F -kf 0;", window="Fig1")
run_labtalk(script="set Box2_F -z 6;", window="Fig1")
run_labtalk(script="set Box2_H -k 5;", window="Fig1")
run_labtalk(script="set Box2_H -kf 0;", window="Fig1")
run_labtalk(script="set Box2_H -z 15;", window="Fig1")
run_labtalk(script="set Box2_J -k 5;", window="Fig1")
run_labtalk(script="set Box2_J -kf 1;", window="Fig1")
run_labtalk(script="set Box2_J -z 15;", window="Fig1")
run_labtalk(script="set Box2_J -kh 28;", window="Fig1")
run_labtalk(script="layer.plot2.symbol.transparency=40; doc -uw;", window="Fig1")
run_labtalk(script="layer.plot7.symbol.transparency=40; doc -uw;", window="Fig1")
axis(graph_name="Fig1", op="labels", axis="x", label="L\-(growth) (μm)")
axis(graph_name="Fig1", op="labels", axis="y", label="Distance (μm)")
axis(graph_name="Fig1", op="range", axis="x", range_min=-0.6, range_max=1.7)
axis(graph_name="Fig1", op="range", axis="y", range_min=-0.2, range_max=2.8)
run_labtalk(script="layer.x.inc=1;", window="Fig1")
run_labtalk(script="layer.y.inc=1;", window="Fig1")
set_legend(graph_name="Fig1", visible=False)
set_layer_geometry(graph_name="Fig1", left=17, top=5, width=76, height=80)
```

```text
axis(graph_name="Fig1", op="tick", axis="x", tick_direction="none")
run_labtalk(script='layer.x.label.formula$="3+2*x";', window="Fig1")
run_labtalk(script="XB.y=-0.518;", window="Fig1")
export_graph(graph_name="Fig1", file_path="C:/figures/box_jitter.png", width=1200)
```

## Text Markup

| Text | matplotlib | Origin |
| --- | --- | --- |
| Superscript | `s$^{-1}$` | `s\+(-1)` |
| Subscript | `$L_{growth}$` | `L\-(growth)` |
| μ, Ω, ×, Å | `$\mu$`, `$\Omega$`, `$\times$`, `$\AA$` | type the character itself; it takes the font and the bold of the title |
| Greek through markup | `$\mu$` | `\g(m)` gives μ in the Symbol font at regular weight |
| Bold text in a text object | font weight | `\b(text)` |

## Transparency

Symbols take a transparency from 0 to 100 through `layer.plot<n>.symbol.transparency=<value>; doc -uw;`. Use `100 × (1 − alpha)`. With `alpha=0.6` and a transparency of 40, a symbol of color 214, 96, 77 on white measured 230, 159, 148 in matplotlib and 237, 165, 152 in Origin.

Bar and column fills stayed opaque with every route tried: `layer.plot<n>.transparency`, `layer.plot<n>.pattern.transparency`, `layer.plot<n>.fill.transparency`, `set <ds> -paaf`, `set <ds> -paap`, `set <ds> -pft`, `set <ds> -pat`, `set <ds> -tr`. Keep a figure that needs translucent fills in matplotlib.

## Differences That Remain

- The Origin image is 2% taller.
- A line and symbol plot in Origin leaves a gap of about 3 px between the line and each symbol. matplotlib draws the line through the symbol.
- `set <ds> -d 5` is the closest built-in dash pattern. `set <ds> -ldf` left the pattern unchanged.
- Superscripts and subscripts are slightly larger in Origin.
- The numbers of the color scale keep Origin's own size.
- The Origin color scale has one extra box at each end, for values below the minimum and above the maximum.

## Pixel Check

Export both images 1200 px wide and measure these in each:

- Frame: left, right, and top edges at the same pixel. The bottom edge of the Origin frame is 2% lower.
- Frame line thickness.
- Digit height of the tick labels and capital height of the axis titles.
- Width and height of one symbol of each shape.
- Thickness of each line, and the dash and gap length of a dashed line.
- Error bar line thickness and cap width.

A difference of 1 to 2 px is a match. For a larger difference, change the Origin value, export, and measure again.
