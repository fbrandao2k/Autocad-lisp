# Useful AutoCAD and BricsCAD Routines

A small collection of LISP and VBA routines I use in AutoCAD and BricsCAD. Some are my own (GridRect, GraphToCAD and GuardaCorpo_Single) and some were written by other people. Third-party files keep their original headers, and their copyright stays with their authors.

## Routines

| Routine | Command | What it does | Author | Original |
|---|---|---|---|---|
| [tlen.lsp](tlen.lsp) | `TLEN` | Adds up the total length of the selected lines, arcs, circles, polylines, splines and ellipses. | Tee Square Graphics, 1998 (from the file header) | — |
| Block Counter (not in this repository) | `BLKCOUNT`, `BLKCOUNTSETTINGS` | Counts standard and dynamic blocks and writes the result to the command line, a text or CSV file, or a table. | Lee Mac | [lee-mac.com/blockcounter.html](https://www.lee-mac.com/blockcounter.html) |
| [ZZTin.lsp](BricsCAD_Civil/Z_Scale_TIN/ZZTin.lsp) | `ZZTIN` | Copies BricsCAD TIN surfaces and scales their elevations (Z values) by a factor. | CAD Concepts, 2021 (from the file header) | [cadconcepts.co.nz](https://www.cadconcepts.co.nz/resources/z-scale-tin-surfaces) |
| [GridRect_AutoCAD.LSP](Grid/GridRect_AutoCAD.LSP) | `GRIDRECT` | Draws a coordinate grid with north and east labels inside a rectangle. | Felipe Brandão (me) | — |
| [GridRect_BricsCAD.LSP](Grid/GridRect_BricsCAD.LSP) | `CND` | BricsCAD version of the grid routine. | Felipe Brandão (me) | — |
| [ModuloImportarGraficos.bas](GraphToCAD/ModuloImportarGraficos.bas) | `ImportarGraficos` (VBA) | Turns graphs from Excel spreadsheets into CAD entities, such as SPT survey graphs. | Felipe Brandão (me) | [Video](https://www.youtube.com/watch?v=GT8lHj-xg6k) |
| [guardaCorpo_Single.lsp](BricsCAD_BIM/Handrail/guardaCorpo_Single.lsp) | `GUARDACORPO_SINGLE` | Draws 3D handrail posts and circular top rails segment by segment in BricsCAD BIM, with on-the-fly ortho toggle and axis alignment. | Felipe Brandão (me) | [3D model (Sketchfab)](https://sketchfab.com/3d-models/usina-de-etanol-e-acucar-sugar-ethanol-aba650ccb5f24522b7acfa0456025870) |

Each folder has its own README with more detail and pictures.

## How to Load a LISP Routine

1. Type `APPLOAD` in AutoCAD or BricsCAD, pick the `.lsp` file and press **Load**. You can also drag the `.lsp` file into the drawing window.
2. Type the command from the table above.

To load a routine every time the program starts, add it to the **Startup Suite** in the `APPLOAD` dialog.

## Requirements

- `ZZTIN` needs BricsCAD Pro V21 or later, as its header says.
- `GraphToCAD` was tested in BricsCAD.
- `GUARDACORPO_SINGLE` needs BricsCAD BIM (`_bimlinearsolid`) and assumes drawing units in meters.

## tlen: Total Length of Selected Elements

![tlen2](https://github.com/user-attachments/assets/93b036cf-a5c6-4bd9-af31-2ad232b18802)

## Block Counter with Table

Download it from [Lee Mac's site](https://www.lee-mac.com/blockcounter.html). I don't host a copy here.

![Count](https://github.com/user-attachments/assets/fc3c3e1c-3e1f-4e98-a66c-587e94ff490d)

## GraphToCAD: Excel Charts to CAD Entities

[Video walkthrough](https://www.youtube.com/watch?v=GT8lHj-xg6k) (in Spanish, recorded in BricsCAD).

- You pick an Excel file and the chart you want, and the chart is drawn in the drawing as lines, point symbols and text.
- Each kind of data goes on its own layer, such as `graph_borders`, `graph_grid`, `graph_x_Axis`, `graph_y_Axis` and `graph_Texts_Axis`, plus `graph_Lines_`, `graph_points_symbol_` and `graph_Texts_Points_` layers for each data series. You can then set the color and line type of each layer.
- The example in the video is a borehole log with SPT blow counts, core recovery and RQD.

## GuardaCorpo_Single: 3D Handrails for Scan-to-BIM (BricsCAD BIM)

A routine I wrote from scratch to speed up modeling industrial handrails over laser-scanned point clouds in BricsCAD BIM.

- Click post-to-post to place vertical cylindrical posts (`r = 0.024 m`, `h = 0.90 m` by default) and automatically connect their tops with a circular `_bimlinearsolid` rail — handling both flat walkways and sloped stairs.
- Press **Enter** (or type `Mudar`) at any point prompt to switch between orthogonal mode and free 3D mode (with optional X/Y/Z alignment to the previous post).
- Used to model the yellow handrails in this Sugar & Ethanol plant Scan-to-BIM project: [view the final 3D model on Sketchfab](https://sketchfab.com/3d-models/usina-de-etanol-e-acucar-sugar-ethanol-aba650ccb5f24522b7acfa0456025870).

![Yellow handrails modeled over the point cloud](BricsCAD_BIM/Handrail/images/handrails_bim_pointcloud.jpg)

See [BricsCAD_BIM/Handrail/README.md](BricsCAD_BIM/Handrail/README.md) for full usage notes and more screenshots.

## Credits

- **tlen.lsp:** © 1998 Tee Square Graphics.
- **Block Counter:** Lee Mac, [www.lee-mac.com](https://www.lee-mac.com), linked rather than copied, as his [terms of use](https://www.lee-mac.com/terms.html) prefer.
- **ZZTin.lsp:** CAD Concepts, [www.cadconcepts.co.nz](https://www.cadconcepts.co.nz).

If you are the author of a routine here and want a credit changed or the file removed, please [open an issue](https://github.com/fbrandao2k/Autocad-lisp/issues).
