This routines will automatically draw a grid with the coordinates in AutoCAD or BricsCAD.

To use it, load GridRect_AutoCAD.LSP (command GRIDRECT) or GridRect_BricsCAD.LSP (command CND):

-> Load the lisp routine
-> Draw a rectangle, for example 50x50

![Draw Rect](../Grid/images/img1.png)

-> In the Select View, select the rectangle
-> Choose if you want to rotate the North and East text by 180 degrees (Yes or No; Y and Si also work, and Enter means No)
-> The grid is done

![Grid](../Grid/images/img2.JPG)

The coordinates are also inserted:

![Coordinates](../Grid/images/img3.JPG)

In BricsCAD, there is the command BIMGRID that draws it automatically, without routines.

![BIMGRID](../Grid/images/img4.JPG)
