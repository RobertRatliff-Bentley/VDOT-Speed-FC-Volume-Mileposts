VDOT Speed Limits, Functional Class, Traffic Volume & Mileposts  -  MicroStation VBA (MVBA) version
Created by Robert Ratliff.  Port of VDOT_SpeedLimits_FC_Volume_Mileposts.py - same UI layout, light/dark theme, tabs and functions.

FILES
  frmVDOT.txt      Code for the UserForm (all controls are created at run time)
  clsEvt.cls       Event router for the run-time controls
  VDOT_Speed_FC_Vol_MP.bas  Entry point (Main)
  modConfig.bas    Service URLs, colours, levels, constants
  modJson.bas      JSON parser
  modHttp.bas      HTTP (WinHTTP) + cancel support
  modQuery.bas     VDOT REST queries, SQL where-clauses, sorting
  modDgn.bas       Coordinates (GCS), levels, elements, Item Types, zoom
  modPlot.bas      Speed signs / speed zones, functional class, traffic volume plotting
  modMilepost.bas  LRS milepost generator
  modLogo.bas      Embedded VDOT logo

ONE-TIME SETUP
  1. In MicroStation:  Utilities > Macros > Project Manager  (key-in: VBA DIALOG)
     New... -> save as  VDOT_SpeedLimits_FC_Volume_Mileposts.mvba
  2. Open the VBA editor (Alt+F11).
  3. File > Import File...  and import every .bas file and clsEvt.cls.
  4. Insert > UserForm.  In the Properties window set (Name) = frmVDOT.
  5. Right-click frmVDOT > View Code, delete anything there, and paste the whole contents of frmVDOT.txt.
  6. Tools > References: make sure these are ticked:
        Bentley MicroStation DGN x.x Object Library
        Microsoft Forms 2.0 Object Library
        (Microsoft Scripting Runtime / WinHTTP are used late-bound and are optional)
  7. Debug > Compile VDOT_SpeedLimits_FC_Volume_Mileposts, then File > Save.

RUN
  Key-in:   vba run [VDOT_SpeedLimits_FC_Volume_Mileposts]VDOT_Speed_FC_Vol_MP.Main
  (or Utilities > Macros > Macros..., pick Main)

NOTES
  - The active model needs a Geographic Coordinate System (e.g. VA83-SF) to place data.
    Use the "Assign GCS" button in the header if the pill shows "No GCS on model".
  - Milepost defaults: road line red / weight 8, milepost leader white / 8, county line yellow / 5.
  - After choosing a county, the Route box starts blank (all routes in the county).
  - All drawn elements carry Item Types (library VDOT_GIS_Data; mileposts use VirginiaCountyLRS_v1).
  - "Remove last plot" deletes the elements from the most recent plot or milepost run.
