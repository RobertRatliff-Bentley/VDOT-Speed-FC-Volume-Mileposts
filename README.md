# VDOT Speed Limits, Functional Class, Traffic Volume & Mileposts for MicroStation

Created by Robert Ratliff.

A MicroStation tool that pulls live data from VDOT's public ArcGIS REST services and plots it into the active model:

- **Speed limits** – zone centerlines in speed-sign colours with MUTCD R2-1 START / END sign cells
- **Functional classification** – FHWA classes 1–7 + ramps, colour-coded, with an in-drawing legend
- **Traffic volume (AADT)** – colour-coded by volume class, ADT labels, legend and a milepost table
- **Mileposts** – LRS .0 / .5 milepost panels, leaders and road lines for a county + route

Search by the current view or by county / city, with a route drop-down. Every element carries an Item Type
(`VDOT_GIS_Data`) holding its source attributes.

Website: https://robertratliff-bentley.github.io/VDOT-Speed-FC-Volume-Mileposts/

## Two versions

| Version | File(s) | Requires |
|---|---|---|
| Python (MSPy + PyQt5) | `VDOT_SpeedLimits_FC_Volume_Mileposts.py` | MicroStation CONNECT / 2023+ with Python; Shapely 2.1.2 for mileposts |
| VBA (MVBA) | `vba/` | Any MicroStation with VBA; Microsoft Forms 2.0 Object Library |

### Python – run
```
python load "C:\path\to\VDOT_SpeedLimits_FC_Volume_Mileposts.py"
```

### VBA – setup
See [`vba/README.txt`](vba/README.txt). Run with:
```
vba run [VDOT_SpeedLimits_FC_Volume_Mileposts]VDOT_Speed_FC_Vol_MP.Main
```

The active model needs a Geographic Coordinate System (e.g. VA83-SF / VA83-NF); the tool can assign one.

## Data sources
`https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services/`
- `VDOT_Posted_Speed_Limits/FeatureServer/0`
- `Functional_Classification_on_LRS_23_Feature_Service/FeatureServer/0-2`
- `VDOT_Bidirectional_Traffic_Volume_2025/FeatureServer/0`
- `VA_Jurisdictions/FeatureServer/0`
- `LRS_Route_Master/FeatureServer/0`

Data © Virginia Department of Transportation. This tool is not affiliated with or endorsed by VDOT.
