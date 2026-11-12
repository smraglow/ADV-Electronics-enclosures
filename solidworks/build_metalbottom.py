"""Build MetalBottom (Type C enclosure) as a native SOLIDWORKS sheet metal part.

Same coordinate frame as MetalTop (X = length, Y = width, Z = up; origin at the
inside of MetalTop's top plate), so both parts line up at the origin in an assembly.

The tray is one base flange from an L-shaped profile: base plate + front wall
(SendCutSend 1.6 mm gauge table). Holes line up with MetalTop's tapped holes
(clearance size "hole"). The wall carries the connector cutouts: library features
from cutouts/ (build_cutouts.py), each tied to a point in the "Connector-Locations"
sketch, so moving a point moves its cutout.

MetalBottom.SLDPRT is the master; this script makes a new part for reference.

    python build_metalbottom.py [OUT.SLDPRT]
"""
import os, sys, json
from swlib import *

P = json.load(open(os.path.join(HERE, "params.json")))["params"]
# never default to the master file: open_fresh() deletes the target before rebuilding
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "MetalBottom_generated.SLDPRT")

# connector centres on the wall (x = model Y, y = model Z), as in the FreeCAD model.
# On the wall's outside face (-X) templates appear rotated 180 degrees, so the plain
# "Amphenol D-hole" (flat down as drawn) comes out flat-side up here.
CONNECTORS = [("Amphenol D-hole", y, -75) for y in (-70, -40, -10, 20)] + [("IEC C14 inlet", 55, -65)]

swApp = app()
_prompt = swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate)
swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, False)   # no "modify dimension" pop-ups
import atexit; atexit.register(lambda: swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, _prompt))

part = open_fresh(swApp, OUT)
m = part.m
_, t, r, _k = read_gauge()
G = dict(length=P["length"], width=P["width"], height=P["height"], sheetthickness=t, bendradius=r,
         hole=P["hole"], holeinset=P["holeinset"])
for k_, v in G.items(): part.gvar(k_, v)
L, W, H = G["length"], G["width"], G["height"]
ins = G["holeinset"]

# --- L profile on the Right Plane (sketch x = -model X, sketch y = model Z) ---------
# Inner mold line: top face of the base (under MetalTop's bottom flanges), then the
# inside face of the front wall. The wall is at the -X end.
z_base = -(H + 2 * r + t)          # = MetalTop's bottom face
x_wall = L / 2 + t + r             # inside face of the wall (just outside MetalTop's end tabs)
s = Sk(part, "Right Plane")
part.sk.AddToDB = True
base = cast("ISketchSegment", part.sk.CreateLine(-L / 2 * MM, z_base * MM, 0, x_wall * MM, z_base * MM, 0))
wall = cast("ISketchSegment", part.sk.CreateLine(x_wall * MM, z_base * MM, 0, x_wall * MM, -r * MM, 0))
part.sk.AddToDB = False
bl, wl = cast("ISketchLine", base), cast("ISketchLine", wall)
m.ClearSelection2(True); cast("ISketchPoint", bl.GetEndPoint2()).Select4(False, None); cast("ISketchPoint", wl.GetStartPoint2()).Select4(True, None)
m.SketchAddConstraints("sgMERGEPOINTS")
m.ClearSelection2(True); base.Select4(False, None); m.SketchAddConstraints("sgHORIZONTAL2D")
m.ClearSelection2(True); wall.Select4(False, None); m.SketchAddConstraints("sgVERTICAL2D")
m.ClearSelection2(True); base.Select4(False, None)
s.eqs.append((s.dim("AddHorizontalDimension2", (0, z_base - 10)), '"length" + "sheetthickness" + "bendradius"'))
m.ClearSelection2(True); wall.Select4(False, None)
s.eqs.append((s.dim("AddVerticalDimension2", (x_wall + 10, z_base / 2)), '"height" + "sheetthickness" + "bendradius"'))
start = cast("ISketchPoint", bl.GetStartPoint2())
s.to_origin(start, "x", '"length" / 2', (-L / 4, z_base - 20))
s.to_origin(start, "y", '"height" + 2 * "bendradius" + "sheetthickness"', (-L / 2 - 10, z_base / 2))
print("profile status", s.sk.GetConstrainedStatus(), "(3 = fully defined)")
prof = s.close()

# --- base flange: gauge table, thickness outward (down / toward the outside), +/- width/2 ---
fd = cast("IBaseFlangeFeatureData", part.fm.CreateDefinition(C.swFmBaseFlange))
fd.OffsetDirections = 2
fd.D1EndConditionType = C.swEndCondBlind; fd.D1EndConditionDistance = W / 2 * MM
fd.D2EndConditionType = C.swEndCondBlind; fd.D2EndConditionDistance = W / 2 * MM
use_gauge_table(fd, r)
m.ClearSelection2(True); part.select(prof, "SKETCH")
bf = cast("IFeature", part.fm.CreateFeature(fd))
bb = part.bbox()
if abs(bb[0] + x_wall + t) > 0.01:  # thickness went inward: flip it on the finished feature
    d_ = cast("IBaseFlangeFeatureData", bf.GetDefinition())
    d_.AccessSelections(m, None)
    print("  flip: was", d_.ReverseThickness)
    d_.ReverseThickness = not d_.ReverseThickness
    bf.ModifyDefinition(d_, m, None)
    bb = part.bbox()
print("base flange", bf.Name if bf else "FAILED", "bbox", [round(v, 3) for v in bb])
assert abs(bb[0] + x_wall + t) < 0.01 and abs(bb[2] - (z_base - t)) < 0.01, "thickness went the wrong way"
part.equation("D2@" + bf.Name, '"width" / 2')
part.equation("D3@" + bf.Name, '"width" / 2')

cfg = cast("IConfiguration", m.GetActiveConfiguration()).Name
cast("IPartDoc", m).SetMaterialPropertyName2(cfg, MATERIAL_DB, MATERIAL)

# --- holes ---------------------------------------------------------------
# base-plate holes, clearance for MetalTop's tapped bottom-flange holes (Top Plane: sketch x = Y, y = -X)
bh = Sk(part, "Top Plane")
for sx in (-1, 1):
    for sy in (-1, 0, 1):
        bh.circle(sx * (W - 20) / 2, sy * (L - 12) / 2, G["hole"], '("width" - 20) / 2', '("length" - 12) / 2', '"hole"')
cut(part, bh.close(), "Base-Holes")

# front-wall holes, clearance for MetalTop's tapped end-tab holes (Front Plane: sketch x = Y, y = Z)
eh = Sk(part, "Front Plane")
for sx in (-1, 0, 1):
    eh.circle(sx * (W - 32) / 2, -(t + ins), G["hole"], '("width" - 32) / 2', '"sheetthickness" + "holeinset"', '"hole"')
for sx in (-1, 1):
    xs = sx * (W / 2 - ins)
    eh.circle(xs, -17, G["hole"], '"width" / 2 - "holeinset"', None, '"hole"')
    eh.circle(xs, -(H / 2 + 3), G["hole"], '"width" / 2 - "holeinset"', '"height" / 2 + 3', '"hole"')
    eh.circle(xs, -(H - 11), G["hole"], '"width" / 2 - "holeinset"', '"height" - 11', '"hole"')
cut(part, eh.close(), "Wall-Holes")

# --- connector cutouts: library features on the wall's outside face ---------------
ls = Sk(part, "Front Plane")
for _, x, y in CONNECTORS: ls.point(x, y)
ls.close(); part.feature(ls.name).Name = "Connector-Locations"
face_pt = (part.bbox()[0], -40, -40)     # a spot on the outside wall face clear of every cutout
def locator_points():
    """Fresh handles to the locator points (handles go stale after a rebuild), keyed by (x, y) in mm."""
    sk_ = cast("ISketch", part.feature("Connector-Locations").GetSpecificFeature2())
    return {(round(q.X / MM, 3), round(q.Y / MM, 3)): q
            for q in (cast("ISketchPoint", p_) for p_ in sk_.GetSketchPoints2() or [])}
counts = {}
for name, x, y in CONNECTORS:
    counts[name] = counts.get(name, 0) + 1
    f = insert_cutout(part, name, face_pt, locator_points()[(float(x), float(y))], f"{name}<{counts[name]}>")
    print(f"  {f.Name}: error {f.GetErrorCode2()}")

m.ForceRebuild3(False)
print("final bbox", [round(v, 3) for v in part.bbox()], "vol", round(part.mass()[0], 1))
print("linked to TypeC_globals.txt:", link_global_file(m)); m.ForceRebuild3(False)
print("save", m.SaveAs3(OUT, 0, C.swSaveAsOptions_Silent))
for n_, ty in feature_names(m):
    if ty == "EqnFolder": print("equations folder error code", part.feature(n_).GetErrorCode2()[0], "(0 = ok)")
