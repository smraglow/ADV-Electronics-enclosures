"""Build PanelBack (Type C enclosure back panel) as a native SOLIDWORKS sheet metal part.

Same coordinate frame as MetalTop/MetalBottom (X = length, Y = width, Z = up; origin
at the inside of MetalTop's top plate), so the parts line up at the origin in an
assembly. The panel is a flat base flange (SendCutSend 1.6 mm gauge table) whose
inside face sits just outside MetalTop's end tabs at the +X end.

Connector cutouts are library features from cutouts/ (build_cutouts.py), each tied
to a point in the "Connector-Locations" sketch: move a point to move its cutout.

    python build_panelback.py [OUT.SLDPRT]
"""
import os, sys, json
from swlib import *

P = json.load(open(os.path.join(HERE, "params.json")))["params"]
# never default to the master file: open_fresh() deletes the target before rebuilding
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "PanelBack_generated.SLDPRT")

# connector centres, viewed from outside (x = model Y, y = model Z), as in the FreeCAD model
CONNECTORS = [
    ("DB25",            70, -45),
    ("Amphenol D-hole",  5, -45),
    ("RJ22",            35, -25),
    ("RJ22",            35, -65),
]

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

# --- panel plane: OUTSIDE face of the panel, parallel to the Front Plane -------------
# (the base flange thickness then goes inward, toward the box, by default)
m.ClearSelection2(True); part.select("Front Plane", "PLANE")
x_in = L / 2 + t + r
x_out = x_in + t
_before = set(feature_names(m))
part.fm.InsertRefPlane(C.swRefPlaneReferenceConstraint_Distance, x_out * MM, 0, 0, 0, 0)
pl_name = [n for n, ty in feature_names(m) if ty == "RefPlane" and (n, ty) not in _before][0]
part.feature(pl_name).Name = "Panel Plane"
part.equation("D1@Panel Plane", '"length" / 2 + 2 * "sheetthickness" + "bendradius"')

# --- outline: rounded rectangle (sketch x = model Y, y = model Z) --------------------
s = Sk(part, "Panel Plane")
R = t + r
top, bot = -r, -(H + r)             # arc centre heights: the outline runs from Z = t down to -(H + 2r + t)
part.sk.AddToDB = True
segs = []
P2 = lambda x, y: (x * MM, y * MM, 0)
hx = W / 2
lines = [((hx + R, bot), (hx + R, top)), ((hx, top + R), (-hx, top + R)),
         ((-hx - R, top), (-hx - R, bot)), ((-hx, bot - R), (hx, bot - R))]
arcs = [((hx, top), (hx + R, top), (hx, top + R)), ((-hx, top), (-hx, top + R), (-hx - R, top)),
        ((-hx, bot), (-hx - R, bot), (-hx, bot - R)), ((hx, bot), (hx, bot - R), (hx + R, bot))]
L_ = [cast("ISketchSegment", part.sk.CreateLine(*P2(*a), *P2(*b))) for a, b in lines]
A_ = [cast("ISketchSegment", part.sk.CreateArc(*P2(*c), *P2(*a), *P2(*b), 1)) for c, a, b in arcs]
part.sk.AddToDB = False
def sel(*objs):
    m.ClearSelection2(True)
    for o in objs: o.Select4(True, None)
def pts(seg):
    q = cast("ISketchLine", seg) if seg.GetType() == C.swSketchLINE else cast("ISketchArc", seg)
    return cast("ISketchPoint", q.GetStartPoint2()), cast("ISketchPoint", q.GetEndPoint2())
# corner i joins line i (end) -> arc i (start) -> line i+1 (start)
for i in range(4):
    sel(pts(L_[i])[1], pts(A_[i])[0]); m.SketchAddConstraints("sgMERGEPOINTS")
    sel(pts(A_[i])[1], pts(L_[(i + 1) % 4])[0]); m.SketchAddConstraints("sgMERGEPOINTS")
    sel(L_[i], A_[i]); m.SketchAddConstraints("sgTANGENT")
    sel(A_[i], L_[(i + 1) % 4]); m.SketchAddConstraints("sgTANGENT")
for i, ln in enumerate(L_):
    sel(ln); m.SketchAddConstraints("sgVERTICAL2D" if i % 2 == 0 else "sgHORIZONTAL2D")
for a in A_[1:]:
    sel(A_[0], a); m.SketchAddConstraints("sgSAMELENGTH")      # equal radii
sel(A_[0]); s.eqs.append((s.dim("AddRadialDimension2", (hx + 10, top + 10)), '"sheetthickness" + "bendradius"'))
# straight sides + equal radii leave 4 free positions (right, top, left, bottom): dimension
# the top-right centre in x and y, the top-left in x, the bottom-left in y. More would be
# redundant (driven dimensions -> equation errors).
def cen(i): return cast("ISketchPoint", cast("ISketchArc", A_[i]).GetCenterPoint2())
s.to_origin(cen(0), "x", '"width" / 2', (hx / 2, top + 8))
s.to_origin(cen(0), "y", '"bendradius"', (hx + 8, top / 2))
s.to_origin(cen(1), "x", '"width" / 2', (-hx / 2, top + 8))
s.to_origin(cen(2), "y", '"height" + "bendradius"', (-hx - 8, bot / 2))
print("outline status", s.sk.GetConstrainedStatus(), "(3 = fully defined)")
prof = s.close()

# --- base flange from the closed profile: 1.6 mm from the gauge table, inward (-X) ---
fd = cast("IBaseFlangeFeatureData", part.fm.CreateDefinition(C.swFmBaseFlange))
use_gauge_table(fd, r)
m.ClearSelection2(True); part.select(prof, "SKETCH")
bf = cast("IFeature", part.fm.CreateFeature(fd))
bb = part.bbox()
print("base flange", bf.Name if bf else "FAILED", "bbox", [round(v, 3) for v in bb])
assert abs(bb[0] - x_in) < 0.01 and abs(bb[3] - x_out) < 0.01, "panel thickness went the wrong way"

cfg = cast("IConfiguration", m.GetActiveConfiguration()).Name
cast("IPartDoc", m).SetMaterialPropertyName2(cfg, MATERIAL_DB, MATERIAL)

# --- clearance holes for MetalTop's tapped end-tab holes (same pattern as MetalBottom's wall) ---
hs = Sk(part, "Panel Plane")
for sx in (-1, 0, 1):
    hs.circle(sx * (W - 32) / 2, -(t + ins), G["hole"], '("width" - 32) / 2', '"sheetthickness" + "holeinset"', '"hole"')
for sx in (-1, 1):
    xs = sx * (W / 2 - ins)
    hs.circle(xs, -17, G["hole"], '"width" / 2 - "holeinset"', None, '"hole"')
    hs.circle(xs, -(H / 2 + 3), G["hole"], '"width" / 2 - "holeinset"', '"height" / 2 + 3', '"hole"')
    hs.circle(xs, -(H - 11), G["hole"], '"width" / 2 - "holeinset"', '"height" - 11', '"hole"')
cut(part, hs.close(), "Panel-Holes")

# --- connector cutouts: library features on the outside face, one locator point each ---
ls = Sk(part, "Panel Plane")
loc = [(name, ls.point(x, y)) for name, x, y in CONNECTORS]
ls.close()
cast("IFeature", part.feature(ls.name)).Name = "Connector-Locations"
def locator_points():
    """Fresh handles to the locator points (handles go stale after a rebuild), keyed by (x, y) in mm."""
    sk_ = cast("ISketch", part.feature("Connector-Locations").GetSpecificFeature2())
    return {(round(q.X / MM, 3), round(q.Y / MM, 3)): q
            for q in (cast("ISketchPoint", p_) for p_ in sk_.GetSketchPoints2() or [])}
face_pt = (x_out, -60, -30)          # a spot on the outside face clear of every cutout
counts = {}
for (name, x, y) in CONNECTORS:
    pt = locator_points()[(float(x), float(y))]
    v0 = part.mass()[0]
    counts[name] = counts.get(name, 0) + 1
    f = insert_cutout(part, name, face_pt, pt, f"{name}<{counts[name]}>")
    cs = set()
    for fc in f.GetFaces() or []:
        for e in cast("IFace2", fc).GetEdges() or []:
            cv = cast("ICurve", cast("IEdge", e).GetCurve())
            if cv.IsCircle(): cs.add(tuple(round(v / MM, 2) for v in cv.CircleParams[1:3]))
    print(f"  {f.Name}: removed {v0 - part.mass()[0]:.1f} mm^3, error {f.GetErrorCode2()}, circle centres (Y, Z) {sorted(cs)}")

m.ForceRebuild3(False)
print("final bbox", [round(v, 3) for v in part.bbox()], "vol", round(part.mass()[0], 1))
print("linked to TypeC_globals.txt:", link_global_file(m)); m.ForceRebuild3(False)
print("save", m.SaveAs3(OUT, 0, C.swSaveAsOptions_Silent))
for n_, ty in feature_names(m):
    if ty == "EqnFolder": print("equations folder error code", part.feature(n_).GetErrorCode2()[0], "(0 = ok)")
