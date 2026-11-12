import sys, json
REV_T = True  # thickness grows outward from the inner-mold-line sketch
from swlib import *

import os, openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
P = json.load(open(os.path.join(HERE, "params.json")))["params"]
GAUGE_TABLE = os.path.join(HERE, "gauge_tables", "SendCutSend 5052-H32 mm.xlsx")
MATERIAL = ("Custom Materials", "5052-H32")   # custom copy whose Sheet Metal tab links GAUGE_TABLE

def read_gauge(path):
    """First gauge row of a SOLIDWORKS gauge table: (name, thickness_mm, radius_mm, k)."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    k = next(r[1] for r in rows if r[0] == "K-Factor")
    i = next(i for i, r in enumerate(rows) if r[0] == "Gauge No.") + 1
    name, thk, radii = rows[i][:3]
    return name, float(thk), float(str(radii).split(";")[0]), float(k)

GAUGE, P["thickness"], P["bendradius"], KFACTOR = read_gauge(GAUGE_TABLE)
print("gauge", GAUGE, "t", P["thickness"], "r", P["bendradius"], "k", KFACTOR)
swApp = app()
_dimprompt = swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate)
swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, False)
import atexit; atexit.register(lambda: swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, _dimprompt))
# discard scratch parts left by earlier test runs (never saved, so no path)
for d in list(swApp.GetDocuments() or []):
    md = cast('IModelDoc2', d)
    if md.GetPathName() == '' and md.GetTitle().startswith('Part'): swApp.CloseDoc(md.GetTitle())
DEV = r"C:/Users/SeanRaglow/AppData/Local/Temp/claude/e16c3b28e8bc52c0/1c0fef0b-4eee-4f8b-abd4-bb694edd1f03/scratchpad/sw/MetalTop_dev.SLDPRT"
part = open_fresh(swApp, DEV)
m = part.m

# --- global variables (inputs) -------------------------------------------
G = dict(length=P["length"], width=P["width"], height=P["height"], sheetthickness=P["thickness"],
         bendradius=P["bendradius"], taphole=P["taphole"], holeinset=P["holeinset"],
         tablen=11, flangelen=20)   # tablen 11 (FreeCAD 9): room for the 8-32 holes clear of the bends
for k, v in G.items(): part.gvar(k, v)
part.gvar("reliefdepth", '"bendradius" + "sheetthickness" + 0.508')

# --- cross-section sketch on Front plane: inner mold lines of the U -------
r, t = G["bendradius"], G["sheetthickness"]
xi = G["width"] / 2 + r                 # inner face of side walls
yb = -(G["height"] + 2 * r)             # inner (top) face of bottom flanges
xf = xi - (G["flangelen"] + r)          # free edge of bottom flanges
part.select("Front Plane", "PLANE")
part.sk.InsertSketch(True)
pts = [(-xf, yb), (-xi, yb), (-xi, 0), (xi, 0), (xi, yb), (xf, yb)]
lines = []
for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
    lines.append(cast("ISketchSegment", part.sk.CreateLine(x1*MM, y1*MM, 0, x2*MM, y2*MM, 0)))
fl, sl, top, sr, fr = lines
def rel(segs, kind, extra=None):
    m.ClearSelection2(True)
    for s_ in segs: s_.Select4(True, None)
    if extra: part.select(*extra, append=True)
    m.SketchAddConstraints(kind)
rel([top], "sgATMIDDLE", ("Point1@Origin", "EXTSKETCHPOINT"))
rel([sl, sr], "sgSAMELENGTH")
rel([fl, fr], "sgSAMELENGTH")
def dim(seg, dx, dy):
    m.ClearSelection2(True); seg.Select4(False, None)
    x, y = seg_mid(seg)
    dd = cast("IDisplayDimension", m.AddDimension2(x + dx*MM, y + dy*MM, 0))
    return cast("IDimension", dd.GetDimension2(0)).FullName
d_top = dim(top, 0, 15)
d_side = dim(sl, -15, 0)
d_flange = dim(fl, 0, -15)
m.ClearSelection2(True)
skobj = cast("ISketch", part.sk.ActiveSketch)
print("sketch dims", d_top, d_side, d_flange, "constrained status", skobj.GetConstrainedStatus())
part.sk.InsertSketch(True)
sk_name = cast("IFeature", m.FeatureByPositionReverse(0)).Name
d_top, d_side, d_flange = [n.rsplit("@",1)[0] for n in (d_top, d_side, d_flange)]
part.equation(d_top, '"width" + 2 * "bendradius"')
part.equation(d_side, '"height" + 2 * "bendradius"')
part.equation(d_flange, '"flangelen" + "bendradius"')
m.EditRebuild3()

# --- material (carries the sheet metal parameters via the gauge table) ------
cast("IPartDoc", m).SetMaterialPropertyName2("", *MATERIAL)
print("material", cast("IPartDoc", m).GetMaterialPropertyName2("", "") )

# --- base flange --------------------------------------------------------
part.select(sk_name, "SKETCH")
fd = cast("IBaseFlangeFeatureData", part.fm.CreateDefinition(C.swFmBaseFlange))
fd.OffsetDirections = 2
fd.D1EndConditionType = C.swEndCondBlind
fd.D1EndConditionDistance = G["length"] / 2 * MM
fd.D2EndConditionType = C.swEndCondBlind
fd.D2EndConditionDistance = G["length"] / 2 * MM
fd.ReverseThickness = REV_T
fd.UseGaugeTable = True
fd.GaugeTablePath = GAUGE_TABLE
fd.ThicknessTableName = GAUGE
fd.TableRadius = r * MM
fd.OverrideThickness = False; fd.OverrideRadius = False; fd.OverrideKFactor = False
print("  table thickness", round(fd.TableThickness / MM, 4), "radius", round(fd.TableRadius / MM, 4), "k", fd.TableKFactor)
part.select(sk_name, "SKETCH")
bf = part.fm.CreateFeature(fd)
bf = cast("IFeature", bf)
print("base flange", bf.Name if bf else None)
# the body needs the material itself (a part-level material set before the body existed doesn't reach it)
cfg = cast("IConfiguration", m.GetActiveConfiguration()).Name
for b in part.body():
    print("body material set:", b.SetMaterialProperty(cfg, *MATERIAL), "->", b.GetMaterialPropertyName(cfg))
smf = part.feature("Sheet-Metal1")
sm = cast("ISheetMetalFeatureData", smf.GetDefinition())
sm.AccessSelections(m, None)
sm.UseMaterialSheetMetalParameters = True     # follow the body material (5052-H32 custom -> SendCutSend gauge table)
print("switch Sheet-Metal1 to material params:", smf.ModifyDefinition(sm, m, None))
sm = cast("ISheetMetalFeatureData", smf.GetDefinition())
print("  uses material:", sm.UseMaterialSheetMetalParameters)
print("sheet metal: t", round(sm.Thickness / MM, 4), "r", round(sm.BendRadius / MM, 4), "k", sm.KFactor)

print("bbox", [round(v,3) for v in part.bbox()])
print("vol/area", part.mass())
feats=[]; f=cast("IFeature", m.FirstFeature())
while f is not None:
    feats.append((f.Name, f.GetTypeName2())); f=cast("IFeature", f.GetNextFeature())
print(feats)

# --- end tabs: one edge flange per end (top tab + both side tabs) -------
import math
mu = cast("IMathUtility", swApp.GetMathUtility())
near = lambda u, v: abs(u - v) < 1e-3
L = G["tablen"] + r                      # flange length to inner virtual sharp
gap = t                                  # tab ends stop this far short of the edge ends
side_top = G["tablen"] + r + 0.5         # side tabs start below the top tab (corner clearance)
xe = G["length"] / 2

def end_edges(x):
    """Inner-face edges at one end: top plate (z=0) and both side walls (|y| = width/2 + r)."""
    top = lambda pa, pb, l: l and near(pa[0], x) and near(pb[0], x) and near(pa[2], 0) and near(pb[2], 0)
    side = lambda s: (lambda pa, pb, l: l and near(pa[0], x) and near(pb[0], x)
                      and near(pa[1], s * xi) and near(pb[1], s * xi))
    return [find_edges(part, f)[0] for f in (top, side(1), side(-1))]

def inset_for(pt):
    """How far the tab stops short of this edge end."""
    if near(pt[2], 0): return gap                    # top tab ends (near the side bends)
    if pt[2] > -r - 1e-3: return side_top             # side tab, top end
    return gap                                        # side tab, bottom end

def tab_sketch(edge):
    pa, pb, _ = edge_info(edge)
    feat = cast("IFeature", m.InsertSketchForEdgeFlange(edge, math.pi / 2, False))
    feat.Select2(False, 0); m.EditSketch()
    sk = cast("ISketch", m.GetActiveSketch2())
    to_sk = cast("IMathTransform", sk.ModelToSketchTransform)
    def sk_pt(pt):
        mp = cast("IMathPoint", mu.CreatePoint(wc.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [v * MM for v in pt])))
        return cast("IMathPoint", mp.MultiplyTransform(to_sk)).ArrayData
    qa, qb = sk_pt(pa), sk_pt(pb)
    ia, ib = inset_for(pa) * MM, inset_for(pb) * MM
    if qa[0] > qb[0]: qa, qb, ia, ib = qb, qa, ib, ia
    x0, x1, y, h = qa[0] + ia, qb[0] - ib, qa[1], L * MM
    pts = [(x0, y), (x0, y + h), (x1, y + h), (x1, y), (x0, y)]
    for (u1, v1), (u2, v2) in zip(pts, pts[1:]):
        part.sk.CreateLine(u1, v1, 0, u2, v2, 0)
    m.InsertSketch2(True)
    m.ClearSelection2(True)
    return feat

for x in (xe, -xe):
    sketches = []
    for i in range(3):
        for attempt in range(4):
            try:
                m.ForceRebuild3(False)
                sketches.append(tab_sketch(end_edges(x)[i]))
                break
            except pythoncom.com_error:
                if m.GetActiveSketch2() is not None: m.InsertSketch2(False)
                print("   retrying tab sketch", i)
        else:
            raise RuntimeError("could not sketch end tab")
    edges = end_edges(x)              # re-fetch: edge refs go stale while sketching
    fd = cast("IEdgeFlangeFeatureData", part.fm.CreateDefinition(C.swFmEdgeFlange))
    fd.AddEdges(disp_array(edges), disp_array([cast("ISketch", f.GetSpecificFeature2()) for f in sketches]))
    fd.UseDefaultBendRadius = True
    fd.BendAngle = math.pi / 2
    fd.OffsetType = C.swFlangeOffsetBlind
    fd.OffsetDistance = L * MM
    fd.OffsetDimType = C.swFlangeDimTypeInnerVirtualSharp
    fd.PositionType = C.swFlangePositionTypeBendOutside
    fd.UseDefaultBendRelief = False
    fd.AutoReliefType = C.swSheetMetalReliefRectangular
    fd.UseReliefRatio = False
    fd.ReliefWidth = t * MM
    fd.ReliefDepth = (r + t + 0.508) * MM
    ef = cast("IFeature", part.fm.CreateFeature(fd))
    print("end tabs at x=%+.1f:" % x, ef.Name if ef else "FAILED", "bbox", [round(v, 3) for v in part.bbox()], "vol", round(part.mass()[0], 1))

# --- holes and vents -----------------------------------------------------
def feature_names():
    out = []; f = cast("IFeature", m.FirstFeature())
    while f is not None:
        out.append((f.Name, f.GetTypeName2())); f = cast("IFeature", f.GetNextFeature())
    return out

class HoleSketch:
    """Sketch on a reference plane; circles/slots placed in sketch coordinates (mm)."""
    def __init__(self, plane):
        self._before = set(feature_names())
        m.ClearSelection2(True)
        part.select(plane, "PLANE")
        part.sk.InsertSketch(True)
        self.sk = cast("ISketch", m.GetActiveSketch2())
        self.eqs = []
    def _dim(self, kind, at):
        dd = cast("IDisplayDimension", getattr(m, kind)(at[0] * MM, at[1] * MM, 0))
        return cast("IDimension", dd.GetDimension2(0)).FullName.rsplit("@", 1)[0]
    def circle(self, x, y, dia, ex=None, ey=None, edia=None):
        part.sk.AddToDB = True
        seg = cast("ISketchSegment", part.sk.CreateCircleByRadius(x * MM, y * MM, 0, dia / 2 * MM))
        part.sk.AddToDB = False
        cp = cast("ISketchPoint", cast("ISketchArc", seg).GetCenterPoint2())
        m.ClearSelection2(True); seg.Select4(False, None)
        n = self._dim("AddDiameterDimension2", (x + dia, y + dia))
        if edia: self.eqs.append((n, edia))
        for axis, val, expr in (("x", x, ex), ("y", y, ey)):
            m.ClearSelection2(True); cp.Select4(False, None); part.select("Point1@Origin", "EXTSKETCHPOINT", append=True)
            if abs(val) < 1e-6:
                m.SketchAddConstraints("sgVERTICALPOINTS2D" if axis == "x" else "sgHORIZONTALPOINTS2D")
            else:
                at = (x / 2, y + 6) if axis == "x" else (x + 6, y / 2)
                n = self._dim("AddHorizontalDimension2" if axis == "x" else "AddVerticalDimension2", at)
                if expr: self.eqs.append((n, expr))
        m.ClearSelection2(True)
    def rect(self, cx, cy, w, h, ecx, ecy, ew, eh):
        """Rectangle with corner (cx, cy) and signed size (w, h); corner dimensioned to the origin."""
        part.sk.AddToDB = True    # no snapping to model edges/vertices: only the dimensions may define the rectangle
        segs = [cast("ISketchSegment", s_) for s_ in part.sk.CreateCornerRectangle(cx * MM, cy * MM, 0, (cx + w) * MM, (cy + h) * MM, 0)]
        part.sk.AddToDB = False
        lines = [cast("ISketchLine", s_) for s_ in segs]
        def pt(l, which): return cast("ISketchPoint", l.GetStartPoint2() if which == 0 else l.GetEndPoint2())
        corner = None
        for l in lines:
            for k in (0, 1):
                q = pt(l, k)
                if abs(q.X - cx * MM) < 1e-7 and abs(q.Y - cy * MM) < 1e-7: corner = q
        horiz = [sg for sg, l in zip(segs, lines) if abs(pt(l, 0).Y - pt(l, 1).Y) < 1e-9][0]
        vert = [sg for sg, l in zip(segs, lines) if abs(pt(l, 0).X - pt(l, 1).X) < 1e-9][0]
        m.ClearSelection2(True); horiz.Select4(False, None)
        self.eqs.append((self._dim("AddHorizontalDimension2", (cx + w / 2, cy + h + 4 * (1 if h > 0 else -1))), ew))
        m.ClearSelection2(True); vert.Select4(False, None)
        self.eqs.append((self._dim("AddVerticalDimension2", (cx + w + 4 * (1 if w > 0 else -1), cy + h / 2)), eh))
        for axis, expr in (("x", ecx), ("y", ecy)):
            m.ClearSelection2(True); corner.Select4(False, None); part.select("Point1@Origin", "EXTSKETCHPOINT", append=True)
            at = (cx / 2, cy - 5) if axis == "x" else (cx - 5, cy / 2)
            self.eqs.append((self._dim("AddHorizontalDimension2" if axis == "x" else "AddVerticalDimension2", at), expr))
        m.ClearSelection2(True)
    def slot(self, x1, y1, x2, y2, width):
        part.sk.CreateSketchSlot(C.swSketchSlotCreationType_line, C.swSketchSlotLengthType_CenterCenter, width * MM,
                                 x1 * MM, y1 * MM, 0, x2 * MM, y2 * MM, 0, 0, 0, 0, 1, False)
    def fix_all(self):
        m.ClearSelection2(True)
        for sgm in self.sk.GetSketchSegments() or []: cast("ISketchSegment", sgm).Select4(True, None)
        m.SketchAddConstraints("sgFIXED"); m.ClearSelection2(True)
    def close(self):
        part.sk.InsertSketch(True)
        self.name = [n for n, ty in feature_names() if ty == "ProfileFeature" and (n, ty) not in self._before][0]
        for n, e in self.eqs: part.equation(n, e)
        m.EditRebuild3()

def cut(hs, both=False, reverse=False, label=""):
    """Normal cut, through all (one or both directions). Returns (feature, removed volume)."""
    v0 = part.mass()[0]
    m.ClearSelection2(True)
    part.select(hs.name, "SKETCH")
    T = C.swEndCondThroughAll
    f = cast("IFeature", part.fm.FeatureCut4(not both, False, reverse, T, T, 0, 0, False, False, False, False, 0, 0,
                            False, False, False, False, True, True, True, True, False, False,
                            C.swStartSketchPlane, 0, False, False))
    if f and label: f.Name = label
    dv = v0 - part.mass()[0]
    print(f"  cut {label or hs.name}: {f.Name if f else 'FAILED'}  removed {dv:.1f} mm^3")
    return f, dv

def circles_at(pred):
    """Count distinct circle centres (hole/slot ends) satisfying pred(x, y, z)."""
    seen = set()
    for body in part.body():
        for e in body.GetEdges() or []:
            cv = cast("ICurve", cast("IEdge", e).GetCurve())
            if cv.IsCircle():
                c = [v / MM for v in cv.CircleParams[:3]]
                if pred(*c): seen.add(tuple(round(v, 2) for v in c))
    return len(seen)

# top vent (on the top plate) - also tells us which way "reverse" points for this template
tv = HoleSketch("Top Plane")      # sketch x = model Y, sketch y = -model X
for i in range(22):
    sy = 50 + (-84 + 8 * i)
    tv.slot(20 - 13, sy, 20 + 13, sy, 4)
tv.fix_all(); tv.close()
f, dv = cut(tv, reverse=True, label="Top-Vent")   # reverse=True cuts along the plane normal in this template
UP_IS_REVERSE = True

# end holes through both end tabs (taphole)
eh = HoleSketch("Front Plane")    # sketch x = model Y, sketch y = model Z
W, H, ins = G["width"], G["height"], G["holeinset"]
for sx in (-1, 0, 1):
    eh.circle(sx * (W - 32) / 2, -(t + ins), G["taphole"], '("width" - 32) / 2', '"sheetthickness" + "holeinset"', '"taphole"')
for sx in (-1, 1):
    xs = sx * (W / 2 - ins)
    eh.circle(xs, -17, G["taphole"], '"width" / 2 - "holeinset"', None, '"taphole"')
    eh.circle(xs, -(H / 2 + 3), G["taphole"], '"width" / 2 - "holeinset"', '"height" / 2 + 3', '"taphole"')
    eh.circle(xs, -(H - 11), G["taphole"], '"width" / 2 - "holeinset"', '"height" - 11', '"taphole"')
eh.close()
cut(eh, both=True, label="End-Tab-Holes")

# bottom-flange holes (taphole), cut downward only so the top plate is untouched
bh = HoleSketch("Top Plane")
for sx in (-1, 1):
    for sy in (-1, 0, 1):
        bh.circle(sx * (W - 20) / 2, sy * (G["length"] - 12) / 2, G["taphole"], '("width" - 20) / 2', '("length" - 12) / 2', '"taphole"')
bh.close()
cut(bh, reverse=not UP_IS_REVERSE, label="Bottom-Flange-Holes")

# side-wall mounting holes (-Y wall) and side vent (+Y wall): Right Plane, sketch x = -model X, y = model Z
mh = HoleSketch("Right Plane")
x1 = G["length"] / 2 - 13.72
for sx, ex in ((x1, '"length" / 2 - 13.72'), (x1 - 114.3, '"length" / 2 - 13.72 - 114.3')):
    for sz, ez in ((t - 22.68, '22.68 - "sheetthickness"'), (t - 22.68 - 50.8, '22.68 + 50.8 - "sheetthickness"')):
        mh.circle(-sx, sz, 7.366, ex, ez)
mh.close()
cut(mh, reverse=not UP_IS_REVERSE, label="Side-Mount-Holes")

sv = HoleSketch("Right Plane")
for i in range(22):
    sx = -(-50 + (-84 + 8 * i))
    sv.slot(sx, -40 - 18, sx, -40 + 18, 4)
sv.fix_all(); sv.close()
cut(sv, reverse=UP_IS_REVERSE, label="Side-Vent")

# --- bend reliefs at every tab end (SendCutSend: depth >= r + t + 0.020") -------
d_rel = r + t + 0.508
tr = HoleSketch("Top Plane")      # top-tab ends: notch in the top plate, inside the end gap
for sxm in (-1, 1):               # model X sign
    for sym in (-1, 1):           # model Y sign
        # sketch x = model Y, sketch y = -model X
        tr.rect(sym * W / 2, -sxm * G["length"] / 2, -sym * t, sxm * d_rel,
                '"width" / 2', '"length" / 2', '"sheetthickness"', '"reliefdepth"')
tr.close()
cut(tr, reverse=UP_IS_REVERSE, label="Top-Tab-Reliefs")

sr = HoleSketch("Right Plane")    # side-tab ends: notch in both side walls (cut both ways)
z_top = -(2 * r + G["tablen"] + 0.5)          # top end of the side tabs
z_bot = -(G["height"] + r)                    # bottom end of the side-wall edge
for sxm in (-1, 1):
    # sketch x = -model X, sketch y = model Z
    sr.rect(-sxm * G["length"] / 2, z_top, sxm * d_rel, t,
            '"length" / 2', '2 * "bendradius" + "tablen" + 0.5', '"reliefdepth"', '"sheetthickness"')
    sr.rect(-sxm * G["length"] / 2, z_bot, sxm * d_rel, t,
            '"length" / 2', '"height" + "bendradius"', '"reliefdepth"', '"sheetthickness"')
sr.close()
cut(sr, both=True, label="Side-Tab-Reliefs")

print("circle centres on -Y wall:", circles_at(lambda x, y, z: abs(y + 104.989) < 0.01), " on +Y wall:", circles_at(lambda x, y, z: abs(y - 104.989) < 0.01))
print("circle centres on top plate (z=1.6):", circles_at(lambda x, y, z: abs(z - 1.6) < 0.01), " bottom flanges (z=-97.378):", circles_at(lambda x, y, z: abs(z + 97.378) < 0.01))
print("final bbox", [round(v, 3) for v in part.bbox()], "vol", round(part.mass()[0], 1))

# 8-32 cosmetic threads on every tap hole (SendCutSend taps 0.138" holes; pick tapping in their web app)
print("8-32 threads:", add_cosmetic_threads(part, G["taphole"], "#8-32", 0.164 * 25.4, "#8-32 UNC THRU"))
print("linked to TypeC_globals.txt:", link_global_file(m)); m.ForceRebuild3(False)
