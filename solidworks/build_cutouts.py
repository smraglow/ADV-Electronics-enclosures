"""Build the connector cutout library (SOLIDWORKS library features, .sldlfp) in cutouts/.

Each template is a through-all cut whose sketch is fully defined relative to one
centre point. That centre point is the library feature's only reference, so it is
placed by picking a sketch point in the target part. The enclosure scripts put
those points in a "Connector-Locations" sketch, and moving a point moves its
cutout. In the UI, drag the .sldlfp from the Design Library onto a face and pick a
point (or leave it unlocated and edit later).

Profiles are in mm, centred on the connector, in the template face's sketch axes.
A placed cutout follows the target face's sketch axes, which SOLIDWORKS picks per
face: on PanelBack's outside face (+X) the profile appears as drawn (seen from
outside), on MetalBottom's outside wall face (-X) it appears rotated 180 degrees.
Hence the "... 180" variants. Check the orientation after placing an asymmetric cutout.

    python build_cutouts.py            # builds every template
    python build_cutouts.py RJ22       # just one
"""
import os, sys
from swlib import *

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.join(HERE, "cutouts")
PLATE = 120          # size of the throw-away base plate in the template part


# --- profiles: each is a function(add) where add has line/arc/circle helpers ----------
def amphenol(flat_y):
    """D-hole: R10.4 with a flat 9.4 from centre (flat_y = -9.4 → flat at the bottom)."""
    def draw(a):
        x = 4.4497
        if flat_y < 0: a.arc((0, 0), (x, flat_y), (-x, flat_y))      # CCW the long way round
        else:          a.arc((0, 0), (-x, flat_y), (x, flat_y))
        a.line((-x, flat_y), (x, flat_y))
    return draw


def db25(a):
    """DB25 shell (vertical, wide side on the left) + 2 x Ø3.05 screw holes, from the FreeCAD template."""
    a.line((-5.335, -18.755), (-5.335, 18.755))
    a.arc((-2.825, 18.755), (-5.335, 18.755), (-2.3876, 21.2266), cw=True)
    a.line((-2.3876, 21.2266), (3.2624, 20.2266))
    a.arc((2.825, 17.755), (3.2624, 20.2266), (5.335, 17.755), cw=True)
    a.line((5.335, 17.755), (5.335, -17.755))
    a.arc((2.825, -17.755), (5.335, -17.755), (3.2624, -20.2266), cw=True)
    a.line((3.2624, -20.2266), (-2.3876, -21.2266))
    a.arc((-2.825, -18.755), (-2.3876, -21.2266), (-5.335, -18.755), cw=True)
    a.circle((0, -23.52), 3.05)
    a.circle((0, 23.52), 3.05)


def rj22(a):
    """Ø24 jack hole + 2 x Ø3.2 screw holes on the diagonal."""
    a.circle((0, 0), 24)
    a.circle((-11.9996, -9.5005), 3.2)
    a.circle((11.9996, 9.5005), 3.2)


def iec_c14(a):
    """IEC C14 inlet: 31.6 x 27.6 opening with R2.4 corners + 2 x Ø3.6 holes 18 above/below."""
    hx, hy, r = 15.8, 13.8, 2.4
    ix, iy = hx - r, hy - r
    a.line((hx, -iy), (hx, iy));   a.arc((ix, iy), (hx, iy), (ix, hy))
    a.line((ix, hy), (-ix, hy));   a.arc((-ix, iy), (-ix, hy), (-hx, iy))
    a.line((-hx, iy), (-hx, -iy)); a.arc((-ix, -iy), (-hx, -iy), (-ix, -hy))
    a.line((-ix, -hy), (ix, -hy)); a.arc((ix, -iy), (ix, -hy), (hx, -iy))
    a.circle((0, -18), 3.6)
    a.circle((0, 18), 3.6)


TEMPLATES = {
    "DB25": db25,
    "Amphenol D-hole": amphenol(-9.4),
    "Amphenol D-hole 180": amphenol(9.4),        # same cut rotated 180 degrees
    "RJ22": rj22,
    "IEC C14 inlet": iec_c14,
}


class Adder:
    def __init__(self, skm):
        self.skm = skm

    def line(self, p, q):
        self.skm.CreateLine(p[0] * MM, p[1] * MM, 0, q[0] * MM, q[1] * MM, 0)

    def arc(self, c, p, q, cw=False):
        """Arc centred at c from p to q (counter-clockwise unless cw)."""
        self.skm.CreateArc(c[0] * MM, c[1] * MM, 0, p[0] * MM, p[1] * MM, 0, q[0] * MM, q[1] * MM, 0, -1 if cw else 1)

    def circle(self, c, dia):
        self.skm.CreateCircleByRadius(c[0] * MM, c[1] * MM, 0, dia / 2 * MM)


def _pts(seg):
    if seg.GetType() == C.swSketchLINE:
        l = cast("ISketchLine", seg); return [cast("ISketchPoint", l.GetStartPoint2()), cast("ISketchPoint", l.GetEndPoint2())]
    a = cast("ISketchArc", seg)
    return [] if a.IsCircle() else [cast("ISketchPoint", a.GetStartPoint2()), cast("ISketchPoint", a.GetEndPoint2())]


def _same(p, q): return abs(p.X - q.X) < 1e-7 and abs(p.Y - q.Y) < 1e-7


def constrain(m, sk, centre):
    """Fully define the profile relative to the centre point only (no model references):
    merge shared endpoints, size + locate every arc/circle, make lines tangent to the arcs
    they meet, and pin any non-tangent line with horizontal/vertical + one distance."""
    segs = [cast("ISketchSegment", s) for s in sk.GetSketchSegments() or []]
    def sel(*objs):
        m.ClearSelection2(True)
        for o in objs: o.Select4(True, None)
    def add_dim(kind, x, y):
        getattr(m, kind)(x, y, 0)
    # 1. merge coincident endpoints
    allp = [(s, p) for s in segs for p in _pts(s)]
    merged = set()
    for i, (s1, p) in enumerate(allp):
        for j in range(i + 1, len(allp)):
            s2, q = allp[j]
            if j in merged or not _same(p, q): continue
            sel(p, q); m.SketchAddConstraints("sgMERGEPOINTS"); merged.add(j)
    # 2. arcs/circles: size + centre location relative to the template centre point
    arcs = [s for s in segs if s.GetType() == C.swSketchARC]
    for s in arcs:
        a = cast("ISketchArc", s); cp = cast("ISketchPoint", a.GetCenterPoint2())
        sel(s)
        add_dim("AddDiameterDimension2" if a.IsCircle() else "AddRadialDimension2", cp.X + 0.004, cp.Y + 0.004)
        if _same(cp, centre):
            sel(cp, centre); m.SketchAddConstraints("sgCOINCIDENT"); continue
        for axis in ("x", "y"):
            d = (cp.X - centre.X) if axis == "x" else (cp.Y - centre.Y)
            sel(cp, centre)
            if abs(d) < 1e-7:
                m.SketchAddConstraints("sgVERTICALPOINTS2D" if axis == "x" else "sgHORIZONTALPOINTS2D")
            else:
                add_dim("AddHorizontalDimension2" if axis == "x" else "AddVerticalDimension2",
                        (cp.X + centre.X) / 2, (cp.Y + centre.Y) / 2)
    # 3. lines: tangent to the arcs they meet, otherwise horizontal/vertical + distance
    for s in segs:
        if s.GetType() != C.swSketchLINE: continue
        a, b = _pts(s)
        dx, dy = b.X - a.X, b.Y - a.Y
        tangent = 0
        for arc in arcs:
            ar = cast("ISketchArc", arc)
            if ar.IsCircle(): continue
            c = cast("ISketchPoint", ar.GetCenterPoint2())
            for p in _pts(arc):
                for e in (a, b):
                    if _same(p, e) and abs((e.X - c.X) * dx + (e.Y - c.Y) * dy) < 1e-9 * max(1e-9, (dx * dx + dy * dy) ** .5) * 1e3:
                        sel(s, arc); m.SketchAddConstraints("sgTANGENT"); tangent += 1
        if tangent == 0:
            if abs(dy) < 1e-9:
                sel(s); m.SketchAddConstraints("sgHORIZONTAL2D")
                sel(s, centre); add_dim("AddVerticalDimension2", (a.X + b.X) / 2 + 0.003, (a.Y + centre.Y) / 2)
            elif abs(dx) < 1e-9:
                sel(s); m.SketchAddConstraints("sgVERTICAL2D")
                sel(s, centre); add_dim("AddHorizontalDimension2", (a.X + centre.X) / 2, (a.Y + b.Y) / 2 + 0.003)
    m.ClearSelection2(True)


def build(swApp, name, draw):
    out = os.path.join(OUTDIR, name + ".sldlfp")
    part = open_fresh(swApp, os.path.join(OUTDIR, "_template_tmp.SLDPRT"))
    m = part.m
    # throw-away base plate (not part of the library feature): Front Plane, 1.6 thick toward +X
    part.select("Front Plane", "PLANE"); part.sk.InsertSketch(True)
    part.sk.CreateCenterRectangle(0, 0, 0, PLATE / 2 * MM, PLATE / 2 * MM, 0); part.sk.InsertSketch(True)
    part.fm.FeatureExtrusion2(True, False, False, 0, 0, 1.6 * MM, 0, False, False, False, False, 0, 0,
                              False, False, False, False, True, True, True, 0, 0, False)
    # cut sketch on the outer face (sketch x = model Y, y = model Z, i.e. viewed from outside)
    m.ClearSelection2(True)
    if not part.ext.SelectByID2("", "FACE", 1.6 * MM, (PLATE / 2 - 1) * MM, (PLATE / 2 - 1) * MM, False, 0, None, 0):
        raise RuntimeError("could not select template face")
    part.sk.InsertSketch(True)
    sk = cast("ISketch", m.GetActiveSketch2())
    part.sk.AddToDB = True
    centre = cast("ISketchPoint", part.sk.CreatePoint(0, 0, 0))
    draw(Adder(part.sk))
    part.sk.AddToDB = False
    m.ClearSelection2(True); centre.Select4(False, None); part.select("Point1@Origin", "EXTSKETCHPOINT", append=True)
    m.SketchAddConstraints("sgCOINCIDENT")
    constrain(m, sk, centre)
    status = sk.GetConstrainedStatus()
    part.sk.InsertSketch(True)
    v0 = part.mass()[0]
    T = C.swEndCondThroughAll
    cut = cast("IFeature", part.fm.FeatureCut4(True, False, False, T, T, 0, 0, False, False, False, False, 0, 0,
                                               False, False, False, False, False, True, True, True, False, False,
                                               C.swStartSketchPlane, 0, False, False))
    if cut is None: raise RuntimeError(f"{name}: cut failed")
    cut.Name = name
    removed = v0 - part.mass()[0]
    if os.path.exists(out): os.remove(out)
    ok = m.SaveAs3(out, 0, C.swSaveAsOptions_Silent)
    swApp.CloseDoc(m.GetTitle())
    print(f"{name:26s} sketch status={status} (3 = fully defined) "
          f"cut area={removed / 1.6:7.1f} mm^2  saved={ok == 0 and os.path.exists(out)}")
    return out


if __name__ == "__main__":
    os.makedirs(OUTDIR, exist_ok=True)
    swApp = app()
    prompt = swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate)
    swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, False)
    try:
        names = sys.argv[1:] or list(TEMPLATES)
        for n in names: build(swApp, n, TEMPLATES[n])
    finally:
        swApp.SetUserPreferenceToggle(C.swInputDimValOnCreate, prompt)
