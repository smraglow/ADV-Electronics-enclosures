"""Small helpers around the SOLIDWORKS COM API (early-bound via makepy)."""
import win32com.client as wc, pythoncom
from win32com.client import gencache, constants as C
SW = gencache.EnsureModule('{83A33D31-27C5-11CE-BFD4-00400513BB57}', 0, 33, 0)
gencache.EnsureModule('{4687F359-55D0-4CD3-B6CF-2EB42C11F989}', 0, 33, 0)
MM = 0.001
NOTHING = wc.VARIANT(pythoncom.VT_DISPATCH, None)

def cast(iface, o):
    """Wrap a COM object in an early-bound interface, QueryInterface-ing to it first."""
    if o is None: return None
    cls = getattr(SW, iface)
    ole = o._oleobj_ if hasattr(o, "_oleobj_") else o
    try:
        ole = ole.QueryInterface(cls.CLSID, pythoncom.IID_IDispatch)
    except pythoncom.com_error:
        pass
    return cls(ole)

def app():
    a = cast("ISldWorks", wc.Dispatch("SldWorks.Application"))
    a.Visible = True
    return a

def disp_array(objs):
    return wc.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [o._oleobj_ if hasattr(o, "_oleobj_") else o for o in objs])

def close_empty_untitled(swApp):
    for d in list(swApp.GetDocuments() or []):
        m = cast("IModelDoc2", d)
        if m.GetPathName() == "" and m.GetType() == C.swDocPART:
            feats = cast("IFeatureManager", m.FeatureManager).GetFeatureCount(True) if hasattr(SW.IFeatureManager, "GetFeatureCount") else 0
            if feats <= 25 and not m.GetSaveFlag():
                swApp.CloseDoc(m.GetTitle())

class Part:
    def __init__(self, swApp, model):
        self.app = swApp
        self.m = cast("IModelDoc2", model)
        self.ext = cast("IModelDocExtension", self.m.Extension)
        self.fm = cast("IFeatureManager", self.m.FeatureManager)
        self.sk = cast("ISketchManager", self.m.SketchManager)
        self.eq = cast("IEquationMgr", self.m.GetEquationMgr())
        self.sel = cast("ISelectionMgr", self.m.SelectionManager)

    def gvar(self, name, expr):
        i = self.eq.Add2(-1, f'"{name}" = {expr}', True)
        if i < 0: raise RuntimeError(f"global var {name} failed")
        return i

    def equation(self, lhs, expr):
        i = self.eq.Add2(-1, f'"{lhs}" = {expr}', True)
        if i < 0: raise RuntimeError(f"equation {lhs} = {expr} failed")
        return i

    def select(self, name, typ, append=False, mark=0):
        ok = self.ext.SelectByID2(name, typ, 0, 0, 0, append, mark, None, 0)
        if not ok: raise RuntimeError(f"select {name} {typ} failed")

    def feature(self, name):
        return cast("IFeature", cast("IPartDoc", self.m).FeatureByName(name))

    def body(self):
        bodies = cast("IPartDoc", self.m).GetBodies2(C.swSolidBody, True)
        return [cast("IBody2", b) for b in bodies] if bodies else []

    def bbox(self):
        """[xmin, ymin, zmin, xmax, ymax, zmax] in mm over all solid bodies."""
        bs = [b.GetBodyBox() for b in self.body()]
        return [min(b[i] for b in bs) / MM for i in range(3)] + [max(b[i] for b in bs) / MM for i in range(3, 6)]

    def mass(self):
        mp = cast("IMassProperty", self.ext.CreateMassProperty())
        return mp.Volume / MM**3, mp.SurfaceArea / MM**2

    def dims_of(self, feat_name):
        f = self.feature(feat_name)
        out = {}
        d = f.GetFirstDisplayDimension()
        while d is not None:
            dd = cast("IDisplayDimension", d)
            dim = cast("IDimension", dd.GetDimension2(0))
            out[dim.FullName] = dim.GetSystemValue3(C.swThisConfiguration, NOTHING)[0] / MM if False else dim.Value
            d = f.GetNextDisplayDimension(d)
        return out

def open_fresh(swApp, path):
    """Close a previous dev copy at `path` (discarding it) and start a new part."""
    import os
    for d in list(swApp.GetDocuments() or []):
        md = cast("IModelDoc2", d)
        if md.GetPathName() and os.path.normcase(os.path.abspath(md.GetPathName())) == os.path.normcase(os.path.abspath(path)):
            swApp.CloseDoc(md.GetTitle())
    if os.path.exists(path): os.remove(path)
    tmpl = swApp.GetUserPreferenceStringValue(C.swDefaultTemplatePart)
    p = Part(swApp, swApp.NewDocument(tmpl, 0, 0, 0))
    p.ext.SetUserPreferenceInteger(C.swUnitSystem, 0, C.swUnitSystem_MMGS)
    return p

def seg_mid(seg):
    l = cast("ISketchLine", seg)
    a, b = cast("ISketchPoint", l.GetStartPoint2()), cast("ISketchPoint", l.GetEndPoint2())
    return ((a.X + b.X) / 2, (a.Y + b.Y) / 2)

def edge_info(e):
    """(start_mm, end_mm, is_line) for an IEdge."""
    e = cast("IEdge", e)
    a = cast("IVertex", e.GetStartVertex()); b = cast("IVertex", e.GetEndVertex())
    if a is None or b is None: return None, None, False
    pa = [v / MM for v in a.GetPoint()]; pb = [v / MM for v in b.GetPoint()]
    return pa, pb, cast("ICurve", e.GetCurve()).IsLine()

def find_edges(part, pred):
    out = []
    for body in part.body():
        for e in body.GetEdges() or []:
            try: pa, pb, line = edge_info(e)
            except pythoncom.com_error: continue
            if pa is not None and pred(pa, pb, line): out.append(cast("IEdge", e))
    return out


# --- shared by the enclosure build scripts ----------------------------------------
import os as _os
HERE = _os.path.dirname(_os.path.abspath(__file__))
GAUGE_TABLE = _os.path.join(HERE, "gauge_tables", "SendCutSend 5052-H32 mm.xlsx")
CUTOUTS = _os.path.join(HERE, "cutouts")
MATERIAL_DB = r"C:/ProgramData/SolidWorks/SOLIDWORKS 2025/Custom Materials/Custom Materials.sldmat"
MATERIAL = "5052-H32"


def read_gauge(path=GAUGE_TABLE):
    """First gauge row of a SOLIDWORKS gauge table: (name, thickness_mm, radius_mm, k)."""
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    k = next(r[1] for r in rows if r[0] == "K-Factor")
    i = next(i for i, r in enumerate(rows) if r[0] == "Gauge No.") + 1
    name, thk, radii = rows[i][:3]
    return name, float(thk), float(str(radii).split(";")[0]), float(k)


def use_gauge_table(fd, radius_mm):
    """Point a base-flange definition at the SendCutSend gauge table."""
    name = read_gauge()[0]
    fd.UseGaugeTable = True
    fd.GaugeTablePath = GAUGE_TABLE
    fd.ThicknessTableName = name
    fd.TableRadius = radius_mm * MM
    fd.OverrideThickness = False; fd.OverrideRadius = False; fd.OverrideKFactor = False


def feature_names(m):
    out = []; f = cast("IFeature", m.FirstFeature())
    while f is not None:
        out.append((f.Name, f.GetTypeName2())); f = cast("IFeature", f.GetNextFeature())
    return out


class Sk:
    """Sketch on a reference plane or named face. Geometry is added with inference off
    (AddToDB) so only the dimensions/relations added here define it; equations queued
    with the dimensions are added when the sketch closes."""
    def __init__(self, part, plane, typ="PLANE"):
        self.part, self.m = part, part.m
        self._before = set(feature_names(self.m))
        self.m.ClearSelection2(True); part.select(plane, typ); part.sk.InsertSketch(True)
        self.sk = cast("ISketch", self.m.GetActiveSketch2())
        self.eqs = []

    def dim(self, kind, at):
        dd = cast("IDisplayDimension", getattr(self.m, kind)(at[0] * MM, at[1] * MM, 0))
        return cast("IDimension", dd.GetDimension2(0)).FullName.rsplit("@", 1)[0]

    def to_origin(self, pt, axis, expr, at):
        m = self.m
        m.ClearSelection2(True); pt.Select4(False, None); self.part.select("Point1@Origin", "EXTSKETCHPOINT", append=True)
        n = self.dim("AddHorizontalDimension2" if axis == "x" else "AddVerticalDimension2", at)
        if expr: self.eqs.append((n, expr))

    def locate(self, pt, x, y, ex=None, ey=None):
        """Dimension a sketch point to the origin (or align it when the value is 0)."""
        m = self.m
        for axis, val, expr in (("x", x, ex), ("y", y, ey)):
            if abs(val) < 1e-6:
                m.ClearSelection2(True); pt.Select4(False, None); self.part.select("Point1@Origin", "EXTSKETCHPOINT", append=True)
                m.SketchAddConstraints("sgVERTICALPOINTS2D" if axis == "x" else "sgHORIZONTALPOINTS2D")
            else:
                self.to_origin(pt, axis, expr, (x / 2, y + 6) if axis == "x" else (x + 6, y / 2))
        m.ClearSelection2(True)

    def point(self, x, y, ex=None, ey=None):
        p = self.part
        p.sk.AddToDB = True
        pt = cast("ISketchPoint", p.sk.CreatePoint(x * MM, y * MM, 0))
        p.sk.AddToDB = False
        self.locate(pt, x, y, ex, ey)
        return pt

    def circle(self, x, y, dia, ex=None, ey=None, edia=None):
        p, m = self.part, self.m
        p.sk.AddToDB = True
        seg = cast("ISketchSegment", p.sk.CreateCircleByRadius(x * MM, y * MM, 0, dia / 2 * MM))
        p.sk.AddToDB = False
        cp = cast("ISketchPoint", cast("ISketchArc", seg).GetCenterPoint2())
        m.ClearSelection2(True); seg.Select4(False, None)
        n = self.dim("AddDiameterDimension2", (x + dia, y + dia))
        if edia: self.eqs.append((n, edia))
        self.locate(cp, x, y, ex, ey)

    def close(self):
        self.part.sk.InsertSketch(True)
        self.name = [n for n, ty in feature_names(self.m) if ty == "ProfileFeature" and (n, ty) not in self._before][0]
        for n, e in self.eqs: self.part.equation(n, e)
        self.m.EditRebuild3()
        return self.name


def cut(part, sk_name, label, both=True, reverse=False):
    """Through-all cut from a sketch; prints the volume removed."""
    v0 = part.mass()[0]
    part.m.ClearSelection2(True); part.select(sk_name, "SKETCH")
    T = C.swEndCondThroughAll
    f = cast("IFeature", part.fm.FeatureCut4(not both, False, reverse, T, T, 0, 0, False, False, False, False, 0, 0,
                                             False, False, False, False, True, True, True, True, False, False,
                                             C.swStartSketchPlane, 0, False, False))
    if f: f.Name = label
    print(f"  cut {label}: {'ok' if f else 'FAILED'}  removed {v0 - part.mass()[0]:.1f} mm^3")
    return f


def insert_cutout(part, template, face_point_mm, ref_point, label=None):
    """Insert cutouts/<template>.sldlfp on the face at face_point_mm (x, y, z in mm),
    with its centre tied to the sketch point ref_point."""
    m = part.m
    lf = cast("ILibraryFeatureData", part.fm.CreateDefinition(C.swFmLibraryFeature))
    if not lf.Initialize(_os.path.join(CUTOUTS, template + ".sldlfp")):
        raise RuntimeError(f"library feature {template} not found")
    m.ClearSelection2(True)
    x, y, z = (v * MM for v in face_point_mm)
    if not part.ext.SelectByID2("", "FACE", x, y, z, False, 0, None, 0):
        raise RuntimeError(f"{template}: no face at {face_point_mm}")
    f = cast("IFeature", part.fm.CreateFeature(lf))
    if f is None: raise RuntimeError(f"{template}: insert failed")
    d = cast("ILibraryFeatureData", f.GetDefinition())
    d.AccessSelections(m, None)
    m.ClearSelection2(True); ref_point.Select4(False, None)
    d.SetReferences(disp_array([ref_point]))
    f.ModifyDefinition(d, m, None)
    if f.IsSuppressed():
        m.ClearSelection2(True); f.Select2(False, 0); m.EditUnsuppress2()
    if label: f.Name = label
    m.ClearSelection2(True)
    return f


def add_cosmetic_threads(part, hole_dia_mm, size, major_dia_mm, note, standard=0, std_type="Machine Threads"):
    """Through cosmetic thread (default ANSI Inch machine thread) on every hole of hole_dia_mm.
    Holes are found once and their rim edges kept as persistent references (plain edge handles
    go stale after each insert). Each hole tries its rim edges with a through thread, then a
    blind thread one sheet thick."""
    m, ext = part.m, part.ext
    holes = {}
    for b in part.body():
        for e in b.GetEdges() or []:
            cv = cast("ICurve", cast("IEdge", e).GetCurve())
            if not cv.IsCircle(): continue
            p = cv.CircleParams
            if abs(p[6] / MM - hole_dia_mm / 2) > 0.01: continue
            ax = max(range(3), key=lambda i: abs(p[3 + i]))
            key = (ax, p[ax] > 0) + tuple(round(p[i] / MM, 2) for i in range(3) if i != ax)
            holes.setdefault(key, []).append(ext.GetPersistReference3(e))
    t = cast("ISheetMetalFeatureData", part.feature("Sheet-Metal1").GetDefinition()).Thickness
    tries = [(i, C.swEndConditionThrough, 0) for i in (0, 1)] + [(i, C.swEndConditionBlind, t) for i in (0, 1)]
    first_ok = {}                     # which try worked last time for holes on this axis: try it first
    n = 0
    for key in sorted(holes):
        f = None
        order = sorted(tries, key=lambda tr: tr != first_ok.get(key[0]))
        for tr in order:
            ref = holes[key][tr[0] % len(holes[key])]
            e = ext.GetObjectByPersistReference3(ref)
            e = e[0] if isinstance(e, tuple) else e
            if e is None: continue
            m.ClearSelection2(True); cast("IEntity", e).Select4(False, None)
            f = part.fm.InsertCosmeticThread3(standard, std_type, size, major_dia_mm * MM, tr[1], tr[2], note)
            if f: first_ok[key[0]] = tr; break
        if f: n += 1; cast("IFeature", f).Name = f"{size.lstrip('#')} Thread {n}"
        else: print("  cosmetic thread failed on hole", key)
    m.ClearSelection2(True)
    return n


GLOBALS_FILE = _os.path.join(HERE, "TypeC_globals.txt")


def read_global_file(path=GLOBALS_FILE):
    """[(name, expression)] from a SOLIDWORKS equation text file ("name"= expression per line)."""
    out = []
    for line in open(path, encoding="utf-8-sig").read().splitlines():
        if "=" in line and line.strip().startswith('"'):
            name, expr = line.split("=", 1)
            out.append((name.strip().strip('"'), expr.strip()))
    return out


def link_global_file(model, path=GLOBALS_FILE):
    """Link a part's or assembly's global variables to the shared equation file.
    SOLIDWORKS only updates globals that already exist in the document, so any that are
    missing are added first (with the file's expression). Save, and the document then
    takes its values from the file on every rebuild."""
    m = cast("IModelDoc2", model)
    eq = cast("IEquationMgr", m.GetEquationMgr())
    have = {eq.Equation(i).split("=", 1)[0].strip().strip('"') for i in range(eq.GetCount()) if eq.GlobalVariable(i)}
    gl = [i for i in range(eq.GetCount()) if eq.GlobalVariable(i)]
    at = (max(gl) + 1) if gl else 0
    for name, expr in read_global_file(path):
        if name not in have:
            if eq.Add2(at, f'"{name}" = {expr}', True) < 0: raise RuntimeError(f"could not add global {name}")
            at += 1
    eq.FilePath = path
    eq.LinkToFile = True
    eq.UpdateValuesFromExternalEquationFile()
    eq.EvaluateAll()
    return eq.LinkToFile
