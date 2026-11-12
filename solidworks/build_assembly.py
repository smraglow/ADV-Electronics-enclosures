"""Build the Type C enclosure assembly from the three master parts.

All three parts are modelled in one coordinate frame (X = length, Y = width, Z = up,
origin at the inside of MetalTop's top plate), so each is placed with an identity
transform and fixed: no mates needed. Then an interference check runs.

    python build_assembly.py [OUT.SLDASM]      (default TypeC_Enclosure.SLDASM)
"""
import os, sys
import pythoncom, win32com.client as wc
from swlib import *

PARTS = ["MetalTop.SLDPRT", "MetalBottom.SLDPRT", "PanelBack.SLDPRT"]
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "TypeC_Enclosure.SLDASM")

swApp = app()
for d in list(swApp.GetDocuments() or []):              # close an earlier copy of the output
    md = cast("IModelDoc2", d)
    if os.path.normcase(md.GetPathName()) == os.path.normcase(OUT): swApp.CloseDoc(md.GetTitle())

# the parts must be loaded for AddComponent5; refuse to work from unsaved edits
for p in PARTS:
    path = os.path.join(HERE, p)
    md = next((cast("IModelDoc2", d) for d in swApp.GetDocuments() or []
               if os.path.normcase(cast("IModelDoc2", d).GetPathName()) == os.path.normcase(path)), None)
    if md is None:
        r = swApp.OpenDoc6(path, C.swDocPART, C.swOpenDocOptions_Silent, "", 0, 0)
    elif md.GetSaveFlag():
        sys.exit(f"{p} has unsaved changes - save it first")

tmpl = swApp.GetUserPreferenceStringValue(C.swDefaultTemplateAssembly)
m = cast("IModelDoc2", swApp.NewDocument(tmpl, 0, 0, 0))
asm = cast("IAssemblyDoc", m)
mu = cast("IMathUtility", swApp.GetMathUtility())
identity = cast("IMathTransform", mu.CreateTransform(wc.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                                                 [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0])))
comps = []
for p in PARTS:
    c = cast("IComponent2", asm.AddComponent5(os.path.join(HERE, p), C.swAddComponentConfigOptions_CurrentSelectedConfig,
                                              "", False, "", 0, 0, 0))
    if c is None: sys.exit(f"could not add {p}")
    c.Transform2 = identity
    comps.append(c)
m.ClearSelection2(True)
for c in comps: c.Select4(True, None, False)
asm.FixComponent()
m.ClearSelection2(True)
m.ForceRebuild3(False)
m.ShowNamedView2("*Isometric", 7); m.ViewZoomtofit2()

for c in comps:
    t = cast("IMathTransform", c.Transform2).ArrayData
    print(f"{c.Name2:16s} fixed={c.IsFixed()}  translation={[round(v / MM, 3) for v in t[9:12]]}")

# interference check (touching faces are not counted)
idm = cast("IInterferenceDetectionMgr", asm.InterferenceDetectionManager)
idm.TreatCoincidenceAsInterference = False
idm.IncludeMultibodyPartInterferences = False
found = idm.GetInterferences() or []
print("interferences:", len(found))
for it in found:
    it = cast("IInterference", it)
    names = [cast("IComponent2", c).Name2 for c in it.Components]
    print(f"   {names}  volume {it.Volume / MM**3:.3f} mm^3")
idm.Done()

print("linked to TypeC_globals.txt:", link_global_file(m)); m.ForceRebuild3(False)
print("save", m.SaveAs3(OUT, 0, C.swSaveAsOptions_Silent), OUT)
