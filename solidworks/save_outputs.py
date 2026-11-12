"""Save a MetalTop-style part as SLDPRT + STEP + flat-pattern DXF next to this script.

usage: python save_outputs.py NAME [SOURCE.SLDPRT]   (default source: the active document)
"""
import os, sys
from swlib import *
HERE = os.path.dirname(os.path.abspath(__file__))
name = sys.argv[1] if len(sys.argv) > 1 else "MetalTop"
a = app()
if len(sys.argv) > 2:
    res = a.OpenDoc6(sys.argv[2], C.swDocPART, C.swOpenDocOptions_Silent, "", 0, 0)
    m = cast("IModelDoc2", res[0] if isinstance(res, tuple) else res)
else:
    m = cast("IModelDoc2", a.ActiveDoc)
out = {k: os.path.join(HERE, name + k) for k in (".SLDPRT", ".step", "_flat.dxf")}
m.EditRebuild3()
print("sldprt", m.SaveAs3(out[".SLDPRT"], 0, C.swSaveAsOptions_Silent | C.swSaveAsOptions_Copy))
print("step", m.SaveAs3(out[".step"], 0, C.swSaveAsOptions_Silent | C.swSaveAsOptions_Copy))
print("dxf", cast("IPartDoc", m).ExportToDWG2(out["_flat.dxf"], m.GetPathName(), C.swExportToDWG_ExportSheetMetal, True, None, False, False, 1 | 4, None))
for p in out.values(): print(os.path.basename(p), os.path.getsize(p) if os.path.exists(p) else "MISSING")
