"""Source-traced Sellmeier data; no implicit concentration interpolation.

The legacy pure-silica/air/constant paths are numerically unchanged.
Doped glass needs a named measured dataset or explicit composition-specific
user coefficients. Pure GeO2 is not substituted for Ge-doped silica.
"""
import math
import json
from pathlib import Path
MALITSON = "https://doi.org/10.1364/JOSA.55.001205"
B=(.6961663,.4079426,.8974794)
C=(.0684043**2,.1162414**2,9.896161**2)
DOPED_MODELS=("ge_doped_sellmeier","f_doped_sellmeier")

def coefficient_catalog():
    return json.loads((Path(__file__).with_name("sellmeier_sources.json")).read_text(encoding="utf-8"))

def _finite(value,label):
    if isinstance(value,bool) or not isinstance(value,(int,float)) or not math.isfinite(value):
        raise ValueError(label+": finite number required")
    return float(value)

def doped_spec(material):
    """Return a validated copy of the selected dataset. No arbitrary mix/extrapolation."""
    model=material.get("model")
    if model not in DOPED_MODELS:raise ValueError("not a doped Sellmeier material")
    if "dataset" in material and "sellmeier" in material:raise ValueError("choose dataset OR sellmeier")
    if "dataset" in material:
        key=material["dataset"]
        if not isinstance(key,str):raise ValueError("dataset identifier must be a string")
        spec=coefficient_catalog()["datasets"].get(key)
        if spec is None or spec["model"]!=model:raise ValueError("unknown or incompatible material dataset")
        if any(k in material for k in ("concentration","concentration_unit","mixing_model")):
            raise ValueError("named dataset fixes its composition; concentration conversion/interpolation is unsupported")
        return spec
    spec=material.get("sellmeier")
    if spec is None:raise NotImplementedError("TODO: provide a measured dataset or sourced composition-specific Ge/F Sellmeier coefficients")
    if not isinstance(spec,dict):raise ValueError("sellmeier must be an object")
    required={"B","resonance_um","wavelength_range_nm","source_url","composition","verification_status"}
    if set(spec)!=required:raise ValueError("sellmeier requires exactly "+", ".join(sorted(required)))
    if spec["verification_status"]!="user_supplied_unverified":raise ValueError("user-supplied coefficients cannot claim built-in verification")
    for key in ("B","resonance_um"):
        if not isinstance(spec[key],list) or len(spec[key])!=3:raise ValueError(key+" requires three coefficients")
        for v in spec[key]:_finite(v,key)
    if any(v<=0 for v in spec["resonance_um"]):raise ValueError("positive resonance wavelengths required")
    interval=spec["wavelength_range_nm"]
    if not isinstance(interval,list) or len(interval)!=2:raise ValueError("two wavelength bounds required")
    lo,hi=(_finite(v,"wavelength bound") for v in interval)
    if not 250<=lo<hi<=3500:raise ValueError("wavelength interval must lie in 250–3500 nm")
    source=spec["source_url"]
    if not isinstance(source,str) or not source.startswith(("https://","http://")) or len(source)>2000:
        raise ValueError("source_url must be an explicit HTTP(S) source")
    comp=spec["composition"]
    if not isinstance(comp,dict) or set(comp)!={"dopant","value","unit"}:raise ValueError("composition requires dopant/value/unit")
    if comp["dopant"]!=("GeO2" if model==DOPED_MODELS[0] else "F"):raise ValueError("dopant and model disagree")
    if not 0<_finite(comp["value"],"concentration")<100 or comp["unit"] not in ("mol%","wt%"):
        raise ValueError("composition must specify a positive concentration below 100 and mol% or wt%")
    return dict(spec,model=model,coefficient_status="USER_SUPPLIED_UNVERIFIED")

def validate_material(material,nm):
    if material.get("model") in DOPED_MODELS:doped_spec(material)
    index(material,nm)
    return material

def silica_index(nm):
    w=nm*1e-3
    if not .21<w<3.7: raise ValueError("silica Sellmeier outside 0.21-3.7 um")
    return math.sqrt(1+sum(b*w*w/(w*w-c) for b,c in zip(B,C)))
def index(material,nm):
    model=material["model"]
    if model=="pure_silica": n=silica_index(nm)
    elif model=="air": n=1.00027
    elif model=="constant": n=float(material["n"])
    elif model in DOPED_MODELS:
        spec=doped_spec(material);wl=_finite(nm,"wavelength_nm")
        if not spec["wavelength_range_nm"][0]<=wl<=spec["wavelength_range_nm"][1]:raise ValueError("outside doped Sellmeier wavelength range; extrapolation disabled")
        w2=(wl*1e-3)**2
        denominators=[w2-r*r for r in spec["resonance_um"]]
        if any(abs(v)<1e-14 for v in denominators):raise ValueError("Sellmeier resonance/pole")
        eps=1+sum(b*w2/den for b,den in zip(spec["B"],denominators))
        if not math.isfinite(eps) or eps<=0:raise ValueError("nonpositive/nonfinite Sellmeier permittivity")
        n=math.sqrt(eps)
    else: raise ValueError("unknown material model")
    # The existing complex-index convention and kappa path are preserved.
    return complex(n,float(material.get("kappa",0)))
def provenance(material):
    if material["model"] in DOPED_MODELS:
        spec=doped_spec(material)
        return json.dumps({"source_url":spec["source_url"],"coefficient_status":spec["coefficient_status"],
            "composition":spec["composition"],"formula":"n^2=1+sum(B_i*lambda_um^2/(lambda_um^2-resonance_um_i^2))",
            "B":spec["B"],"resonance_um":spec["resonance_um"],"wavelength_range_nm":spec["wavelength_range_nm"],
            "table_I_check":spec.get("table_I_check"),
            "note":spec.get("note","User supplied; composition-specific fit not independently verified")},sort_keys=True,ensure_ascii=False)
    return MALITSON if material["model"]=="pure_silica" else ("Assumed constant air n=1.00027, ambient conditions unspecified" if material["model"]=="air" else material.get("source_url","User-defined constant index, not a dispersion fit"))

