"""iProperty ve kutle ozellikleri araclari."""

import datetime
import math

import pywintypes

from inventor.connection import get_app
from inventor.helpers import get_assembly_component_def, get_document, get_model_component_def, inventor_tool
from inventor.tools.assembly_tools import resolve_occurrence_path
from inventor.units import cm2_to_mm2, cm3_to_mm3, cm_to_mm


def _json_safe(value):
    if isinstance(value, datetime.datetime):
        return value.isoformat()
    return value


USER_DEFINED_PROPSET_ID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"  # "Inventor User Defined Properties"


def _resolve_property_set(doc, propset: str):
    propset_lower = propset.lower()
    for ps in doc.PropertySets:
        if ps.Name.lower() == propset_lower or ps.DisplayName.lower() == propset_lower:
            return ps
    raise LookupError(f"'{propset}' adli bir property set bulunamadi.")


def _mass_summary(mp) -> dict:
    # Sonuclari dokumanda onbellege almak dokumani 'dirty' yapar; okuma bunu yapmamali.
    mp.CacheResultsOnCompute = False
    com = mp.CenterOfMass
    i1, i2, i3 = mp.PrincipalMomentsOfInertia()
    kx, ky, kz = mp.RadiusOfGyration()
    ixx, iyy, izz, ixy, iyz, ixz = mp.XYZMomentsOfInertia()
    return {
        "mass_kg": mp.Mass,
        "mass_overridden": bool(mp.MassOverridden),
        "volume_mm3": cm3_to_mm3(mp.Volume),
        "volume_overridden": bool(mp.VolumeOverridden),
        "area_mm2": cm2_to_mm2(mp.Area),
        "center_of_mass_mm": [cm_to_mm(com.X), cm_to_mm(com.Y), cm_to_mm(com.Z)],
        "principal_moments_of_inertia_kg_mm2": [cm2_to_mm2(i1), cm2_to_mm2(i2), cm2_to_mm2(i3)],
        "radius_of_gyration_mm": [cm_to_mm(kx), cm_to_mm(ky), cm_to_mm(kz)],
        "xyz_moments_of_inertia_kg_mm2": {
            "ixx": cm2_to_mm2(ixx),
            "iyy": cm2_to_mm2(iyy),
            "izz": cm2_to_mm2(izz),
            "ixy": cm2_to_mm2(ixy),
            "iyz": cm2_to_mm2(iyz),
            "ixz": cm2_to_mm2(ixz),
        },
    }


def register(mcp):
    @mcp.tool()
    @inventor_tool
    async def inventor_get_iproperties(doc: str | None = None) -> dict:
        """Dokumanin tum iProperty setlerini (Summary/Document Summary/Design Tracking/
        User Defined) ve icindeki ozellik degerlerini dondurur."""
        app = get_app()
        document = get_document(app, doc)

        result = {}
        for ps in document.PropertySets:
            props = {}
            for prop in ps:
                try:
                    props[prop.Name] = _json_safe(prop.Value)
                except pywintypes.com_error:
                    continue
            result[ps.DisplayName] = props
        return result

    @mcp.tool()
    @inventor_tool
    async def inventor_set_iproperty(
        propset: str, name: str, value: str | float | int, doc: str | None = None
    ) -> dict:
        """Bir iProperty degerini ayarlar.

        propset: 'Summary Information', 'Document Summary Information',
        'Design Tracking Properties' veya 'User Defined Properties' (DisplayName veya
        internal Name kabul edilir). 'User Defined Properties' icinde olmayan bir ad
        verilirse yeni ozel ozellik olusturulur (sonucta created=True).
        """
        app = get_app()
        document = get_document(app, doc)
        ps = _resolve_property_set(document, propset)
        created = False
        try:
            prop = ps.Item(name)
            prop.Value = value
        except pywintypes.com_error:
            # Ozel (User Defined) ozellikler ilk kez ayarlandiginda olusturulur - UI'daki
            # iProperties > Custom ile ayni davranis. Yerlesik setlere yeni ozellik eklenemez.
            if ps.InternalName != USER_DEFINED_PROPSET_ID:
                raise LookupError(f"'{name}' adli ozellik '{ps.DisplayName}' icinde bulunamadi.") from None
            prop = ps.Add(value, name)
            created = True
        return {"propset": ps.DisplayName, "name": prop.Name, "value": _json_safe(prop.Value), "created": created}

    @mcp.tool()
    @inventor_tool
    async def inventor_get_mass_properties(occurrence: str | None = None, doc: str | None = None) -> dict:
        """Part veya Assembly'nin kutle, hacim, yuzey alani, agirlik merkezi ve atalet
        ozelliklerini dondurur (kg, mm, mm^2, mm^3, kg*mm^2). Atalet degerleri agirlik
        merkezine goredir (orijine gore degil).

        occurrence: sadece Assembly'de; verilirse tek bir bilesenin degerleri montaj
        koordinatlarinda doner ('/' ile ic ice yol olabilir, orn. 'alt_montaj_1/parca_2').
        mass_overridden/volume_overridden: deger elle girilmis (hesaplanmamis) ise True.
        """
        app = get_app()
        document = get_document(app, doc)
        if occurrence is None:
            return _mass_summary(get_model_component_def(document).MassProperties)
        occ = resolve_occurrence_path(get_assembly_component_def(document), occurrence)
        return {"occurrence": occurrence, **_mass_summary(occ.MassProperties)}

    @mcp.tool()
    @inventor_tool
    async def inventor_set_mass_override(
        mass_kg: float | None = None,
        volume_mm3: float | None = None,
        clear: bool = False,
        doc: str | None = None,
    ) -> dict:
        """Part veya Assembly dokumaninin kutlesini ve/veya hacmini elle girilen degerle ezer
        (iProperties > Physical ile ayni). Dokumani KAYDETMEZ.

        clear=True: her iki ezmeyi kaldirir, Inventor degerleri yeniden hesaplar.
        Deger dosyaya aittir: dosyayi kullanan tum montajlari etkiler.
        Agirlik merkezi ve atalet Inventor API'sinde salt okunurdur, dogrudan ezilemez:
        kutle ezilince atalet ayni oranda olceklenir, agirlik merkezi degismez.
        """
        if clear == (mass_kg is not None or volume_mm3 is not None):
            raise LookupError("Ya clear=True ya da mass_kg/volume_mm3 verilmeli.")
        for label, value in (("mass_kg", mass_kg), ("volume_mm3", volume_mm3)):
            if value is not None and not (math.isfinite(value) and value > 0):
                raise LookupError(f"{label} pozitif bir sayi olmali.")
        app = get_app()
        document = get_document(app, doc)
        comp_def = get_model_component_def(document)
        before = _mass_summary(comp_def.MassProperties)
        mp = comp_def.MassProperties
        if clear:
            mp.MassOverridden = False
            mp.VolumeOverridden = False
        if mass_kg is not None:
            mp.Mass = mass_kg
        if volume_mm3 is not None:
            mp.Volume = volume_mm3 / 1000.0  # mm^3 -> cm^3
        document.Update()
        return {
            "document": document.FullFileName or document.DisplayName,
            "before": before,
            "after": _mass_summary(comp_def.MassProperties),
        }
