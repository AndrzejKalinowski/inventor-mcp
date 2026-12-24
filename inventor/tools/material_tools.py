"""Fiziksel malzeme araclari: malzeme listeleme ve parcaya malzeme atama."""

import pywintypes
from win32com.client import CastTo, dynamic

from inventor.connection import get_app
from inventor.helpers import get_document, get_part_component_def, inventor_tool


def _iter_materials(app, document=None):
    """(kaynak adi, MaterialAsset) ciftleri: once dokumandaki, sonra kutuphanelerdeki malzemeler."""
    if document is not None:
        assets = document.MaterialAssets
        for i in range(1, assets.Count + 1):
            yield "document", assets.Item(i)
    for i in range(1, app.AssetLibraries.Count + 1):
        lib = app.AssetLibraries.Item(i)
        try:
            assets = lib.MaterialAssets
            count = assets.Count
        except pywintypes.com_error:
            continue  # malzeme icermeyen/okunamayan kutuphane
        for j in range(1, count + 1):
            yield lib.DisplayName, assets.Item(j)


def _density(asset):
    """Malzemenin yogunlugu (kg/m^3); tanimli degilse None."""
    try:
        prop = CastTo(asset, "MaterialAsset").PhysicalPropertiesAsset.Item("structural_Density")
        return dynamic.Dispatch(prop._oleobj_).Value
    except (pywintypes.com_error, AttributeError):
        return None


def _find_material(app, document, name: str, library: str | None):
    """Malzemeyi TAM adla bulur. Yanlis malzeme sessizce yanlis kutle verecegi icin
    alt-dize eslesmesi atanmaz, sadece oneri olarak dondurulur."""
    wanted = name.lower()
    similar = []
    for source, asset in _iter_materials(app, None if library else document):
        if library and library.lower() not in source.lower():
            continue
        display = asset.DisplayName
        if display.lower() == wanted or asset.Name.lower() == wanted:
            return source, asset
        if wanted in display.lower() and display not in similar:
            similar.append(display)
    hint = f" Benzerleri: {', '.join(similar[:10])}." if similar else " 'inventor_list_materials' ile arayin."
    raise LookupError(f"'{name}' adli bir malzeme bulunamadi.{hint}")


def register(mcp):
    @mcp.tool()
    @inventor_tool
    async def inventor_list_materials(
        query: str | None = None, library: str | None = None, limit: int = 30
    ) -> list[dict]:
        """Malzeme kutuphanelerindeki fiziksel malzemeleri ve yogunluklarini (kg/m^3) listeler.

        query: isimde aranan alt-dize (orn. 'aluminum', 'steel').
        library: kutuphane adinda aranan alt-dize. limit: maksimum sonuc sayisi.
        """
        app = get_app()
        result = []
        for source, asset in _iter_materials(app):
            if library and library.lower() not in source.lower():
                continue
            if query and query.lower() not in asset.DisplayName.lower():
                continue
            if len(result) >= limit:
                break
            result.append({"library": source, "name": asset.DisplayName, "density_kg_m3": _density(asset)})
        return result

    @mcp.tool()
    @inventor_tool
    async def inventor_get_material(doc: str | None = None) -> dict:
        """Part dokumaninin atanmis malzemesini ve yogunlugunu (kg/m^3) dondurur."""
        app = get_app()
        document = get_document(app, doc)
        get_part_component_def(document)  # sadece part dokumanlari
        asset = CastTo(document, "PartDocument").ActiveMaterial
        return {"material": asset.DisplayName, "density_kg_m3": _density(asset)}

    @mcp.tool()
    @inventor_tool
    async def inventor_set_material(material_name: str, library: str | None = None, doc: str | None = None) -> dict:
        """Bir Part dokumanina fiziksel malzeme atar (yogunluk, dolayisiyla kutle/atalet degisir).
        Dokumani KAYDETMEZ.

        material_name: malzemenin TAM adi (`inventor_list_materials` ile aranabilir).
        Malzeme parca dosyasina aittir: parcayi kullanan tum montajlari etkiler. Montajdaki
        bir parca icin 'doc' olarak parcanin dosya adini/yolunu verin.
        mass_overridden=True ise kutle elle girilmistir ve malzemeyle degismez.
        """
        app = get_app()
        document = get_document(app, doc)
        comp_def = get_part_component_def(document)
        part = CastTo(document, "PartDocument")
        source, asset = _find_material(app, part, material_name, library)

        previous = part.ActiveMaterial.DisplayName
        mass_before = comp_def.MassProperties.Mass
        part.ActiveMaterial = asset
        document.Update()

        active = part.ActiveMaterial
        mp = comp_def.MassProperties
        return {
            "document": document.FullFileName or document.DisplayName,
            "previous_material": previous,
            "material": active.DisplayName,
            "source": source,
            "density_kg_m3": _density(active),
            "mass_before_kg": mass_before,
            "mass_after_kg": mp.Mass,
            "mass_overridden": bool(mp.MassOverridden),
        }
