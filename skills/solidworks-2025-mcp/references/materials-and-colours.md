# Materials and colours

## Materials
- `IPartDoc.SetMaterialPropertyName2(cfg, db, name)`, per configuration. `db` = full path of the .sldmat, or its name once its folder is in `swFileLocationsMaterialDatabases`.
- SolidWorks library: `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\lang\english\sldmaterials\solidworks materials.sldmat` (UTF-16 XML; names such as "6061-T6 (SS)", "7075-T6, Plate (SS)", "Alloy Steel", "POM Acetal Copolymer").
- Custom materials: write a UTF-16 .sldmat (classification > material > physicalproperties EX/NUXY/ALPX/DENS/KX/C/SIGXT, shaders pwshader2 path relative to data\graphics\Materials).
- Check the density with `mass(d)["density_kg_m3"]`. `CreateMassProperty()` reported 1.0.

## Colours
- Applying a material resets the part-level colour to the material colour.
- Part-level colour (`doc.MaterialPropertyValues`) is NOT display-state specific. Body colours are removed with `body.RemoveMaterialProperty(2, None)`; afterwards `MaterialPropertyValues2` returns the effective material colour, not None.
- Assembly component colour IS display-state specific: apply the assembly display state (`cfg.ApplyDisplayState(name)`), then set `comp.MaterialPropertyValues = VARIANT(VT_ARRAY|VT_R8, 9 values)`. It works on nested components from the top assembly. Remove it with `comp.RemoveMaterialProperty2(1, None)` in that display state.
- Dead ends: `ext.GetDisplayStateSetting()` throws ("server threw an exception") even on the active part; `comp.SetMaterialPropertyValues2(…, 3, [DS])` does nothing; `AddDisplayStateSpecificRenderMaterial` with color.p2m adds an entry but doesn't display.
- Check the result with `sw_screenshot`. To zoom first: `comp.Select4` + `ViewZoomToSelection`, in a short script of its own.
