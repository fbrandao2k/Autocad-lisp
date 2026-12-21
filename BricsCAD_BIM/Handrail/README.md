# GuardaCorpo_Single (3D Handrail Routine)

Draws 3D handrail posts and top rails segment by segment in **BricsCAD BIM**, built to speed up modeling industrial handrails over laser-scanned point clouds.

- **Command:** `GUARDACORPO_SINGLE`
- **Author:** Felipe Brandão
- **Requirements:** BricsCAD BIM (uses `_bimlinearsolid`)
- **Units:** Meters (`r = 0.024 m` radius / 48 mm tube diameter, `h = 0.90 m` post height — edit `r` and `h` near the top of [guardaCorpo_Single.lsp](guardaCorpo_Single.lsp) to adjust)

## How to Use

1. Load [guardaCorpo_Single.lsp](guardaCorpo_Single.lsp) with `APPLOAD` (or drag and drop it into BricsCAD).
2. Run `GUARDACORPO_SINGLE`.
3. Choose whether to start in orthogonal mode (`Ortogonal Apenas? [Yes/No] <Yes>`).
4. Pick the base point of the first post, then keep picking consecutive post base points:
   - Each picked point places a vertical `cylinder` post and connects the top of the previous post to the top of the new post with a circular `_bimlinearsolid` rail.
   - Because each point keeps its picked Z elevation, it works for both flat walkways and sloped stair runs.
5. Press **Enter** (or type `Mudar`) at any point prompt to toggle between modes on the fly:
   - **Orthogonal (`Yes`):** temporarily turns on `ORTHOMODE`, disables `UCSDETECT` (`-1`), and sets `OSMODE = 16393` during the pick so the next post stays aligned without snapping onto tilted surfaces, then restores your previous settings.
   - **Free (`No`):** lets you pick freely in 3D (useful for stairs and angled runs) and asks `Deseja alinhar coordenada com [X/Y/Z/Nada] <Nada>`:
     - `X` — keeps Y from the previous post (aligns the segment along X)
     - `Y` — keeps X from the previous post (aligns the segment along Y)
     - `Z` — keeps Z from the previous post (keeps the rail horizontal)
     - `Nada` (or Enter) — uses the picked 3D point as-is
6. Press **Esc** when done. The error handler restores `UcsDetect`, `OrthoMode`, and `OSMODE`.

## Project Showcase (Scan-to-BIM)

I wrote this routine from scratch to model the yellow handrails across multi-level stairs, catwalks, pipe bridges, and tank platforms in an industrial **Sugar & Ethanol plant** Scan-to-BIM project.

- **Interactive 3D model:** [Usina de etanol e açucar / Sugar & Ethanol on Sketchfab](https://sketchfab.com/3d-models/usina-de-etanol-e-acucar-sugar-ethanol-aba650ccb5f24522b7acfa0456025870)

### Multi-level stairs, walkways, and tank platforms (BIM)

![Overview of yellow handrails across stairs, walkways, and tanks](images/handrails_overview.jpg)

![Closer view of catwalks, stair flights, and pipe bridge handrails](images/handrails_catwalks.jpg)

### BIM model vs. laser-scanned point cloud overlay

![Close-up of modeled handrail posts and circular top rails](images/handrails_bim.jpg)

![Same view overlaid on the laser-scanned point cloud](images/handrails_bim_pointcloud.jpg)

## Notes & Limitations

- Draws vertical posts and the top rail only; mid-rails and toe-boards/kickplates are modeled separately when required.
- Relies on BricsCAD BIM's `_bimlinearsolid` command, so it is not directly compatible with vanilla AutoCAD without replacing that call (for example, with `SWEEP` along a 3D line).
- Command-line prompts are in Portuguese.
