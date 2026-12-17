# PCGUtils demo-level setup

> Superseded 2026-12-04: the museum layout now comes from `MuseumLayout.xlsx` through `Tools/MuseumLayout/` (see its README); `scene_plan.json` below is history.

The example project at `B:\UnrealEngine5_Projects\_repos7\MonkeyGolf\PCGUtilsExampleProject\PCGUtilsExamples.uproject` is the base for this work. The active Mini Golf checkout remains the source of truth for plugin development.

Scope: set up the presentation levels and place numbered, titled demo actors using the existing migrated framework. The author will build the demonstrations. Do not create feature graphs, sample gameplay, or completed example geometry as part of this setup.

The project already targets UE 5.8. Its tracked assets include `L_Samples_Overview`, `BP_DemoRoom`, `BP_DemoDisplay`, path displays, text labels and `PA_Logo_3D`. Inspect these in Unreal and reuse the existing presentation before building alternatives. Preserve the existing levels and the current `.gitignore` edit.

`scene_plan.json` proposes four Core Utilities stations and five Dynamic Mesh stations. Final spacing and variable assignments depend on the existing Blueprints' properties and bounds; no dimensions or Blueprint variable names have been guessed.

Once the example project's MCP connection is available:

1. Confirm the connected editor and current level. Check for unsaved user work before switching levels.
2. Inspect the overview room and Blueprint defaults, display/title settings, bounds, logo and lighting.
3. Create the two presentation levels without overwriting existing maps. Reuse the established room/display pattern and leave demonstration content for the author.
4. Place and title the nine stations, keeping actor names and Outliner folders orderly. Add useful screenshot camera positions if supported by the framework.
5. Inspect a lit viewport for readable titles, spacing, framing and unwanted legacy PCGEx branding/content.
6. Save only the setup assets and reload to verify persistence. Report the level paths and remaining author tasks.

Completed 2026-11-18: both presentation levels were created using the existing museum framework and Procedural Architect logo. Four numbered Core Utilities displays and five Dynamic Mesh displays are saved in separate `Demos` Outliner folders, with the actor tag `PCGUtils.DemoPlaceholder`. Their PCG demo graphs remain unassigned. No actual feature demonstrations were implemented.

Both levels were saved and reloaded. All nine titles, empty graph assignments and display dimensions were read back. Lit viewport checks covered placement and title readability, including the long BakeMesh title. The original overview and shared framework Blueprints were not edited by this setup; pre-existing changes were preserved. EditorToolset and PCGToolset were enabled to make MCP editing available.

Stations use width 22, depth 14 and height 6. Positions are X = 2400 + 2600 * station index, Y = 1800, Z = 0, yaw -90, facing the aisle. Titles are centered with scale 150. Existing authoring bounds remain visible in the editor. No camera actors were added; `setup_results.json` records a useful front camera pose for each station and the verified actor paths.

Next author work: make the latest PCGUtils plugin available to this example project, create the demonstration graphs and feature actors in each station, then review the results and capture Fab screenshots. The initial local `Plugins/PCGUtils` folder contained build/cache folders but no descriptor/source. Core graphs should work without PCGEx; optional PCGEx examples can stay separate. Nothing was committed or published.
