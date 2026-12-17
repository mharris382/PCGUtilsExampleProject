# Included precompiled PCGUtils

This is a Blueprint-only UE 5.8 example project. Open PCGUtilsExamples.uproject; no C++ project conversion or
plugin compilation is required to open it. The included plugin was built for Win64 with UE 5.8.4, engine build ID
55116800.

The plugin includes editor binaries, Development and Shipping precompiled game artifacts, content, shaders,
resources, configuration redirects and its MIT license. There are no C++ implementation files. Source contains
only Unreal module recipes (.Build.cs), each configured to use precompiled code; these do not make this a C++
project. Keep the plugin's Intermediate directory: it contains required precompiled game artifacts. The project's
own generated Intermediate directory remains disposable and ignored by Git.

Chaos Cache, Material Cache and Simulation modules are excluded. Textures and Texture Shaders are retained.
The source repository preserves the removed modules on 5.8-Experimental. PCGEx remains an existing requirement
of this example project; MCP authoring-tool plugins are optional when unavailable.

Validation: UAT BuildPlugin passed for editor, Development and Shipping; 29 selected editor regression
tests passed. The actual project loaded the plugin and both Core Utilities and DynMesh demo levels with
ChaosCaching explicitly disabled. This is plugin compilation/startup validation, not a full standalone-game cook
or a visual review of finished demos. No sample assets were resaved by verification.

The legacy onboarding PlayerCharacter still references five missing input mappings (Turn, LookUp, MoveForward,
MoveRight, LeftClick). Resolve these before shipping a playable museum. Two existing Python naming warnings
also remain. The package opens with zero errors.

Package Verification.json records this snapshot. Binaries and required plugin precompiled metadata are
intentionally included by this repository's .gitignore exceptions.

## Coordinate-space update — November 21

The installed plugin includes **DynMesh | Debug** and **DynMesh | Spawn**, which handle PCGUtils full
actor-local geometry, including actor rotation and scale. Use these endpoints for the museum's DynMesh
graphs. Unreal's standard DynMesh Debug/Spawn endpoints use a translation-only frame. Explicit world-space
input can disable Input Is Actor Local. To Points now defaults to automatic world-space output.

The update passed 33 targeted tests and Win64 editor, Development and Shipping plugin builds. A read-only
startup check loaded the new classes in this Blueprint-only project. The saved sample graphs have not been
rewired or visually verified; the wider coordinate audit remains release gate D52. Native files are backed up
outside this repository. See `Coordinate Spaces Update.json` and `Coordinate Spaces Verification.json`.
