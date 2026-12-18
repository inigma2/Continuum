# Changelog

## Planned: 1.1

Same rule as 1.0: a scar appears only when the save proves that crisis. A site is not invented.

- Gigastructural Engineering. Vanilla objects only until this. Gigastructures come after 1.0.
- The Reckoning (Shadows of the Shroud). Endgame crisis country `the_reckoning`. No scar today, and it does not count as "had a crisis."
- The Voidworm crisis (Grand Archive). Mid-game crisis country `voidworms_crisis`. No scar today.
- The Formless (Astral Planes). The country is noticed, so the intro can say a crisis happened. There is no site to find.
- The Aberrant and the Vehement. The check looks for `extradimensional` only, so `extradimensional_2` and `extradimensional_3` can be missed when the original Unbidden country is gone.
- An awakened Synthetic Queen. The check looks for `synth_queen` only, so `awakened_synth_queen` can be missed.

Not in 1.1: wars, live cosmic storms, federation laws, an age slider, a parser window, starting on your old home system, and a stargate to a foreign galaxy.

## 1.0.0 — 2026-12-17

Stellaris **4.6.*** (Corona Borealis). Continuum Present Galaxy, Continuum Aged Galaxy, and Continuum Merged Galaxies.

A Cosmogenesis Fallen Empire, and an awakened one, is restored as a Fallen Empire. Its ships use a vanilla Fallen set chosen from its ethics, including absolute ethics. Its ship graphics are a `fallen_empire_` set, so a player ship set does not blank the fleets.

Wars, live cosmic storms, and federation laws are not part of this release.

## 0.9.1 — 2026-12-17

A world hit by the devolving beam keeps its people. In Present they are a stone-age civilization of that species. In Aged and Merged they have reached the stars again as their own empire. Wars, live cosmic storms, and federation laws are not planned.

## 0.9.0 — 2026-12-03

Stellaris **4.6.*** (Corona Borealis). Continuum Present, Continuum Aged, and Continuum Merged.

### Continuum Merged
- A third galaxy size, about a million years on. The old map gets a stronger clockwise shear. Orbits advance.
- A second copy of the galaxy, rotated 55 degrees and slid 0.70 radii, so the two disks overlap by about two thirds. Both are then scaled to fit inside Stellaris's map circle (radius 450) so stars are not pushed onto the edge. The pair is capped at 1000 stars, the Huge limit. Extra black holes and empty wrecks are thinned, but a scatter of each stays so a crisis is still on the map. Lifeless rim stars are cut only when the old side would leave no room for the new galaxy. The new galaxy keeps the old hyperlane web. About three in ten of the new stars have a colony world, and you start on one of those. Old countries stay where a world is still livable.
- A black hole, or a system with nothing left to live on, keeps its graves and loses the country. Old wormhole pairs are not copied. Three short hyperlanes, or two if the rim is crowded, join the new disk to the old map.
- Common Ground and Hegemon become Prosperous Unification before vanilla tries to spawn partner empires on the static map.
- A habitat or ring section is a legal home planet when the spawn system has no ordinary world. Spawn systems with no start world are not offered.

### 4.6
- `supported_version` is `v4.6.*`.

### Not in 0.9.0
- Gigastructural Engineering, an in-game parser, an age slider.
- Starting on your old home system, devolved pops, Cosmogenesis Fallen Empires.


## 0.8.6 — 2026-10-06

Stellaris **4.5.*** (Cygnus). Continuum Present and Continuum Aged.

### Graves
- Visible catastrophe leftovers from the imported save become archaeological sites on **Present** and **Aged**: cracked / shattered / broken worlds, Global Pacifier bottles, tomb worlds, shroud and nanite scars (infested, machine, and suspicious black holes when those leftovers exist).
- Cap **18** sites, **5** per kind. One unique site type per planet (Stellaris allows only one instance of each type).
- Sites stay hidden until you survey the system or own it (`default_site_visible_trigger`). Fallen-space graves can show as Excavation File Locked until you have intel.
- Three-chapter digs. Present loc is after-action; Aged loc is campfire myth.
- No sidecar yet. Battlefields and neutron-sweep worlds with no class change stay silent until 0.8.7.

### Starts
- Crystal asteroid belts are no longer offered as empire homeworlds (vanilla has no asteroid origin; void dwellers use habitats).

### Not in 0.8.6
- History sidecar / battle / neutron / crisis husks (0.8.7 Ledger).
- Aged Fallen-as-precursor graves (0.8.8 Sleepers).
- Merged stars, age slider, in-game parser.

- Nomad arkship restore (you may found a nomad in the empire creator).

## 0.8.5 — 2026-09-26

Stellaris **4.5.*** (Cygnus). Continuum Present and Continuum Aged.

### 4.5 Cygnus
- `supported_version` is `v4.5.*`.
- Reads Cygnus country `ethos = { ethics = { "ethic_…" } }` (4.4 `ethic="…"` still works).
- `create_pop_group` pins ethos so 4.5 does not randomize colony ethics.
- Machine remnants emit `class = MACHINE` and `trait_machine_unit` (4.5 rejects `auth_machine_intelligence` on ROBOT).
- Skip organic robot-pop techs on machine countries (robotic/droid/synthetic workers, robomodding, subdermal stimulation).

### Continuum Aged — Fallen
- Largest living remnant becomes a real `fallen_empire`: 3–5 system Gaia core, FE civics/tech, citadel without a non-designable `NAME_FE_Starbase` on `create_starbase`.
- Optional second Fallen if there were many Pre defaults and the runner-up still holds over 10% of systems. Cap 4 new Fallens (Pre FEs extra).
- Hive/machine remnants use gestalt Fallen civics. Surplus systems go to a neighbor under the 20% cap or fallow.
- Fallow (24–34%) is applied **after** Fallen shrink so the band is not overshot.
- Living remnant flag indices match event targets. Extinct capitals are not tagged as owners.

### Unclaimed megastructures
- Aged empty space: ruin if vanilla has a ruined/destroyed type (relays, gateways, arc furnaces, catapults, rings). Skip if there is no ruined type (Dyson swarms, Grand Archives, empty habitat orbitals).
- L-gates stay live. Habitats with pops stay. Pre-FTLs do not keep industrial megas.

### Sealed clusters
- L-cluster, `chosen_system`, and Formless `azilash` stay off the galactic hyperlane net (vanilla: L-gates / strange wormhole only).
- Density stitching cannot leave orphan islands, and cannot bridge those sealed systems.
- Vanilla `ancrel.12050` will not spawn a second Chosen cluster if `chosen_system` or `lcluster1` already exists.
- Formless `azilash` is not a player start. English loc remains lowercase (`azilash`) as Paradox wrote it.

### Primitives
- Leftover Pre-FTLs that reach FTL get successor names (Directorate, Senate, Autocracy, Hive nouns), not “Civilization”. Remaining primitives keep their Pre names. New pre-FTLs still use vanilla `name = random`.

### Not in 0.8.5
- Graves / archaeology (0.8.6).
- Merged stars, age slider, in-game parser.

- Nomad arkship restore (you may found a nomad in the empire creator).
