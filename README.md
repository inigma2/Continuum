# Continuum

A Stellaris galaxy converter — one galaxy to rule them all.

Turn a finished (or mid-game) save into a playable **static galaxy** for a new game. The Python parser reads your `.sav` and writes the imported galaxy into the Continuum mod folder.

- **Current:** 0.9.1 for Stellaris **4.6.*** (Corona Borealis) — **Continuum Present Galaxy**, **Continuum Aged Galaxy**, and **Continuum Merged Galaxies**
- Workshop: https://steamcommunity.com/sharedfiles/filedetails/?id=3554276594
- Roadmap: https://steamcommunity.com/workshop/filedetails/discussion/3554276594/596284386694022138/

## 0.9.0

Stellaris **4.6.*** (Corona Borealis). One parse, three Galaxy Sizes. Date stays 2200. You are a new empire.

**Continuum Merged** is the old galaxy about a million years on, with a stronger clockwise shear, plus a second copy of that galaxy rotated and slid about two thirds of the way on top of it. You start in the new galaxy. Old countries remain where a world is still livable. A black hole, or a system with nothing left to live on, keeps its graves and loses the country.

## 0.8.9

Stellaris **4.5.*** (Cygnus). One parse, two Galaxy Sizes. Date stays 2200. You are a new empire.

**Aged advanced remnants:** one or two living Pre empires keep a normal realm and receive the four vanilla advanced-start technologies plus the matching stockpile.

**Sleepers:** one or two Pre Fallen cores are not restored as countries. Their capital carries a precursor dig. The first chain can grant one relic if Ancient Relics is enabled.

**Crisis finds:** an anomaly or a dig appears only when the save proves that crisis.

**Battle ledger:** large battles are recorded in the save. Present and Aged place a graveyard anomaly on the star. Finishing it leaves a derelict wreck. A short project grants one salvage hull.

**Your old empire:** if the Aged weed removes a human empire, its capital keeps a Last Transponder dig. If a new pre-FTL settled that world, the find is an anomaly on the star instead.

**Map:** clockwise drift is smaller (inner about 30 to 40 degrees, mid 10 to 15, outer 0 to 5). Astral scars are not homeworlds. Sealed-cluster empires such as The Chosen are not restored as normal empires. Successor states do not all share one government noun.

## 0.8.7

Battle ledger lives in the save. The galaxy keeps its five largest battles, and each empire keeps its own largest. Graveyard anomalies use those records. No sidecar file.

## 0.8.6

Stellaris **4.5.*** (Cygnus). One parse, two Galaxy Sizes. Date stays 2200. You are a new empire.

**Graves:** cracked worlds, shielded bottles, tomb grids, shroud and nanite leftovers from the imported save become archaeological sites on Present and Aged. Up to 18 sites, unique per world, hidden until you survey or own the system. Three-chapter digs; Aged prose is myth, Present is after-action. Crystal asteroid belts are no longer player homeworlds.

Merged stars, a history sidecar, and Fallen-as-precursor graves are **not** in 0.8.6 (ledger 0.8.7, sleepers 0.8.8).

## 0.8.5

Stellaris **4.5.*** (Cygnus). One parse, two Galaxy Sizes. Date stays 2200. You are a new polity.

**Aged Fallen:** the largest living remnant becomes a real Fallen Empire (tiny 3–5 system Gaia core, FE civics/tech/citadel). A second Fallen only if there were many Pre empires and the runner-up is still huge. Surplus land is fallow or absorbed by neighbors. Unclaimed megastructures in empty space ruin or vanish (nobody is maintaining them). L-gates stay. Sealed clusters (L-cluster, The Chosen, Formless **azilash**) stay off the hyperlane grid. Vanilla does not spawn a second Chosen cluster if yours is already there.

**4.5:** country ethics and pop-group ethos restore correctly. Machine remnants use the MACHINE archetype. Clockwise differential drift and keep/preserve/extinct weeding are unchanged from 0.8.4. Leftover primitives that reach FTL get successor names (Directorate, Senate, …), not “Civilization”.

Archaeology / graves landed in 0.8.6. Merged stars and an age slider are still later.

## 0.8.4

Aged weeding: keep / preserve / extinct by ranked thirds (50/50 pops:systems). Fallow **24–34%**. No country over **20%** of the galaxy. Large cores over **10%** get 1–5 fringe breakaways (system names, inverted ethics). Civil wars split some keep empires. Clockwise drift. Hyperlanes at Pre density (old short links kept). Unclaimed hyper relays spawn ruined. Pre primitives FTL by **age** (stone stays more often; early space usually flies); leftover pre-FTLs remain; **new** pre-FTLs appear on fallow habitables.

## 0.8.3

One parse emits **two** galaxy sizes. Date stays **2200**. You are always a **new polity**.

**Continuum Present** — the imported sky a few years on. Pre empires still hold their space.

**Continuum Aged** — the same sky thousands of years later. Inner systems have rotated far, outer ones little. Hyperlanes are a new local net (vanilla-like neighbors, no crossings, similar density). Empires split on that graph: the capital-linked remnant keeps the old name; disconnected habitable blobs become new default empires; empty cutoffs are fallow. Most Pre primitives reach FTL. Habitat-only cutoffs are void dwellers or fallow. Fallen space stays Fallen only on the capital net.

Copy-match in Present is still **Old {name}**.

## How to use

1. Install Python 3 and Stellaris 4.6.x (Corona Borealis). The game cannot load an older save in-game; re-save in 4.6 first.
2. Open the old save in current Stellaris and save a **local** copy (not cloud).
3. Enable Continuum. Put this `continuum/` folder in your Stellaris `mod` directory (Workshop subscribers already have it).
4. From that folder: `python continuum_parser.py`
5. Pick the save. Wait for it to finish.
6. New Game → pick an empire → **Galaxy Size: Continuum Present** or **Continuum Aged** (any galaxy shape).
7. Turn extra wormholes / gateways / hyperlanes **off** if you want a near-exact import. Console `play 0` then `observe` to inspect before a real run.

`supported_version` is `v4.6.*`. Values like `v4.*` are rejected by Stellaris and can hide the mod.

## Repo vs play folder

This git repo is **source** (parser, descriptor, localisation, thumbnail). It does **not** contain a parsed galaxy.

Stellaris loads the **runtime** copy, usually:

`Documents/Paradox Interactive/Stellaris/mod/continuum`

Copy the Python modules (`continuum_parser.py`, `continuum_empires.py`, `continuum_aged.py`, `continuum_cp.py`, `continuum_fauna.py`, `continuum_player.py`, `continuum_graves.py`), `descriptor.mod`, `thumbnail.png`, and `localisation/` into that folder (or run the parser from a copy of this `continuum/` directory placed there). The parser **writes generated files next to itself** — map, initializers, events — from the save you pick. Do not commit those generated files (`map/`, `common/`, `events/`). Do not ship `continuum_verify.py` (dev inventory only).

## Continuum Present (0.7.5)

New Game on **Continuum Present** is a **2200** start in the imported galaxy. You are always a **new polity**. The old save’s empires come back as living NPCs.

Restores, as far as Stellaris scripts allow:

- Systems, hyperlanes, stars, planets, moons, asteroids, belts, nebulas
- Megastructures, natural wormholes, shroud tunnels, L-Cluster, L-gates
- Planet deposits and permanent planet/system modifiers
- Enclaves and leviathans (Artisan Troupe, Curator Order, traders, Salvagers, Ether Drake, Infinity Machine)
- Ambient fauna (crystals, mining drones, amoebas, tiyanki, void clouds)
- Pre default empires, Fallen Empires, marauders, and primitives — starbases, colonies, layouts, pops, fleets, armies/transports, leaders

If L-gates were already open in the save, they start open. The Shroudwalker Coven is recreated at the save’s nexus (Pre name kept). Shroud Beacon starbases are **not** copied; build a beacon to use a copied shroud tunnel.

You pick a new empire in the creator. Continuum does **not** play you as the old save’s player. If your new empire matches a Pre empire (species class, authority, civics, ethics, non-default origin), that Pre empire is restored as **Old {name}** with reversed flag colors and **O.** leaders.

Intro title is **Continuum Present**. First line: **Welcome to your galaxy...continued!**

## 0.7.0

New-polity start. Pre default empires, Fallen Empires, and marauders return as living NPCs with starbases and colonies. Spawn weight prefers unowned or border systems near a matching Pre species class. Cores are not valid starts.

## 0.6.0

Unique NPCs and ambient fauna from the save (vanilla unique system inits do not run on a static map): Artisan Troupe, Curator Order, trader enclaves, Salvagers, Ether Drake, Infinity Machine, crystals, mining drones, amoebas, tiyanki, void clouds.

## 0.5.0

Planet **deposits** and permanent **planet/system modifiers** from the save.

## 0.4.0

Natural wormhole pairs, L-gates / L-cluster, Shroudwalker Coven at the save’s nexus, shroud-tunnel holes. Shroud Beacon starbases are not copied.

Stellaris 4.4.6 script reference: [OldEnt triggers / modifiers / effects](https://github.com/OldEnt/stellaris-triggers-modifiers-effects-list/tree/master).

## License

GNU Affero General Public License v3.0 — see [LICENSE](LICENSE).

© 2026 ITC Gamers
