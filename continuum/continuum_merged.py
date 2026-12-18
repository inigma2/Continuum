"""Continuum Merged: the Aged map, plus a rotated copy slid most of the way over it.

The copy is empty. The player starts there. Both disks are the same shape and
size and overlap by about two thirds. Old countries stay on habitable Aged
systems. A black hole or a system with no living world loses its country flags.
Graves on those worlds stay.
"""
import math
import random

import continuum_aged
import continuum_empires as ce

MERGED_YEARS = 1000000
# Center-to-center distance, in old-galaxy radii. 0.70 overlaps most of both disks.
MERGE_SEPARATION = 0.70
MERGE_ROTATION_DEG = 55.0
HABITABLE_FRACTION = 0.30
# Stellaris clamps anything past ~460. Stay inside that circle.
MAP_RADIUS = 445.0
# Huge is 1000 stars. A merge chain has to stay at or under that.
MAX_STARS = 1000
# A crisis that black-holes the map still leaves a scatter of those stars.
KEEP_BLACK_HOLES = 16
KEEP_WRECKS = 8
# The new galaxy stays large enough to see even when the old side is crowded.
MIN_INTRUDER = 250

_OWNER_PREFIXES = (
    "continuum_emp_",
    "continuum_fe_",
    "continuum_prim_",
    "continuum_spl_",
    "continuum_newprim_",
    "continuum_agefe_",
    "continuum_mar_",
)

_STAR_NAMES = (
    "Kelth", "Oru", "Senn", "Vallin", "Pira", "Dovet", "Harn", "Lisse",
    "Quen", "Brask", "Yetta", "Corm", "Ilan", "Tav", "Nerris", "Ost",
    "Wemb", "Calder", "Fenn", "Rook", "Sable", "Mirn", "Pell", "Jast",
    "Oreth", "Vinn", "Halc", "Tessa", "Bram", "Quill", "Ander", "Solm",
    "Kest", "Riven", "Pask", "Ulme", "Dorr", "Cind", "Yarrow", "Bex",
)

_STAR_CLASSES = ("sc_g", "sc_k", "sc_f", "sc_m", "sc_a")
_STAR_PLANETS = {
    "sc_g": "pc_g_star",
    "sc_k": "pc_k_star",
    "sc_f": "pc_f_star",
    "sc_m": "pc_m_star",
    "sc_a": "pc_a_star",
}
_HABITABLE = (
    "pc_continental", "pc_ocean", "pc_tropical", "pc_arid", "pc_tundra",
    "pc_desert", "pc_alpine", "pc_savannah", "pc_arctic",
)
_BARREN = ("pc_barren", "pc_barren_cold", "pc_frozen", "pc_molten", "pc_toxic")


def merged_spin_degrees(frac):
    """Clockwise shear, wider than Aged. Inner 110° to 80°, mid 40° to 25°, outer 12° to 4°."""
    f = min(max(frac, 0.0), 1.0)
    if f < continuum_aged.INNER_FRAC:
        t = f / continuum_aged.INNER_FRAC
        return 110.0 + (80.0 - 110.0) * t
    if f < continuum_aged.OUTER_FRAC:
        span = continuum_aged.OUTER_FRAC - continuum_aged.INNER_FRAC
        t = (f - continuum_aged.INNER_FRAC) / span if span else 1.0
        return 40.0 + (25.0 - 40.0) * t
    span = 1.0 - continuum_aged.OUTER_FRAC
    t = (f - continuum_aged.OUTER_FRAC) / span if span else 1.0
    return 12.0 + (4.0 - 12.0) * t


def _spin_point(x, y, cx, cy, rmax):
    dx, dy = x - cx, y - cy
    r = math.hypot(dx, dy)
    frac = (r / rmax) if rmax else 0.0
    dtheta = -math.radians(merged_spin_degrees(frac))
    c, s = math.cos(dtheta), math.sin(dtheta)
    return cx + dx * c - dy * s, cy + dx * s + dy * c


def _centroid(galaxy):
    xs = [float(s.get("x") or 0) for s in galaxy]
    ys = [float(s.get("y") or 0) for s in galaxy]
    if not xs:
        return 0.0, 0.0, 1.0
    cx, cy = sum(xs) / len(xs), sum(ys) / len(ys)
    rmax = max(math.hypot(x - cx, y - cy) for x, y in zip(xs, ys)) or 1.0
    return cx, cy, rmax


def _extra_drift(galaxy, nebulas):
    cx, cy, rmax = _centroid(galaxy)
    for s in galaxy:
        nx, ny = _spin_point(float(s.get("x") or 0), float(s.get("y") or 0), cx, cy, rmax)
        s["x"] = round(nx, 3)
        s["y"] = round(ny, 3)
    for n in nebulas or []:
        nx, ny = _spin_point(float(n.get("x") or 0), float(n.get("y") or 0), cx, cy, rmax)
        n["x"] = round(nx, 3)
        n["y"] = round(ny, 3)
    return cx, cy, rmax


def _has_living_world(sys):
    cls = str(sys.get("system_star_class") or sys.get("star_class") or "").lower()
    if "black_hole" in cls:
        return False
    root = sys.get("hierarchy_root") or {}
    q = list(root.get("children") or [])
    while q:
        body = q.pop()
        if not body:
            continue
        pc = body.get("planet_class") or body.get("class") or ""
        if ce.is_habitable_class(pc):
            return True
        if "habitat" in str(pc) or "ringworld_habitable" in str(pc):
            return True
        q.extend(body.get("children") or [])
    return False


def _next_ids(galaxy):
    best = 0
    for s in galaxy:
        try:
            best = max(best, int(s.get("id")))
        except (TypeError, ValueError):
            continue
    return best + 1


def _body(pid, name, planet_class, size, x, y, parent):
    body = {
        "id": str(pid),
        "name": name,
        "planet_class": planet_class,
        "planet_size": size,
        "abs_x": float(x),
        "abs_y": float(y),
        "children": [],
        "parent": parent,
    }
    parent.setdefault("children", []).append(body)
    return body


def _make_system(sid, name, gx, gy, star_class, planets):
    root = {
        "id": "0",
        "abs_x": 0.0,
        "abs_y": 0.0,
        "children": [],
        "name": "System Center",
    }
    star_pc = _STAR_PLANETS.get(star_class, "pc_g_star")
    _body(f"m{sid}s", name, star_pc, 20, 2.0, 0.0, root)
    for i, (pname, pclass, size, x, y) in enumerate(planets):
        _body(f"m{sid}p{i}", pname, pclass, size, x, y, root)
    return {
        "id": str(sid),
        "name": name,
        "x": round(gx, 3),
        "y": round(gy, 3),
        "system_star_class": star_class,
        "hyperlanes": [],
        "hierarchy_root": root,
        "flags": ["continuum_passing"],
    }


def intruder_count(galaxy):
    """One new star for each old star that is not in a sealed cluster."""
    n = sum(1 for s in galaxy if not continuum_aged._is_sealed_system(s))
    return max(n, 1)


def habitable_count(n_systems):
    return max(1, int(round(n_systems * HABITABLE_FRACTION)))


def _star_name(i, used):
    onsets = ("k", "v", "s", "t", "p", "d", "h", "l", "r", "m", "n", "f", "b", "g", "z", "c")
    vowels = "aeiou"
    codas = ("l", "n", "r", "s", "m", "th", "sh")
    first = onsets[i % 16] + vowels[(i // 16) % 5] + codas[(i // 80) % 7]
    second = onsets[(i // 3) % 16] + vowels[(i // 11) % 5]
    name = (first + second).capitalize()
    if name in used:
        name = f"{name} {i + 1}"
    used.add(name)
    return name


def _place_copy(x, y, cx, cy, ca, sa, shift_x, shift_y):
    dx, dy = float(x) - cx, float(y) - cy
    return cx + dx * ca - dy * sa + shift_x, cy + dx * sa + dy * ca + shift_y


def _is_black_hole(sys):
    cls = str(sys.get("system_star_class") or sys.get("star_class") or "").lower()
    return "black_hole" in cls


def _has_any_planet(sys):
    root = sys.get("hierarchy_root") or {}
    q = list(root.get("children") or [])
    while q:
        body = q.pop()
        if not body:
            continue
        pc = str(body.get("planet_class") or body.get("class") or "")
        if pc and "_star" not in pc and "black_hole" not in pc:
            return True
        q.extend(body.get("children") or [])
    return False


def _spread(systems, limit, cx, cy):
    """Keep `limit` systems spaced around the disk. Fewer than `limit` keeps all."""
    if limit <= 0 or not systems:
        return []
    if len(systems) <= limit:
        return list(systems)
    ordered = sorted(
        systems,
        key=lambda s: math.atan2(float(s.get("y") or 0) - cy, float(s.get("x") or 0) - cx),
    )
    step = len(ordered) / limit
    return [ordered[int(i * step)] for i in range(limit)]


def prune_for_pair(
    galaxy,
    max_stars=MAX_STARS,
    keep_black_holes=KEEP_BLACK_HOLES,
    keep_wrecks=KEEP_WRECKS,
    min_intruder=MIN_INTRUDER,
):
    """Leave a scatter of black holes and wrecks, and room for a second galaxy.

    Excess black holes and empty systems are the first cut. A fixed handful,
    spread around the disk, stay so a crisis is still visible. Sealed clusters
    stay. If the old side would crowd out the new galaxy, lifeless rim systems
    go next.
    """
    cx, cy, _r = _centroid(galaxy)
    rest = [s for s in galaxy if not continuum_aged._is_sealed_system(s)]
    holes = [s for s in rest if _is_black_hole(s)]
    wrecks = [s for s in rest if not _is_black_hole(s) and not _has_any_planet(s)]
    protected = {str(s.get("id")) for s in _spread(holes, keep_black_holes, cx, cy)}
    protected.update(str(s.get("id")) for s in _spread(wrecks, keep_wrecks, cx, cy))
    drop_ids = {
        str(s.get("id"))
        for s in holes + wrecks
        if str(s.get("id")) not in protected
    }

    def apply_drop():
        if not drop_ids:
            return
        galaxy[:] = [s for s in galaxy if str(s.get("id")) not in drop_ids]
        for s in galaxy:
            s["hyperlanes"] = [h for h in (s.get("hyperlanes") or []) if str(h) not in drop_ids]

    apply_drop()
    ceiling = max_stars - min_intruder
    if len(galaxy) > ceiling:
        extras = [
            s for s in galaxy
            if not continuum_aged._is_sealed_system(s) and str(s.get("id")) not in protected
        ]
        extras.sort(
            key=lambda s: (
                0 if not _has_living_world(s) else 1,
                -math.hypot(float(s.get("x") or 0) - cx, float(s.get("y") or 0) - cy),
            )
        )
        for s in extras:
            if len(galaxy) - len(drop_ids) <= ceiling:
                break
            drop_ids.add(str(s.get("id")))
        apply_drop()
    return len(drop_ids)


def _even_sample(systems, limit, cx, cy):
    if limit >= len(systems):
        return list(systems)
    if limit <= 0 or not systems:
        return []
    ordered = sorted(
        systems,
        key=lambda s: math.atan2(float(s.get("y") or 0) - cy, float(s.get("x") or 0) - cx),
    )
    step = len(ordered) / limit
    picked = []
    seen = set()
    for i in range(limit):
        src = ordered[min(int(i * step), len(ordered) - 1)]
        sid = str(src.get("id"))
        if sid in seen:
            continue
        seen.add(sid)
        picked.append(src)
    return picked


def _add_passing(galaxy, rng, shape_sources=None, limit=None):
    """A second copy of the real galaxy, rotated and slid most of the way on top."""
    old_living = sum(1 for s in galaxy if _has_living_world(s))
    sources = list(shape_sources) if shape_sources else [
        s for s in galaxy if not continuum_aged._is_sealed_system(s)
    ]
    if not sources:
        sources = list(galaxy)
    if limit is not None and len(sources) > limit:
        cx0, cy0, _r0 = _centroid(sources)
        sources = _even_sample(sources, limit, cx0, cy0)
    cx, cy, rmax = _centroid(sources)
    ang = math.radians(MERGE_ROTATION_DEG)
    ca, sa = math.cos(ang), math.sin(ang)
    shift = max(rmax, 40.0) * MERGE_SEPARATION
    n_hab = min(habitable_count(len(sources)), len(sources))
    hab_slots = set(rng.sample(range(len(sources)), n_hab))
    sid = _next_ids(galaxy)
    made = []
    hab_ids = []
    used_names = set()
    id_map = {}
    for i, src in enumerate(sources):
        name = _star_name(i, used_names)
        star = _STAR_CLASSES[i % len(_STAR_CLASSES)]
        hab = i in hab_slots
        if hab:
            planets = [(f"{name} Prime", _HABITABLE[i % len(_HABITABLE)], 16, 80.0, 12.0)]
        else:
            planets = [(f"{name} I", _BARREN[i % len(_BARREN)], 12, 70.0, -20.0)]
            if i % 2 == 0:
                planets.append((f"{name} II", "pc_gas_giant", 22, 140.0, 40.0))
        gx, gy = _place_copy(src.get("x") or 0, src.get("y") or 0, cx, cy, ca, sa, shift, 0.0)
        sys = _make_system(sid, name, gx, gy, star, planets)
        id_map[str(src.get("id"))] = str(sid)
        galaxy.append(sys)
        made.append(sys)
        if hab:
            hab_ids.append(str(sid))
        sid += 1
    by_new = {s["id"]: s for s in made}
    for src in sources:
        lanes = []
        for hop in src.get("hyperlanes") or []:
            nid = id_map.get(str(hop))
            if nid:
                lanes.append(nid)
        by_new[id_map[str(src.get("id"))]]["hyperlanes"] = lanes
    return made, hab_ids, old_living


def _link_passing(galaxy, made):
    by_id = {str(s.get("id")): s for s in galaxy}
    pos = {sid: (float(s.get("x") or 0), float(s.get("y") or 0)) for sid, s in by_id.items()}
    adj = continuum_aged._galaxy_adj(galaxy)
    new_ids = [str(s.get("id")) for s in made]
    added = 0

    new_set = set(new_ids)

    def try_link(a, b, allow_cross=False):
        nonlocal added
        if a == b or a not in by_id or b not in by_id:
            return False
        if b in adj[a]:
            return False
        if continuum_aged._is_sealed_system(by_id[a]) or continuum_aged._is_sealed_system(by_id[b]):
            return False
        if not allow_cross and continuum_aged._crosses_any(a, b, adj, pos):
            return False
        continuum_aged._add_edge(adj, a, b)
        added += 1
        return True

    lane_lengths = []
    for sid in new_ids:
        px, py = pos[sid]
        for oid in adj[sid]:
            if oid not in new_set:
                continue
            lane_lengths.append(math.hypot(px - pos[oid][0], py - pos[oid][1]))
    lane_lengths.sort()
    spacing = lane_lengths[len(lane_lengths) // 2] if lane_lengths else 40.0
    max_bridge = spacing * 1.35

    cx, cy, _r = _centroid([s for s in galaxy if str(s.get("id")) not in new_set])
    old_ids = [sid for sid in by_id if sid not in new_set and not continuum_aged._is_sealed_system(by_id[sid])]
    for sid in new_ids:
        nearest_old = continuum_aged._k_nearest(sid, old_ids, pos, k=3)
        for oid in nearest_old:
            dist = math.hypot(pos[sid][0] - pos[oid][0], pos[sid][1] - pos[oid][1])
            if dist > max_bridge:
                continue
            if try_link(sid, oid):
                break
    _drop_crossing_bridges(adj, pos, new_set)
    for sid in new_ids:
        if adj[sid]:
            continue
        near = continuum_aged._k_nearest(sid, new_ids, pos, k=1)
        if near:
            try_link(sid, near[0], allow_cross=True)
    stitches = sum(1 for sid in new_ids if any(oid not in new_set for oid in adj[sid]))
    if stitches < 2 and old_ids:
        ranked = sorted(
            ((math.hypot(pos[a][0] - pos[b][0], pos[a][1] - pos[b][1]), a, b)
             for a in new_ids for b in old_ids),
        )
        forced = 0
        for _dist, a, b in ranked:
            if forced >= 2:
                break
            if try_link(a, b, allow_cross=True):
                forced += 1
        stitches = sum(1 for sid in new_ids if any(oid not in new_set for oid in adj[sid]))
    continuum_aged.apply_adj(galaxy, adj)
    return added, stitches


def _drop_crossing_bridges(adj, pos, new_set):
    """Remove only the new-to-old lanes that cross something. Keep each galaxy's own web."""
    for _round in range(8):
        edges = continuum_aged._edge_list(adj)
        bridges = [(a, b) for a, b in edges if (a in new_set) != (b in new_set)]
        drop = set()
        for a, b in bridges:
            if (a, b) in drop:
                continue
            pa, pb = pos[a], pos[b]
            for c, d in edges:
                if c in (a, b) and d in (a, b):
                    continue
                if continuum_aged._segments_cross(pa, pb, pos[c], pos[d]):
                    drop.add((a, b))
                    break
        if not drop:
            break
        for a, b in drop:
            continuum_aged._del_edge(adj, a, b)


def build(aged_galaxy, aged_nebulas=None):
    """Return a new galaxy list. Does not mutate the Aged galaxy."""
    galaxy, nebulas = continuum_aged.deepcopy_galaxy(aged_galaxy, aged_nebulas)
    continuum_aged.advance_orbits(galaxy, MERGED_YEARS)
    cx, cy, rmax = _extra_drift(galaxy, nebulas)
    orig = continuum_aged._snapshot_lanes(galaxy)
    adj, counts, _kept, _dropped, _added = continuum_aged.rebuild_hyperlanes(
        galaxy, orig, cx, cy, rmax
    )
    continuum_aged.apply_adj(galaxy, adj)
    shape = [s for s in galaxy if not continuum_aged._is_sealed_system(s)]
    dropped = prune_for_pair(galaxy)
    seed = MERGED_YEARS + len(galaxy)
    for s in galaxy:
        try:
            seed += int(s.get("id"))
        except (TypeError, ValueError):
            seed += 1
    rng = random.Random(seed % (2**32))
    room = max(0, MAX_STARS - len(galaxy))
    made, hab_ids, old_living = _add_passing(galaxy, rng, shape_sources=shape, limit=room)
    links, stitches = _link_passing(galaxy, made)
    fit_inside_radius(galaxy, nebulas, MAP_RADIUS)
    return galaxy, nebulas, {
        "old": len(aged_galaxy),
        "dropped": dropped,
        "kept": len(galaxy) - len(made),
        "added": len(made),
        "habitable": len(hab_ids),
        "old_living": old_living,
        "spawn_ids": hab_ids,
        "links": links,
        "stitches": stitches,
        "lanes_kept": counts.get("kept"),
        "lanes_added": counts.get("added"),
    }


def fit_inside_radius(galaxy, nebulas, radius):
    """Recenter the merged pair on the origin and scale it inside the map circle."""
    if not galaxy:
        return
    cx = sum(float(s.get("x") or 0) for s in galaxy) / len(galaxy)
    cy = sum(float(s.get("y") or 0) for s in galaxy) / len(galaxy)
    far = 0.0
    for s in galaxy:
        far = max(far, math.hypot(float(s.get("x") or 0) - cx, float(s.get("y") or 0) - cy))
    if far <= 0:
        return
    scale = radius / far
    for s in galaxy:
        s["x"] = round((float(s.get("x") or 0) - cx) * scale, 3)
        s["y"] = round((float(s.get("y") or 0) - cy) * scale, 3)
    for nebula in nebulas or []:
        nebula["x"] = round((float(nebula.get("x") or 0) - cx) * scale, 3)
        nebula["y"] = round((float(nebula.get("y") or 0) - cy) * scale, 3)
        try:
            nebula["radius"] = round(float(nebula.get("radius") or 0) * scale, 3)
        except (TypeError, ValueError):
            pass


def _owner_flag(flag):
    return str(flag).startswith(_OWNER_PREFIXES)


def strip_dead_owners(galaxy, flags, planet_flags):
    """Drop country flags on black holes and worlds with nothing left to live on."""
    dead_systems = set()
    dead_planets = set()
    for sys in galaxy:
        if str(sys.get("id")) and _has_living_world(sys):
            continue
        if not sys.get("id"):
            continue
        dead_systems.add(str(sys.get("id")))
        q = [sys.get("hierarchy_root")]
        while q:
            body = q.pop()
            if not body:
                continue
            bid = body.get("id")
            if bid is not None and str(bid) != "0":
                dead_planets.add(str(bid))
            q.extend(body.get("children") or [])
    stripped_systems = 0
    for sid in dead_systems:
        fls = list(flags.get(sid) or [])
        kept = [f for f in fls if not _owner_flag(f)]
        if len(kept) != len(fls):
            stripped_systems += 1
        if sid in flags:
            flags[sid] = kept
    stripped_planets = 0
    for pid in dead_planets:
        fls = list(planet_flags.get(pid) or [])
        kept = [f for f in fls if not _owner_flag(f)]
        if len(kept) != len(fls):
            stripped_planets += 1
        if pid in planet_flags:
            planet_flags[pid] = kept
    return stripped_systems, stripped_planets


def stamp_flags(galaxy, flags, spawn_ids):
    """Mark every system Merged, and prefer player starts on the passing disk."""
    for sys in galaxy:
        sid = str(sys.get("id"))
        fls = flags.setdefault(sid, [])
        if "continuum_merged" not in fls:
            fls.append("continuum_merged")
        if sid in set(spawn_ids) and "continuum_passing" not in fls:
            fls.append("continuum_passing")
    spawn = {sid: {"base": 10, "modifiers": []} for sid in spawn_ids}
    return spawn
