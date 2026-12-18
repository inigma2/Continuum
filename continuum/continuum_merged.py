"""Continuum Merged: an older shear of the Aged map plus a generated passing galaxy.

The passing disk is empty. The player starts there. Old countries stay on
habitable Aged systems. A black hole or a system with no living world loses
its country flags. Graves on those worlds stay.
"""
import math
import random

import continuum_aged
import continuum_empires as ce

MERGED_YEARS = 1000000
WEDGE_SYSTEMS = 18
WEDGE_HABITABLE = 12
# When the old map has fewer living worlds than this, the wedge grows.
SCORCHED_OLD_HABITABLE = 8
SCORCHED_SYSTEMS = 24
SCORCHED_HABITABLE = 18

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


def _passing_layout(n_systems, n_hab, rng):
    """Unit disk. Radius 0.28 to 1, so a later scale keeps the cloud compact."""
    golden = math.pi * (3.0 - math.sqrt(5.0))
    out = []
    for i in range(n_systems):
        frac = (i + 0.5) / max(n_systems, 1)
        radius = 0.28 + 0.72 * math.sqrt(frac)
        ang = i * golden
        out.append((radius * math.cos(ang), radius * math.sin(ang), i < n_hab))
    rng.shuffle(out)
    return out


def _clear_of_old(gx, gy, old, min_dist):
    for s in old:
        dx = gx - float(s.get("x") or 0)
        dy = gy - float(s.get("y") or 0)
        dist = math.hypot(dx, dy) or 0.01
        if dist < min_dist:
            gx = float(s.get("x") or 0) + dx / dist * min_dist
            gy = float(s.get("y") or 0) + dy / dist * min_dist
    return gx, gy


def _add_passing(galaxy, rng):
    old_living = sum(1 for s in galaxy if _has_living_world(s))
    if old_living < SCORCHED_OLD_HABITABLE:
        n_systems, n_hab = SCORCHED_SYSTEMS, SCORCHED_HABITABLE
    else:
        n_systems, n_hab = WEDGE_SYSTEMS, WEDGE_HABITABLE
    n_hab = min(n_hab, n_systems)
    cx, cy, rmax = _centroid(galaxy)
    # A small cloud sitting on the rim, not a line of stars out in the void.
    disk_r = max(70.0, min(rmax * 0.32, 130.0))
    ox = cx + rmax * 0.92
    oy = cy
    old = list(galaxy)
    sid = _next_ids(galaxy)
    made = []
    hab_ids = []
    layout = _passing_layout(n_systems, n_hab, rng)
    for i, (lx, ly, hab) in enumerate(layout):
        name = _STAR_NAMES[i % len(_STAR_NAMES)]
        if i >= len(_STAR_NAMES):
            name = f"{name} {i // len(_STAR_NAMES) + 2}"
        star = _STAR_CLASSES[i % len(_STAR_CLASSES)]
        if hab:
            pclass = _HABITABLE[i % len(_HABITABLE)]
            planets = [(f"{name} Prime", pclass, 16, 80.0, 12.0)]
        else:
            pclass = _BARREN[i % len(_BARREN)]
            planets = [(f"{name} I", pclass, 12, 70.0, -20.0)]
            if i % 2 == 0:
                planets.append((f"{name} II", "pc_gas_giant", 22, 140.0, 40.0))
        gx, gy = _clear_of_old(ox + lx * disk_r, oy + ly * disk_r, old, min_dist=16.0)
        sys = _make_system(sid, name, gx, gy, star, planets)
        galaxy.append(sys)
        made.append(sys)
        if hab:
            hab_ids.append(str(sid))
        sid += 1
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

    for sid in new_ids:
        nearest = continuum_aged._k_nearest(sid, new_ids, pos, k=4)
        linked = 0
        for oid in nearest:
            if linked >= 3:
                break
            if try_link(sid, oid):
                linked += 1

    cx, cy, _r = _centroid([s for s in galaxy if str(s.get("id")) not in new_set])
    old_ids = [sid for sid in by_id if sid not in new_set]

    def stitch_closest(limit, allow_cross):
        count = 0
        ranked_new = sorted(new_ids, key=lambda sid: math.hypot(pos[sid][0] - cx, pos[sid][1] - cy))
        for sid in ranked_new:
            if count >= limit:
                break
            if any(oid not in new_set for oid in adj[sid]):
                count += 1
                continue
            nearest_old = continuum_aged._k_nearest(sid, old_ids, pos, k=6)
            for oid in nearest_old:
                if continuum_aged._is_sealed_system(by_id[oid]):
                    continue
                if try_link(sid, oid, allow_cross=allow_cross):
                    count += 1
                    break
        return count

    stitches = stitch_closest(3, allow_cross=False)
    continuum_aged.planarize(adj, pos)
    stitches = sum(
        1 for sid in new_ids if any(oid not in new_set for oid in adj[sid])
    )
    if stitches < 2:
        stitches = stitch_closest(2, allow_cross=True)
    continuum_aged.apply_adj(galaxy, adj)
    return added, stitches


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
    seed = MERGED_YEARS + len(galaxy)
    for s in galaxy:
        try:
            seed += int(s.get("id"))
        except (TypeError, ValueError):
            seed += 1
    rng = random.Random(seed % (2**32))
    made, hab_ids, old_living = _add_passing(galaxy, rng)
    links, stitches = _link_passing(galaxy, made)
    return galaxy, nebulas, {
        "old": len(aged_galaxy),
        "added": len(made),
        "habitable": len(hab_ids),
        "old_living": old_living,
        "spawn_ids": hab_ids,
        "links": links,
        "stitches": stitches,
        "lanes_kept": counts.get("kept"),
        "lanes_added": counts.get("added"),
    }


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
