"""Continuum Merged: the Aged map, plus a second galaxy of the same size.

The intruder is empty. The player starts there. Its disk matches the old
galaxy's radius and overlaps it, so the map reads as a merger. Old countries
stay on habitable Aged systems. A black hole or a system with no living world
loses its country flags. Graves on those worlds stay.
"""
import math
import random

import continuum_aged
import continuum_empires as ce

MERGED_YEARS = 1000000
# Center-to-center distance, in old-galaxy radii. Equal disks then overlap.
MERGE_SEPARATION = 1.35
HABITABLE_FRACTION = 0.30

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


def _spiral_points(n_systems, radius, rng):
    """Two arms and a small core. Same outer radius as the old galaxy, not a filled disk."""
    arms = 2
    golden = math.pi * (3.0 - math.sqrt(5.0))
    core_n = max(6, n_systems // 7)
    pts = []
    for i in range(min(core_n, n_systems)):
        rad = radius * 0.16 * math.sqrt((i + 0.5) / core_n)
        ang = i * golden
        pts.append((rad * math.cos(ang), rad * math.sin(ang)))
    rest = n_systems - len(pts)
    per = rest // arms
    extra = rest - per * arms
    for arm in range(arms):
        count = per + (1 if arm < extra else 0)
        phase = arm * math.pi
        for j in range(count):
            t = (j + 0.5) / max(count, 1)
            rad = radius * (0.15 + 0.85 * t)
            ang = phase + t * 3.0 * math.pi
            lane = (j % 3) - 1
            width = radius * 0.05 * lane
            jitter = (rng.random() - 0.5) * radius * 0.025
            ca, sa = math.cos(ang), math.sin(ang)
            pts.append(((rad + jitter) * ca - width * sa, (rad + jitter) * sa + width * ca))
    return pts


def _nudge_off_old(gx, gy, old):
    """One small shove if a new star sits on top of an old one. Do not sweep the disk aside."""
    best = None
    for s in old:
        dx = gx - float(s.get("x") or 0)
        dy = gy - float(s.get("y") or 0)
        dist = math.hypot(dx, dy)
        if best is None or dist < best[0]:
            best = (dist, dx, dy, float(s.get("x") or 0), float(s.get("y") or 0))
    if not best or best[0] >= 8.0:
        return gx, gy
    dist, dx, dy, sx, sy = best
    dist = dist or 0.01
    return sx + dx / dist * 8.0, sy + dy / dist * 8.0


def _add_passing(galaxy, rng):
    old_living = sum(1 for s in galaxy if _has_living_world(s))
    n_systems = intruder_count(galaxy)
    n_hab = min(habitable_count(n_systems), n_systems)
    cx, cy, rmax = _centroid(galaxy)
    disk_r = max(rmax, 40.0)
    ox = cx + disk_r * MERGE_SEPARATION
    oy = cy
    old = list(galaxy)
    sid = _next_ids(galaxy)
    made = []
    hab_ids = []
    used_names = set()
    # Scatter the colony worlds through the disk instead of packing them in the core.
    hab_slots = set(rng.sample(range(n_systems), n_hab))
    points = _spiral_points(n_systems, disk_r, rng)
    for i, (lx, ly) in enumerate(points):
        name = _star_name(i, used_names)
        star = _STAR_CLASSES[i % len(_STAR_CLASSES)]
        hab = i in hab_slots
        if hab:
            pclass = _HABITABLE[i % len(_HABITABLE)]
            planets = [(f"{name} Prime", pclass, 16, 80.0, 12.0)]
        else:
            pclass = _BARREN[i % len(_BARREN)]
            planets = [(f"{name} I", pclass, 12, 70.0, -20.0)]
            if i % 2 == 0:
                planets.append((f"{name} II", "pc_gas_giant", 22, 140.0, 40.0))
        gx, gy = _nudge_off_old(ox + lx, oy + ly, old)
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

    xs = [pos[sid][0] for sid in new_ids]
    ys = [pos[sid][1] for sid in new_ids]
    ncx = sum(xs) / len(xs)
    ncy = sum(ys) / len(ys)
    nearest = []
    for sid in new_ids:
        px, py = pos[sid]
        best = None
        for oid in new_ids:
            if oid == sid:
                continue
            dist = math.hypot(px - pos[oid][0], py - pos[oid][1])
            if best is None or dist < best:
                best = dist
        if best:
            nearest.append(best)
    nearest.sort()
    spacing = nearest[len(nearest) // 2] if nearest else 30.0
    max_new = spacing * 1.85
    max_bridge = spacing * 2.4

    for sid in new_ids:
        near = continuum_aged._k_nearest(sid, new_ids, pos, k=4)
        linked = 0
        for oid in near:
            if linked >= 2:
                break
            if math.hypot(pos[sid][0] - pos[oid][0], pos[sid][1] - pos[oid][1]) > max_new:
                continue
            if try_link(sid, oid):
                linked += 1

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
    _planarize_new(adj, pos, new_set)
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


def _planarize_new(adj, pos, new_set):
    """Drop crossing lanes that touch the intruder. Leave old-only lanes alone."""
    for _round in range(16):
        edges = [
            (a, b) for a, b in continuum_aged._edge_list(adj)
            if a in new_set or b in new_set
        ]
        drop = set()
        for i, (a, b) in enumerate(edges):
            if (a, b) in drop:
                continue
            pa, pb = pos[a], pos[b]
            la = math.hypot(pa[0] - pb[0], pa[1] - pb[1])
            for c, d in edges[i + 1:]:
                if (c, d) in drop:
                    continue
                if not continuum_aged._segments_cross(pa, pb, pos[c], pos[d]):
                    continue
                lb = math.hypot(pos[c][0] - pos[d][0], pos[c][1] - pos[d][1])
                longer = (a, b) if la >= lb else (c, d)
                shorter = (c, d) if longer == (a, b) else (a, b)
                # An old lane wins over a new one.
                if longer[0] not in new_set and longer[1] not in new_set:
                    drop.add(shorter)
                else:
                    drop.add(longer)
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
