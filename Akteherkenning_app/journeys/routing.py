"""Sea routing at runtime from the precomputed network in sealanes.json (no geometry library needed).
Rebuild that file with tools/build_static.py after changing waypoints or the gazetteer."""
import heapq, json, math, os

_NET = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sealanes.json'), encoding='utf-8'))
WP = {k: tuple(v) for k, v in _NET['waypoints'].items()}
EDGES = _NET['edges']
ATTACH = _NET['attach']
DIRECT = set(_NET['direct'])
PORT_JOIN = _NET['port_join']
ZZ = _NET['zz']


def hav(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 6371 * 2 * math.asin(math.sqrt(h))


def _key(p):
    return f'{p[0]},{p[1]}'


def _attach(p):
    k = _key(p)
    if k in PORT_JOIN:
        return [(hav(p, WP[w]), w) for w in PORT_JOIN[k]]
    if k in ATTACH:
        return [(d, w) for d, w in ATTACH[k]]
    near = sorted((hav(p, w), k2) for k2, w in WP.items())  # not in the gazetteer: nearest waypoints
    return near[:2]


def _zz(p, wp):
    pts = list(ZZ.get(wp, []))
    if p[0] < 52.6:  # Amsterdam / Zaan area: out through the IJ first
        pts = [[52.42, 5.0]] + pts
    return [list(q) for q in pts if not (p[0] > 52.7 and q[0] < p[0] - 0.05)]


def path(a, b):
    """Shortest sea path between two (lat, lon) points as [[lat, lon], ...]."""
    a, b = tuple(a), tuple(b)
    if a == b or hav(a, b) < 25:
        return [list(a), list(b)]
    if f'{_key(a)}|{_key(b)}' in DIRECT or f'{_key(b)}|{_key(a)}' in DIRECT:
        return [list(a), list(b)]
    src, dst = _attach(a), _attach(b)
    dst_map = {k: d for d, k in dst}
    best, prev, pq = {'S': 0.0}, {}, [(0.0, 'S')]
    while pq:
        d, u = heapq.heappop(pq)
        if u == 'T':
            break
        if d > best.get(u, 1e18):
            continue
        nbrs = [(k, dd) for dd, k in src] if u == 'S' else [(v, w) for v, w in EDGES[u]]
        if u in dst_map:
            nbrs.append(('T', dst_map[u]))
        for v, w in nbrs:
            nd = d + w
            if nd < best.get(v, 1e18):
                best[v], prev[v] = nd, u
                heapq.heappush(pq, (nd, v))
    if 'T' not in prev:
        return [list(a), list(b)]
    seq, u = [], prev['T']
    while u != 'S':
        seq.append(u)
        u = prev[u]
    seq.reverse()
    head = _zz(a, seq[0]) if _key(a) in PORT_JOIN else []
    tail = _zz(b, seq[-1])[::-1] if _key(b) in PORT_JOIN else []
    return [list(a)] + head + [list(WP[k]) for k in seq] + tail + [list(b)]
