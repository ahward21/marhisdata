"""Sea-lane routing: waypoints at sea, auto-connected where the straight (Mercator) line stays off land.
Ports join the network at their nearest reachable waypoint. Legs between stops follow the shortest path."""
import json, math, heapq
from shapely.geometry import shape, LineString, Point
from shapely.prepared import prep

WAYPOINTS = {
 # Dutch coast & North Sea
 'tx': (53.15, 4.45), 'vl': (53.45, 4.95), 'maas': (51.98, 3.85), 'schelde': (51.55, 3.30), 'ns_s': (52.4, 2.9),
 'ns1': (54.0, 4.0), 'ns2': (55.6, 5.5), 'ns3': (57.2, 6.3), 'bight': (54.1, 7.4), 'elbe': (53.95, 8.45),
 'jade': (53.75, 7.1), 'ems': (53.65, 6.75),
 # Skagerrak / Kattegat / Sound / Belts
 'skag1': (57.9, 8.2), 'skagen': (57.95, 10.8), 'katt1': (57.1, 11.4), 'katt2': (56.4, 12.1),
 'sound_n': (56.05, 12.65), 'sound_s': (55.55, 12.85), 'belt_n': (56.0, 11.0), 'belt': (55.3, 10.95), 'belt_s': (54.7, 11.0),
 # western & southern Baltic
 'meck': (54.3, 11.6), 'rost': (54.35, 12.1), 'rugen_w': (54.65, 12.9), 'rugen_e': (54.7, 14.0), 'scania': (55.15, 13.9),
 'bornholm_s': (54.85, 15.0), 'bornholm_e': (55.35, 15.6), 'stolp': (55.0, 17.0), 'danzig_b': (54.65, 18.85),
 'samland': (55.15, 19.6), 'memel_o': (55.75, 20.8), 'courl': (56.6, 20.6), 'windau_o': (57.45, 21.2),
 'irbe': (57.75, 21.95), 'riga_g1': (57.55, 23.0), 'riga_g2': (57.25, 23.9), 'gotland_e': (57.4, 19.7),
 'gotland_s': (56.75, 18.7), 'oland': (56.6, 17.0), 'osel_w': (58.2, 21.3), 'dago_w': (59.0, 22.0),
 'gof1': (59.55, 23.0), 'tallinn_o': (59.62, 24.7), 'gof2': (59.9, 26.3), 'gof3': (60.15, 27.6), 'vyborg_b': (60.45, 28.4),
 'helsinki_o': (60.0, 24.95), 'aland_s': (59.75, 20.4), 'abo_o': (60.15, 21.9), 'stock_o': (59.35, 19.3),
 'norrk_o': (58.5, 17.4), 'bothnia': (60.6, 19.6),
 # Norway & Arctic
 'lindesnes': (57.8, 7.0), 'nor_sw': (58.7, 5.0), 'bergen_o': (60.4, 4.7), 'stad': (62.2, 4.6), 'romsdal_o': (62.9, 6.5),
 'trond_o': (63.75, 8.6), 'nor_n1': (65.5, 10.5), 'lofoten': (68.3, 12.0), 'nor_n2': (70.6, 18.5), 'nordkapp': (72.0, 25.5),
 'barents': (70.5, 35.0), 'kola_e': (68.9, 41.5), 'white1': (67.4, 42.3), 'white2': (66.1, 41.3), 'white3': (65.0, 38.6),
 'shetland_n': (61.0, -0.5), 'faroe': (62.5, -5.0), 'janmayen_o': (70.8, -9.5), 'grl_sea': (73.0, -12.0),
 'spits_s': (76.5, 15.0), 'spits_w': (78.0, 11.0),
 # British Isles / Channel
 'dover': (51.0, 1.55), 'thames': (51.5, 1.4), 'chan1': (50.4, 0.0), 'chan2': (50.1, -2.2), 'chan3': (49.8, -4.5),
 'ushant': (48.5, -5.8), 'scilly': (49.8, -6.8), 'ire_s': (51.0, -9.0), 'ire_w': (53.5, -11.0), 'heb': (57.5, -8.0),
 'cape_wrath': (59.0, -5.0), 'orkney_n': (59.5, -2.5), 'clyde': (55.6, -5.1), 'nchannel': (55.3, -6.2),
 'scot_e': (56.5, -1.5), 'yorks': (54.3, 0.2),
 # Biscay & Iberia
 'bisc_n': (47.4, -4.0), 'loire': (47.15, -2.35), 'bourgneuf_b': (46.95, -2.2), 'pertuis': (46.2, -1.55),
 'oleron_w': (45.9, -1.5), 'gironde': (45.6, -1.3), 'bisc_s': (44.0, -2.0), 'bayonne_o': (43.55, -1.65),
 'finisterre': (43.2, -9.6), 'porto_o': (41.15, -8.9), 'lisbon_o': (38.62, -9.45), 'setubal_o': (38.45, -8.95),
 'stvincent': (36.9, -9.2), 'cadiz_o': (36.5, -6.5), 'gibraltar': (35.95, -5.55),
 # Mediterranean
 'alboran': (36.2, -3.5), 'malaga_o': (36.6, -4.4), 'cartagena': (37.3, 0.0), 'alicante_o': (38.25, -0.3),
 'balear': (39.0, 3.5), 'sardinia_w': (40.0, 7.6), 'ligur': (43.6, 8.8), 'livorno_o': (43.5, 10.1),
 'corsica_e': (42.5, 10.2), 'tyrrh': (40.0, 12.0), 'sicily_ch': (37.6, 11.6), 'tunis_o': (37.1, 10.5),
 'ionian': (36.5, 17.0), 'otranto': (40.0, 18.9), 'adriatic': (43.0, 15.5), 'venice_o': (45.2, 12.6),
 'matapan': (36.0, 22.5), 'aegean': (35.9, 24.4), 'smyrna_o': (37.5, 27.2),
 # Atlantic & Americas
 'canaries': (28.5, -16.2), 'capeverde': (15.5, -24.5), 'guinea_o': (4.0, -1.5), 'equator': (0.0, -25.0),
 'pern_o': (-8.0, -34.6), 'sath': (-25.0, -15.0), 'midatl': (40.0, -40.0), 'azores': (38.0, -28.0),
 'antilles': (17.6, -61.5), 'kitts_o': (17.2, -62.9), 'ny_o': (40.4, -73.8), 'grandbank': (44.0, -55.0),
 # Cape route to the Indies
 'cape_o': (-34.8, 18.0), 'agulhas': (-37.0, 22.0), 'roaring1': (-38.0, 50.0), 'roaring2': (-36.0, 90.0),
 'mauri_o': (-20.3, 57.8), 'sunda_s': (-12.0, 104.0), 'sunda': (-5.9, 105.7), 'batavia_o': (-5.95, 106.8),
 'javasea1': (-5.3, 110.5), 'javasea2': (-6.2, 116.5), 'flores': (-6.0, 122.0), 'ambon_o': (-3.85, 128.0),
}


def merc(lat, lon):
    lat = max(-80, min(84, lat))
    return (lon, math.degrees(math.log(math.tan(math.pi / 4 + math.radians(lat) / 2))))


def hav(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 6371 * 2 * math.asin(math.sqrt(h))


class SeaNet:
    def __init__(self, land_geojson):
        g = json.load(open(land_geojson))
        geom = shape(g['features'][0]['geometry'] if 'features' in g else g['geometry'])
        from shapely.validation import make_valid
        geom = make_valid(geom)
        # Land in Mercator space, shrunk a little so narrow straits (Sound, Belts) stay navigable
        from shapely.ops import transform
        self.land = transform(self._mt, geom).buffer(-0.03)
        self.pland = prep(self.land)
        self.edges = {k: [] for k in WAYPOINTS}
        keys = list(WAYPOINTS)
        for i, a in enumerate(keys):
            for b in keys[i + 1:]:
                d = hav(WAYPOINTS[a], WAYPOINTS[b])
                if d < 4200 and self.clear(WAYPOINTS[a], WAYPOINTS[b]):
                    self.edges[a].append((b, d))
                    self.edges[b].append((a, d))
        self.bad_wp = [k for k, p in WAYPOINTS.items() if self.pland.contains(Point(merc(*p)))]

    @staticmethod
    def _mt(x, y):
        import numpy as np
        x = np.asarray(x); y = np.clip(np.asarray(y), -80, 84)
        return x, np.degrees(np.log(np.tan(np.pi / 4 + np.radians(y) / 2)))

    def clear(self, a, b, skip_ends=0.0):
        line = LineString([merc(*a), merc(*b)])
        if skip_ends:
            L = line.length
            from shapely.ops import substring
            line = substring(line, L * skip_ends, L * (1 - skip_ends))
        return not self.pland.intersects(line)

    PORT_JOIN = {(52.374, 4.9): ['tx', 'vl'], (52.703, 5.293): ['vl', 'tx'], (52.643, 5.06): ['tx', 'vl'], (52.771, 5.106): ['vl', 'tx'],
                 (52.513, 5.048): ['tx', 'vl'], (52.459, 5.036): ['tx', 'vl'], (52.438, 4.826): ['tx', 'vl'],
                 (52.885, 5.361): ['vl', 'tx'], (52.942, 5.401): ['vl', 'tx'], (52.979, 5.447): ['vl', 'tx'], (52.902, 5.395): ['vl', 'tx'], (52.912, 5.453): ['vl', 'tx']}

    def attach(self, p, kmax=3):
        if tuple(p) in self.PORT_JOIN:
            return [(hav(p, WAYPOINTS[k]), k) for k in self.PORT_JOIN[tuple(p)]]
        """Waypoints a port can reach: straight sea line, or (inland ports) the nearest within 160 km."""
        cand = sorted(((hav(p, w), k) for k, w in WAYPOINTS.items()))
        ok = [(d, k) for d, k in cand[:12] if self.clear(p, WAYPOINTS[k], skip_ends=0.12)][:kmax]
        if not ok:
            ok = [c for c in cand[:2] if c[0] < 260] or cand[:1]
        return ok

    def path(self, a, b):
        """Shortest sea path between two points as [[lat, lon], ...]."""
        if hav(a, b) < 25:
            return [list(a), list(b)]
        if self.clear(a, b, skip_ends=0.08) and hav(a, b) < 400:
            return [list(a), list(b)]
        src, dst = self.attach(a), self.attach(b)
        dist = {('S',): 0.0}
        pq = [(0.0, 'S')]
        prev = {}
        best = {'S': 0.0}
        dst_map = {k: d for d, k in dst}
        while pq:
            d, u = heapq.heappop(pq)
            if u == 'T':
                break
            if d > best.get(u, 1e18):
                continue
            nbrs = [(k, dd) for dd, k in src] if u == 'S' else list(self.edges[u])
            if u in dst_map:
                nbrs.append(('T', dst_map[u]))
            for v, w in nbrs:
                nd = d + w
                if nd < best.get(v, 1e18):
                    best[v] = nd
                    prev[v] = u
                    heapq.heappush(pq, (nd, v))
        if 'T' not in prev:
            return None
        seq, u = [], prev['T']
        while u != 'S':
            seq.append(u)
            u = prev[u]
        seq.reverse()
        mid = [list(WAYPOINTS[k]) for k in seq]
        head = self.zz(a, seq[0]) if tuple(a) in self.PORT_JOIN else []
        tail = self.zz(b, seq[-1])[::-1] if tuple(b) in self.PORT_JOIN else []
        return [list(a)] + head + mid + tail + [list(b)]

    ZZ = {'tx': [(52.75, 5.2), (52.96, 4.95), (53.0, 4.78)], 'vl': [(52.75, 5.2), (53.0, 5.2), (53.25, 5.08)]}

    def zz(self, p, wp):
        pts = self.ZZ.get(wp, [])
        if p[0] < 52.6:  # Amsterdam / Zaan area: out through the IJ first
            pts = [(52.42, 5.0)] + pts
        return [list(q) for q in pts if not (p[0] > 52.7 and q[0] < p[0] - 0.05)]
