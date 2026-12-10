"""Rebuild journeys/static/land.json and journeys/sealanes.json (developer tool, not needed to run the app).

Needs: pip install shapely numpy
Input: a GeoJSON FeatureCollection of Natural Earth 1:50m countries, e.g. made with
       npx -p topojson-client -p world-atlas@2 sh -c \
         "topo2geo countries=countries50.geojson < node_modules/world-atlas/countries-50m.json"

    python build_static.py countries50.geojson

Run it again after adding places to gazetteer.py or waypoints to sealanes_build.py.
"""
import json, os, sys
from shapely.geometry import shape, box, mapping, Polygon
from shapely.ops import unary_union
from shapely.affinity import translate
from shapely.validation import make_valid

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
sys.path[:0] = [HERE, PKG]
from gazetteer import PLACES  # noqa: E402


def valid_land(countries_path):
    """Union of all countries. Russia/Fiji/Antarctica cross the antimeridian and are unwrapped first,
    otherwise their rings wrap around the globe and cover the Norwegian Sea."""
    def unwrap(g):
        polys = g['coordinates'] if g['type'] == 'MultiPolygon' else [g['coordinates']]
        return {'type': 'MultiPolygon',
                'coordinates': [[[[x + 360 if x < -100 else x, y] for x, y in ring] for ring in poly] for poly in polys]}
    parts = []
    for f in json.load(open(countries_path))['features']:
        g = f['geometry']
        if not g:
            continue
        if f['properties'].get('name') in ('Russia', 'Fiji', 'Antarctica'):
            s = make_valid(shape(unwrap(g)))
            s = unary_union([s.intersection(box(-180, -90, 180, 90)),
                             translate(s.intersection(box(180, -90, 540, 90)), -360)])
        else:
            s = make_valid(shape(g))
        parts.append(s.buffer(0))
    return unary_union(parts)


def main(countries_path):
    land = valid_land(countries_path)
    tmp = os.path.join(HERE, '_land_valid.geojson')
    json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {}, 'geometry': mapping(land)}]}, open(tmp, 'w'))

    # 1. coastline for the browser: simplified, cropped, cut into 10-degree tiles
    crop = make_valid(land.intersection(box(-100, -50, 150, 82)).simplify(0.04, preserve_topology=True)).buffer(0)
    polys = []
    for x in range(-100, 150, 10):
        for y in range(-50, 82, 10):
            t = crop.intersection(box(x, y, x + 10, min(y + 10, 82)))
            for p in getattr(t, 'geoms', [t]):
                if isinstance(p, Polygon) and p.area >= 0.02:
                    rings = [p.exterior] + list(p.interiors)
                    polys.append([[[round(a, 2), round(b, 2)] for a, b in r.coords[:-1]] for r in rings if len(r.coords) > 3])
    json.dump(polys, open(os.path.join(PKG, 'static', 'land.json'), 'w'), separators=(',', ':'))

    # 2. sea-lane network, precomputed so the app needs no geometry library
    import sealanes_build as sb
    net = sb.SeaNet(tmp)
    places = {(v[1], v[2]) for v in PLACES.values()}
    attach = {f'{la},{lo}': [[round(d, 1), k] for d, k in net.attach((la, lo))] for la, lo in places}
    direct = []
    pl = sorted(places)
    for i, a in enumerate(pl):
        for b in pl[i + 1:]:
            if sb.hav(a, b) < 400 and net.clear(a, b, skip_ends=0.08):
                direct.append(f'{a[0]},{a[1]}|{b[0]},{b[1]}')
    out = {
        'waypoints': {k: list(v) for k, v in sb.WAYPOINTS.items()},
        'edges': {k: [[b, round(d, 1)] for b, d in v] for k, v in net.edges.items()},
        'attach': attach, 'direct': direct,
        'port_join': {f'{la},{lo}': ks for (la, lo), ks in sb.SeaNet.PORT_JOIN.items()},
        'zz': {k: [list(p) for p in v] for k, v in sb.SeaNet.ZZ.items()},
    }
    json.dump(out, open(os.path.join(PKG, 'sealanes.json'), 'w'), separators=(',', ':'))
    os.remove(tmp)
    print(f'land.json: {len(polys)} polygons; sealanes.json: {len(out["waypoints"])} waypoints, '
          f'{len(attach)} places, {len(direct)} direct pairs; waypoints on land: {net.bad_wp}')


if __name__ == '__main__':
    main(sys.argv[1])
