"""Replicate the Power Query factor-group and vehicle-category rules in Python and show what they do.
Usage: check_rules.py <csv> <qCrashes.m>"""
import csv, re, sys
from collections import Counter, defaultdict
sys.stdout.reconfigure(encoding='utf-8')
rows = list(csv.DictReader(open(sys.argv[1], encoding='utf-8', newline='')))
m = open(sys.argv[2], encoding='utf-8').read()
# factor groups record from the M code
rec = dict(re.findall(r'#"([^"]+)"\s*=\s*"([^"]+)"', m))
f1 = Counter((r['contributing_factor_vehicle_1'] or '').strip() or 'Not recorded' for r in rows)
print('factors in data but not in the M record (-> Other):')
for k, v in f1.most_common():
    if k not in rec:
        print(f'   {v:6d}  {k!r}')
print('record keys never seen in data:', [k for k in rec if k not in f1])
grp = Counter()
for k, v in f1.items():
    grp[rec.get(k, 'Other')] += v
print('factor groups:', grp.most_common())

def cat(raw):
    s = raw.strip().lower()
    has = lambda keys: any(k in s for k in keys)
    if s == '' or s in {'unk', 'unknown', 'unkn', 'n/a', 'na', 'other', 'oth'}: return 'Unknown/other'
    if has(['ambul', 'ambu', 'ems', 'fdny', 'fire', 'police', 'nypd']): return 'Emergency vehicle'
    if has(['e-bike', 'ebike', 'e bike', 'electric bike', 'e-bik']): return 'E-bike'
    if has(['scooter', 'moped', 'mopd', 'vespa']): return 'Moped/scooter'
    if has(['motorcycle', 'motorbike', 'motor bike', 'dirt bike', 'minibike']): return 'Motorcycle'
    if has(['bike', 'bicycle', 'pedicab']): return 'Bicycle'
    if has(['bus']): return 'Bus'
    if has(['sport utility', 'suv', 'station wagon', 'subn', 'suburban', 'wagon']): return 'SUV/station wagon'
    if has(['pick-up', 'pick up', 'pickup']) or s == 'pk': return 'Pickup truck'
    if has(['truck', 'tractor', 'dump', 'box', 'flat', 'tanker', 'garbage', 'refuse', 'sanitation', 'mixer',
            'tow truck', 'towtruck', 'wrecker', 'chassis', 'carry all', 'stake', 'lift', 'beverage', 'armored',
            'trailer', 'commercial', 'utility', 'forklift', 'pallet', 'plow', 'open body', 'multi-wheel', 'bulk',
            'delivery', 'semi']) or s in {'com', 'trk', 'trlr'}: return 'Truck/commercial'
    if has(['taxi', 'limo', 'livery', 'town car']): return 'Taxi/for-hire'
    if has(['sedan', 'convertible', 'coupe', '3-door', '4 dr', '2 dr', '4dr', '2dr', 'hatchback', 'passenger']) \
            or s in {'pas', 'car', 'auto'}: return 'Car'
    if has(['van']): return 'Van'
    return 'Unknown/other'

vt = Counter(r['vehicle_type_code1'] for r in rows)
bycat = defaultdict(list)
for k, v in vt.items():
    bycat[cat(k)].append((v, k))
tot = Counter()
for c, lst in bycat.items():
    tot[c] = sum(v for v, _ in lst)
print('\nvehicle categories:', len(tot))
for c, n in tot.most_common():
    lst = sorted(bycat[c], reverse=True)
    print(f'== {c}: {n} rows, {len(lst)} spellings')
    print('   ', '; '.join(f'{k}({v})' for v, k in lst[:40]))
