"""Explicit measurement conditions and conservative gates for derived analyses."""
import math
import re


def conditions(ds, roles):
    result = dict(ds.get('conditions') or {})
    for role, key in [('field', 'field_oe'), ('temp', 'temperature_k'), ('current', 'current_a')]:
        vals = [v for v in roles.get(role, []) if v is not None and math.isfinite(v)]
        if vals:
            result.setdefault(key, sum(vals) / len(vals))
    label = ds.get('label') or ds.get('file', '')
    for pattern, key in [(r'(-?\d+(?:\.\d+)?)\s*deg', 'angle_deg'),
                         (r'set\s*(-?\d+(?:\.\d+)?)\s*Oe', 'set_field_oe')]:
        match = re.search(pattern, label, re.I)
        if match:
            result.setdefault(key, float(match.group(1)))
    result.setdefault('repeat', int((re.search(r'-(\d+)(?:\.txt)?$', label) or
                                     re.match(r'(1)', '1')).group(1)))
    return result


def pair_issues(datasets, config):
    """No interpolation or positional subtraction on an unverified pair."""
    if len(datasets) != 2:
        return ['requires exactly two angle traces']
    a, b = datasets
    ca, cb = a.get('conditions', {}), b.get('conditions', {})
    errors = []
    angles = (ca.get('angle_deg'), cb.get('angle_deg'))
    if None in angles or angles[0] not in (0, 90) or not math.isclose(angles[1] - angles[0], 180, abs_tol=1e-6):
        errors.append('angles must be ordered 0/180 or 90/270 (180 degree separation)')
    for key in ['set_field_oe', 'repeat']:
        if key not in ca or key not in cb or ca[key] != cb[key]:
            errors.append(f'{key} differs or is missing')
    for role, tol in [('temp', config.get('temperature_atol_k', 0.1)),
                      ('field', config.get('field_atol_oe', 0.05)),
                      ('current', config.get('current_atol_a', 1e-9))]:
        va, vb = a['roles'].get(role, []), b['roles'].get(role, [])
        if not va or len(va) != len(vb) or any(
                x is None or y is None or not math.isfinite(x) or not math.isfinite(y)
                or abs(x-y) > tol for x,y in zip(va,vb)):
            errors.append(f'{role} conditions differ, missing, or unequal length')
    coordinate = config.get('coordinate', 'count')
    va, vb = a['roles'].get(coordinate, []), b['roles'].get(coordinate, [])
    if not va or len(va) != len(vb) or any(x is None or y is None or x != y for x,y in zip(va,vb)):
        errors.append(f'{coordinate} sampling differs')
    if len(set(v for v in va if v is not None)) != len(va):
        errors.append(f'{coordinate} contains duplicates')
    for ds in datasets:
        for role in ['voltage', 'offset', 'current']:
            vals = ds['roles'].get(role, [])
            if len(vals) != len(va) or any(v is None or not math.isfinite(v) for v in vals):
                errors.append(f'{ds.get("label")}: invalid {role}')
        if any(v == 0 for v in ds['roles'].get('current', [])):
            errors.append('zero measurement current')
    return errors


def resistance_at_current(currents, voltages, target, direction, offset=None):
    """Interpolate only one explicitly selected monotonic branch; never extrapolate."""
    if direction not in ('increasing', 'decreasing') or not target or not math.isfinite(target):
        raise ValueError('nonzero current_a and direction increasing/decreasing are required')
    offset = offset if offset is not None else [0.] * len(currents)
    if len(currents)!=len(voltages) or len(currents)!=len(offset):
        raise ValueError('IV current, voltage and offset lengths differ')
    hits = []
    for i in range(len(currents)-1):
        x, y = currents[i:i+2]
        values=(x,y,voltages[i],voltages[i+1],offset[i],offset[i+1])
        if any(v is None or not math.isfinite(v) for v in values) or x == y:
            continue
        if (y > x) != (direction == 'increasing'):
            continue
        if min(x,y) <= target <= max(x,y):
            fraction = (target-x)/(y-x)
            v0,v1 = voltages[i]-offset[i], voltages[i+1]-offset[i+1]
            hits.append((v0+(v1-v0)*fraction)/target)
    # Adjacent intervals can both hit a vertex, but separate sweeps are ambiguous.
    if not hits or max(hits)-min(hits) > max(1e-12, abs(hits[0])*1e-9):
        raise ValueError('target outside branch, or multiple sweeps disagree')
    return sum(hits)/len(hits)


def split_iv_file(path, fmt=None):
    """Find full mirror sweeps; retain physical source lines, report incomplete parts."""
    from .dataio import read_table_ex
    header, cols, info = read_table_ex(path, fmt or {})
    currents = cols[header.index('current (A)')]
    temps = cols[header.index('Temp (K)')]
    cuts=[0]
    for i in range(1,len(currents)):
        if info['segment_ids'][i]!=info['segment_ids'][i-1] or (
                temps[i] is not None and temps[i-1] is not None and abs(temps[i]-temps[i-1])>.5):
            cuts.append(i)
    cuts.append(len(currents))
    ranges, skipped = [], []
    for lo,stop in zip(cuts,cuts[1:]):
        start=lo; sign=0
        intervals=[]
        for i in range(lo+1,stop):
            if currents[i] is None or currents[i-1] is None:
                continue
            delta=currents[i]-currents[i-1]
            new=1 if delta>1e-12 else -1 if delta< -1e-12 else 0
            if new==1 and sign==-1:
                next_start=i-1
                duplicate=i>=lo+2 and currents[i-2]==currents[i-1]
                intervals.append((start,next_start-1 if duplicate else next_start))
                start=next_start
            if new:
                sign=new
        intervals.append((start,stop-1))
        for a,b in intervals:
            x=currents[a:b+1];t=temps[a:b+1];n=len(x);h=(n-1)//2
            reason=None
            if n<5 or n%2==0 or any(v is None for v in x+t):
                reason='incomplete or missing samples'
            elif max(t)-min(t)>.5:
                reason='temperature is not stable within sweep'
            elif any(x[i+1]<=x[i] for i in range(h)) or any(x[i+1]>=x[i] for i in range(h,n-1)):
                reason='not one increasing/decreasing mirror sweep'
            elif any(not math.isclose(x[i],x[n-1-i],abs_tol=1e-12) for i in range(h+1)):
                reason='mirror endpoints/sample grid disagree'
            record=dict(line_range=[info['source_lines'][a],info['source_lines'][b]],rows=n,
                        temperature_k=sum(t)/n if None not in t and n else None)
            if reason:
                record['reason']=reason;skipped.append(record)
            else:
                ranges.append(record)
    return ranges,skipped


def origin_derivative(y, x):
    """Independent mirror of Origin's average-of-adjacent-slopes method (smooth=0)."""
    if len(x)!=len(y) or len(x)<3:
        raise ValueError('differentiate requires at least 3 aligned samples')
    slopes=[]
    for i in range(len(x)-1):
        slopes.append(None if None in (x[i],x[i+1],y[i],y[i+1]) or x[i+1]==x[i]
                      else (y[i+1]-y[i])/(x[i+1]-x[i]))
    return [slopes[0]]+[None if None in (a,b) else (a+b)/2 for a,b in zip(slopes,slopes[1:])]+[slopes[-1]]


def sg_derivative(y, x, window=21):
    """Independent quadratic SG first derivative, uniform X only; interior validation."""
    if window<5 or window%2!=1 or len(x)<window or len(x)!=len(y):
        raise ValueError('SG requires odd window>=5 and enough aligned samples')
    if any(v is None or not math.isfinite(v) for v in x+y):
        raise ValueError('SG input contains missing/nonfinite values')
    dx=(x[-1]-x[0])/(len(x)-1)
    if not dx or any(not math.isclose(b-a,dx,rel_tol=1e-6,abs_tol=1e-12) for a,b in zip(x,x[1:])):
        raise ValueError('SG smoothing requires uniformly spaced X; no implicit interpolation')
    h=window//2;den=sum(j*j for j in range(-h,h+1))*dx
    result=[None]*len(x)
    for i in range(h,len(x)-h):
        result[i]=sum(j*y[i+j] for j in range(-h,h+1))/den
    return result
