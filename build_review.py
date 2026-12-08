"""Annual review (Quantum "End of Year Performance Review" export) -> REVIEW payload for the Goal Dashboard.

Inputs
  review_xlsx : "<year> End of Year Performance Review*.xlsx"  (sheets Overview, Data, Goals)
  goals_xlsx  : GoalsExport_YYYY-MM-DD.xlsx                      (sheets Goals, Goals and Key Results) - progress, status and key results
  emps_xlsx   : "Danh sach nhan vien*.xlsx" first sheet          (Email, Original Hire Date) - to spot new hires
  heads       : Dept Heads from Dashboard Access.xlsx

Rules
  * Vietnam employees only.
  * SLT = the Dept Head whose name appears in the employee's manager chain (Manager Level 1-6).
    A Dept Head is NOT part of his own team (he sits in "Other"). People under no Dept Head are "Other".
  * Manager = immediate manager (last person of the chain). Only direct reports are counted for a manager.
  * New hire = hired on or after (export date - 2 months): no goals expected.
  * Why no goals (cause): newhire / noadd (performance goal exists, not added to the review) /
    notperf (goals exist, none marked Performance) / none (no goal at all).
  * Manager score columns are matched by position (the export has no manager score columns until managers share),
    so the dashboard keeps working before and after managers start sharing.
"""
import re, datetime
import openpyxl

OTHER = 'Other'


def _sheet(wb, name):
    it = wb[name].iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else '' for h in next(it)]
    return hdr, it


def _s(v):
    if v is None: return ''
    if isinstance(v, datetime.datetime): return v.strftime('%m/%d/%Y')
    if isinstance(v, float) and v == int(v): return str(int(v))
    return str(v).strip()


def _dt(v):
    if isinstance(v, datetime.datetime): return v
    for f in ('%m/%d/%Y %I:%M:%S %p', '%m/%d/%Y', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
        try: return datetime.datetime.strptime(str(v).strip(), f)
        except (ValueError, TypeError): pass
    return None


def _person(x):
    m = re.match(r'^(.*?),\s*(.*?)\s*\((\w+)\)$', str(x or ''))
    return (f'{m.group(2)} {m.group(1)}', m.group(3)) if m else (str(x or '').strip(), '')


def _norm(n): return re.sub(r'\s+', ' ', n.lower()).strip()


def build_review(review_xlsx, goals_xlsx, emps_xlsx, heads):
    wb = openpyxl.load_workbook(review_xlsx, read_only=True, data_only=True)
    ov = {str(r[0]).strip(): r[1] for r in wb['Overview'].iter_rows(values_only=True) if r and r[0]}
    exported = _dt(ov.get('Exported On')) or datetime.datetime.now()
    cut = exported - datetime.timedelta(days=61)                        # about 2 months
    hdr, rows = _sheet(wb, 'Data'); ix = {h: i for i, h in enumerate(hdr)}
    data = [r for r in rows if r and r[ix['Employee ID']] is not None]
    ghdr, grows = _sheet(wb, 'Goals'); gx = {h: i for i, h in enumerate(ghdr)}
    in_review = {}
    for r in grows:
        if r[gx['GoalId']] is None: continue
        in_review.setdefault(_s(r[gx['EmployeeEmployeeId']]), []).append(r)

    # goals export: progress/status/KR by GoalID, and who has (performance) goals at all
    gw = openpyxl.load_workbook(goals_xlsx, read_only=True, data_only=True)
    h2, r2 = _sheet(gw, 'Goals'); g2 = {h: i for i, h in enumerate(h2)}
    meta, owners_all, owners_pg = {}, set(), set()
    for r in r2:
        gid = _s(r[g2['GoalID']]); oid = _s(r[g2['Owner EmployeeId']])
        meta[gid] = r; owners_all.add(oid)
        if _s(r[g2['Performance Goal']]).lower() == 'yes': owners_pg.add(oid)
    h3, r3 = _sheet(gw, 'Goals and Key Results'); g3 = {h: i for i, h in enumerate(h3)}
    krs = {}
    for r in r3:
        if isinstance(r[g3['Key Result']], str) and r[g3['KR Progress']] is not None:
            krs.setdefault(_s(r[g3['GoalID']]), []).append([r[g3['Key Result']].strip(), round(float(r[g3['KR Progress']]), 2)])

    # hire dates (first sheet of the employee list)
    hire = {}
    ew = openpyxl.load_workbook(emps_xlsx, read_only=True, data_only=True)
    eh, er = _sheet(ew, ew.sheetnames[0])
    if 'Email' in eh and 'Original Hire Date' in eh:
        ei, hi = eh.index('Email'), eh.index('Original Hire Date')
        for r in er:
            if r and r[ei]: hire[str(r[ei]).strip().lower()] = _dt(r[hi])

    L = [h for h in hdr if h.startswith('Employee: Manager Level')]
    Es = [h for h in hdr if h.startswith('E - ') and not h.endswith(' - Elaborate')]
    Fe = [h for h in hdr if h.startswith('F - ') and h.endswith(' - Elaborate')]
    Fs = [h for h in hdr if h.startswith('F - ') and not h.endswith(' - Elaborate')]
    if not (len(Es) == 10 and len(Fe) == 10):
        raise SystemExit(f'review export: expected 10 employee questions and 10 manager comments, found {len(Es)} / {len(Fe)}')
    head_by_name = {_norm(h['name']): h['name'] for h in heads}
    head_id = {}
    emps = []
    for r in data:
        if _s(r[ix['Employee: Country']]) != 'Vietnam': continue
        i = _s(r[ix['Employee ID']])
        chain = [_person(r[ix[c]]) for c in L if r[ix[c]]]
        slt = OTHER
        for n, pid in chain:                                           # first Dept Head found above this employee
            if _norm(n) in head_by_name:
                slt = head_by_name[_norm(n)]; head_id.setdefault(slt, pid); break
        email = _s(r[ix['Employee Username']])
        hd = hire.get(email.lower()); nh = bool(hd and hd >= cut)
        gl = []
        for g in in_review.get(i, []):
            gid = _s(g[gx['GoalId']]); m = meta.get(gid)
            md = {}
            if m:
                due = _s(m[g2['Goal Due Date']])
                md = dict(pr=(round(float(m[g2['Progress (%)']]), 1) if m[g2['Progress (%)']] is not None else None),
                          tr=_s(m[g2['Goal Tracking Status']]), st=_s(m[g2['Goal Progress Status']]), due=due[:10], ty=_s(m[g2['Goal Type']]),
                          al=_s(m[g2['Aligned Goal']]), ds=_s(m[g2['Goal Description']])[:600], cc=_s(m[g2['Check-in Count']]),
                          lc=_s(m[g2['Last Check-in Date']])[:10], krs=krs.get(gid, []))
            gl.append([_s(g[gx['GoalName']]), _s(g[gx['EmployeeResponseValue']]), _s(g[gx['EmployeeResponseText']]),
                       _s(g[gx['FacilitatorResponseValue']]), _s(g[gx['FacilitatorResponseText']]), md])
        cause = '' if gl else ('newhire' if nh else ('noadd' if i in owners_pg else ('notperf' if i in owners_all else 'none')))
        status = _s(r[ix['Employee Status']])
        qa = []
        if status != 'Not Started':
            for k in range(10):
                qa.append([Es[k][4:], _s(r[ix[Es[k]]]), _s(r[ix[Es[k] + ' - Elaborate']]),
                           _s(r[ix[Fs[k]]]) if k < len(Fs) else '', _s(r[ix[Fe[k]]])])
        mgr = chain[-1] if chain else ('', '')
        emps.append(dict(id=i, n=f"{_s(r[ix['Employee FirstName']])} {_s(r[ix['Employee LastName']])}".strip(), e=email,
                         j=_s(r[ix['Employee: Job Title']]), dp=_s(r[ix['Employee: Department']]),
                         im=mgr[0] or _s(r[ix['Employee: Immediate Manager']]), mi=mgr[1], slt=slt,
                         s=status, fs=_s(r[ix['Facilitator Status']]) or 'Not Started', sd=_s(r[ix['Employee Shared Date']])[:10],
                         hd=(hd.strftime('%Y-%m-%d') if hd else ''), nh=nh, ng=len(gl), cause=cause,
                         rt=_s(r[ix['Employee Rating']]), gl=gl, qa=qa))
    # a Dept Head is not in his own team: his own record already resolved to OTHER (he is above himself in no chain)
    meta_out = dict(cycle=_s(ov.get('Cycle Name')), launch=_s(ov.get('Cycle Launch Date')), close=_s(ov.get('Cycle Closed Date')),
                    exported=_s(ov.get('Exported On')), cut=cut.strftime('%Y-%m-%d'), slt=[h['name'] for h in heads], sltid=head_id)
    return meta_out, emps
