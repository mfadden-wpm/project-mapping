"""Build data.js for the 2027 conference planning site from the BD budget workbooks.

Usage: python3 build_data.py PRACTICE_AREA_BD_BUDGET_2027.xlsx OFFICES_BD_BUDGET_2027.xlsx [--only D26] [--add-attendee "Name"] [--me "Name,Nickname"] > ../data.js

--only limits the site to one or more sheets, matched by the start of the sheet name (e.g. D26 for Miami).
--add-attendee also brings in lines from other sheets whose attendees name that person (case-insensitive);
those sheets are marked partial so the page does not treat their requested budget as fully shown.
--me marks lines whose attendees name any of these (whole words, case-insensitive) so the page can show "my BD".
"""
import json, re, sys, hashlib, datetime
import openpyxl

MONTHS = {m: i + 1 for i, m in enumerate(
    ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'])}

# Conferences budgeted by more than one team, rolled up under one name.
GROUPS = [
    (r'picg academy', 'PICG Academy'),
    (r'picg (london|conference)', 'PICG Conference, London'),
    (r'american concrete institute \(aci\) concrete|aci (spring|fall) convention', 'ACI Concrete Conventions'),
    (r'icri.*(national conference|convention)', 'ICRI Conventions'),
    (r'north american masonry conference', '15th North American Masonry Conference'),
    (r'surety bonding', 'AGC Surety Bonding & Construction Risk Management Conference'),
    (r"nc defense atty", "NC Defense Attorneys / NC-SC Joint Construction Law Conference"),
    (r'\(ccfc\)', 'Community College Facility Coalition (CCFC) Annual Conference'),
    (r'\(pcappa\)', 'PCAPPA Leadership in Educational Facilities'),
    (r'miami reinsurance week', 'Miami Reinsurance Week'),
    (r'^lea annual', 'LEA Annual Conference'),
    (r'lea (bogota|conference bogota)', 'LEA Bogota Claims Seminar'),
    (r'kennedys.*bogota', 'Kennedys Claims Forum, Bogota'),
    (r'kennedys (ql|re/insurance)|miami claims forum', 'Kennedys Re/Insurance Claims Forum, Miami'),
    (r'oec|offshore energy', 'Offshore Energy Conference (OEC), London'),
    (r'construction law ins[a-z]*tute \(cli\)', 'Construction Law Institute (CLI)'),
    (r'^iavm', 'IAVM'),
    (r'aba\)? forum on construction law(?! - regional)|american bar association conference', 'ABA Forum on Construction Law'),
    (r'swiss re jornadas|liberty claim forum mexico', 'Liberty Claim Forum Mexico (ex Swiss Re Jornadas)'),
    (r'chile.?alosi', 'ALOSI Conference, Chile'),
    (r'london (spring|fall) bd trip', 'London BD Trips'),
    (r'lloyds?.*mexico', 'Lloyd\'s Mexico Day'),
    (r'apt\) annual confere|assoc preservation technology annual', 'APT Annual Conference'),
    (r'cxenergy 2027', 'CxEnergy 2027'),
]

CONF_WORDS = re.compile(r'conference|convention|confere|\bconf\b|expo\b|summit|symposi|congress|congreso|forum|seminar|academy|'
                        r'reinsurance week|jornadas|annual meeting|world workplace|tradeshow|claims day|nascc|\bpdc\b|'
                        r'education & training', re.I)
NOT_CONF_CATS = {'Client Meeting', 'Client Entertainment'}


def clean(v):
    if v is None:
        return ''
    if isinstance(v, datetime.datetime):
        return v.strftime('%b %-d, %Y') if v.day != 1 else v.strftime('%B %Y')
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r'\s+', ' ', str(v).replace('&amp;', '&')).strip()


def num(v):
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    if isinstance(v, str):
        s = re.sub(r'[^\d.\-]', '', v)
        try:
            return float(s)
        except ValueError:
            return 0.0
    return 0.0


def timing(raw, dt):
    """Return (month or None, quarter or None) for the first occurrence."""
    if isinstance(dt, datetime.datetime):
        return dt.month, (dt.month - 1) // 3 + 1
    s = raw.lower()
    if 'not posted' in s:
        s = ''
    m = re.search(r'\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b', s)
    sl = re.match(r'\s*(\d{1,2})/\d{1,2}', s)
    month = MONTHS[m.group(1)] if m else (int(sl.group(1)) if sl and 1 <= int(sl.group(1)) <= 12 else None)
    if not m and re.search(r'spril', s):
        month = 4
    q = re.search(r'\bq([1-4])', s)
    quarter = int(q.group(1)) if q else None
    if month:
        quarter = (month - 1) // 3 + 1
    if not month and not quarter:
        for word, qq in (('winter', 1), ('spring', 2), ('summer', 3), ('fall', 4), ('december', 4)):
            if word in s:
                quarter = qq
                break
    # Recurring / year-round entries have no single date.
    if re.search(r'q1\s*-\s*q4|monthly|quarterly|year|various|annual;|multiple|as needed|per year|every', s) and not m:
        return None, None
    return month, quarter


DATE_RE = re.compile(r'\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2})\b(?![,\d\s-]*20(?!27)\d\d)', re.I)
MONTH_RE = re.compile(r'\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b(?!\.?\s+\d{1,2}\b)(?![^()]*20(?!27)\d\d)', re.I)
ONGOING_RE = re.compile(r'monthly|quarterly|annual|semiannual|per year|q1\s*-\s*q[2-4]|various|year round|bi-?monthly|weekly', re.I)


def all_dates(raw):
    """Every month/day the text names for 2027, e.g. a list of meeting dates. Day 0 = month only."""
    out = [(MONTHS[m.group(1).lower()[:3]], int(m.group(2))) for m in DATE_RE.finditer(raw)]
    seen = {mo for mo, _ in out}
    out += [(MONTHS[m.group(1).lower()[:3]], 0) for m in MONTH_RE.finditer(raw) if MONTHS[m.group(1).lower()[:3]] not in seen]
    return sorted(set(out))


def group_of(name):
    for pat, label in GROUPS:
        if re.search(pat, name, re.I):
            return label
    return None


def team_of(ws, title):
    if ws.title.startswith('ED Tech'):
        return 'ED Technical Training', 'practice'
    if not re.match(r'D\d\d', ws.title):
        return title.split('|')[-1].strip().title().replace('-', ' – ').replace(' – ', '-'), 'practice'
    return title.split('|')[-1].strip().replace(' — ', ' · '), 'office'


def main(practice, offices, only=(), add=(), me=()):
    me_re = re.compile(r'\b(' + '|'.join(map(re.escape, me + add)) + r')\b', re.I) if (me or add) else None
    rows, teams = [], []
    for path in (practice, offices):
        wb = openpyxl.load_workbook(path, data_only=True)
        wbv = openpyxl.load_workbook(path)  # raw values for datetime cells
        for ws in wb:
            if ws.title == 'MASTER BUDGET' or ws.title.startswith('D99'):
                continue
            partial = bool(only) and not any(ws.title.startswith(o) for o in only)
            if partial and not add:
                continue
            data = list(ws.iter_rows(values_only=True))
            title = clean(data[0][0])
            team, kind = team_of(ws, title)
            requested = num(data[2][2]) if len(data) > 2 else 0
            leader = clean(data[2][0])
            leader = leader.split(':', 1)[1].strip() if ':' in leader else ''
            hdr = next(i for i, r in enumerate(data) if r[0] and str(r[0]).startswith('Event / Activity'))
            n0 = len(rows)
            for i, r in enumerate(data[hdr + 1:], start=hdr + 2):
                ev = clean(r[0])
                if not ev or ev.lower() in ('office totals',) or ev.startswith('Remaining BD items'):
                    continue
                cat = clean(r[1]).replace('Confrence', 'Conference')
                total = num(r[12])
                when = clean(r[3])
                if not cat and not when and not total:
                    continue  # placeholder line with nothing budgeted
                month, quarter = timing(when, r[3])
                if not month and not quarter and not when:
                    month, quarter = timing(ev, None)  # e.g. "Spring Symposium"
                grp = group_of(ev)
                conf = (grp is not None or cat.startswith('Client Development')
                        or (cat not in NOT_CONF_CATS and bool(CONF_WORDS.search(ev)))
                        or (cat == 'Conference' and quarter is not None))
                if grp == 'London BD Trips':
                    conf = False
                if partial and not any(a.lower() in clean(r[2]).lower() for a in add):
                    continue
                rid = hashlib.sha1(f'{ws.title}|{i}|{ev}'.encode()).hexdigest()[:10]
                rows.append(dict(
                    id=rid, team=team, kind=kind, event=ev, cat=cat or 'Uncategorized',
                    who=clean(r[2]), when=when, month=month, q=quarter, where=clean(r[4]),
                    sector=clean(r[5]), practice=clean(r[6]),
                    cost=[num(r[k]) for k in range(7, 12)], total=total,
                    outcome=clean(r[13]), notes=clean(r[14]), group=grp, conf=conf,
                    dates=all_dates(when), ongoing=bool(ONGOING_RE.search(when)),
                    me=bool(me_re and me_re.search(clean(r[2])))))
            if partial and len(rows) == n0:
                continue
            teams.append(dict(team=team, kind=kind, sheet=ws.title, leader=leader,
                              requested=requested, lines=len(rows) - n0, partial=partial))
    out = dict(built=datetime.date.today().isoformat(), teams=teams, rows=rows, added=list(add), me=list(me + add))
    sys.stdout.write('/* Generated by tools/build_data.py from the 2027 BD budget workbooks. Do not edit by hand. */\n')
    sys.stdout.write('window.CONF_DATA = ')
    json.dump(out, sys.stdout, ensure_ascii=False, separators=(',', ':'))
    sys.stdout.write(';\n')


if __name__ == '__main__':
    args = sys.argv[1:]
    opts = {'--only': (), '--add-attendee': (), '--me': ()}
    for flag in opts:
        while flag in args:
            i = args.index(flag)
            opts[flag] += tuple(x.strip() for x in args[i + 1].split(','))
            del args[i:i + 2]
    main(args[0], args[1], opts['--only'], opts['--add-attendee'], opts['--me'])
