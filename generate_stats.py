"""Calculs de Spolbordle sur les lignes de generate_ics, sans accès réseau."""
import json
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent
HOME_ARENAS = ["CAMILLIEN-HOUDE", "FRANCIS-BOUILLON", "MONT-ROYAL", "ST-LOUIS", "CLÉMENT-JETTÉ"]
FIRST, LAST = "2026-07-01", "2027-06-30"
MIDNIGHT = 1440
FIRST_ICE = 360
HORS_CONCOURS = re.compile(r"\bhors[\s\-‐‑–—]+concours\b", re.I)


def plain(text: str) -> str:
    """Minuscules sans accents : « Décembre » -> « decembre »."""
    return unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().lower().strip()


def arena_key(name: str) -> str:
    """Nom d'aréna comparable : « Clement Jette » et « CLÉMENT-JETTÉ » donnent « clementjette »."""
    return re.sub(r"[^a-z0-9]", "", plain(name))


def minutes(time_str: str) -> int:
    hours, mins = time_str.split(":")
    return int(hours) * 60 + int(mins)


def row_span(r: Dict) -> tuple:
    s, e = minutes(r["Heure_debut"]), minutes(r["Heure_fin"])
    return s, e if e > s else e + 24 * 60


def is_game(r: Dict) -> bool:
    return bool(r["No_match"]) or bool(re.match(r"^(vs|@)\s", r["Commentaire"], re.IGNORECASE))


def is_proposal(r: Dict) -> bool:
    """Ligne d'une proposition d'horaire pas encore confirmée. Avec un numéro de match, la ligue
    l'a publiée : ce n'est plus une proposition, même si Note_privee le dit encore (comme les calendriers)."""
    return "PROPOSITION" in r.get("Note_privee", "").upper() and not r["No_match"]


def half_ice_column(names) -> Optional[str]:
    """Nom de la case Glace partagée, y compris l'ancien en-tête demi-glace."""
    for name in names:
        if isinstance(name, str) and re.sub(r"[\s_-]+", "", name.lower()) in (
                "demiglace", "glacepartagée", "glacepartagee"):
            return name
    return None


def is_half_ice(r: Dict) -> bool:
    col = half_ice_column(r)
    return bool(col) and str(r[col]).strip().upper() in ("TRUE", "VRAI")


def free_hockey(row: Dict) -> bool:
    return bool(re.fullmatch(r"hockey[\s-]+libre", row.get("Commentaire", "").strip(), re.I))


def shared_slots(rows):
    """Créneaux identiques et isolés. Les matchs et chevauchements partiels restent à vérifier.
    Même règle dans les deux dépôts autonomes (validate_spordle et generate_stats)."""
    places = defaultdict(lambda: defaultdict(list))
    for row in rows:
        if not all(row.get(k) for k in ("Date", "Arena", "Heure_debut", "Heure_fin")):
            continue
        if not row.get("Affectation") and not row.get("No_match"):
            continue
        try:
            span = row_span(row)
        except ValueError:
            continue
        places[row["Date"], row["Arena"]][span].append(row)
    for slots in places.values():
        for (start, end), group in slots.items():
            if len(group) < 2 or len({r.get("Affectation") for r in group}) != len(group):
                continue
            if any(s < end and start < e and (s, e) != (start, end) for s, e in slots):
                continue
            if any(not r.get("Affectation") or r.get("No_match") or
                   str(r.get("Tournoi", "")).upper() in ("TRUE", "VRAI") for r in group):
                continue
            if all(free_hockey(r) for r in group) or all(
                    re.match(r"^(?:M\d+F?(?:-|$)|SENIOR$|GARDIENS-)", r["Affectation"], re.I)
                    and r.get("Commentaire", "").strip().lower() in ("", "pratique", "demi-glace", "glace partagée")
                    for r in group):
                yield group


def shares_ice(r: Dict) -> bool:
    """Pour les chevauchements, un match M9 ou M9F se joue en demi-glace."""
    return is_half_ice(r) or (bool(re.match(r"^M9F?(?:-|$)", r["Affectation"], re.I)) and is_game(r))


def tokens(name: str) -> Set[str]:
    """Mots d'un nom, sans accents ni points : « JETS P.A.T. » et « JETS PAT », « PANTHERS N.D.G. » et « PANTHERS N.D.G »
    ont les mêmes."""
    name = unicodedata.normalize("NFKD", name or "").encode("ascii", "ignore").decode().upper().replace(".", "")
    return {t for t in re.split(r"[^A-Z0-9]+", name) if t}


def names_team(name: str, affectation: str) -> bool:
    """Le nom d'un commentaire désigne l'équipe : « Gladiateurs » → M9-B-GLADIATEURS, « Éclairs » → M9-C-ECLAIRS,
    « Faucons JSH » → M11-A-FAUCONS."""
    # « LOUPS JSH (HORS-CONCOURS) » désigne la même équipe que « LOUPS JSH ».
    words = tokens(HORS_CONCOURS.sub(" ", name)) - {"JSH"}
    return bool(words) and words <= tokens(affectation)


def same_internal_game(a: Dict, b: Dict) -> bool:
    """Les deux lignes d'un même match JSH contre JSH : le même numéro ; sans numéro, la même glace aux mêmes heures, une
    ligne « vs X » et une « @ Y », où X est l'équipe de l'autre ligne et Y la sienne. Deux matchs JSH contre JSH en
    demi-glace à la même heure (quatre lignes) se départagent ainsi par les noms."""
    if a["No_match"] or b["No_match"]:  # numéro propre à chaque ligue : le même jour, sur la même glace
        return bool(a["No_match"]) and a["No_match"] == b["No_match"] and (a["Date"], a["Arena"]) == (b["Date"], b["Arena"])
    if (a["Date"], a["Arena"], row_span(a)) != (b["Date"], b["Arena"], row_span(b)) or not (a["Affectation"] and b["Affectation"]):
        return False
    ma = re.match(r"^(vs|@)\s+(.+)$", a["Commentaire"].strip(), re.IGNORECASE)
    mb = re.match(r"^(vs|@)\s+(.+)$", b["Commentaire"].strip(), re.IGNORECASE)
    return bool(ma and mb) and ma.group(1).lower() != mb.group(1).lower() \
        and names_team(ma.group(2), b["Affectation"]) and names_team(mb.group(2), a["Affectation"])


def half_ice_activities(rows: List[Dict]) -> List[list]:
    """Les activités de lignes cochées demi-glace d'une même aréna un même jour, [début, fin, lignes] : une pratique, ou
    un match (ses deux lignes s'il est JSH contre JSH, same_internal_game)."""
    activities = []
    for r in sorted(rows, key=row_span):
        same = next((act for act in activities if any(same_internal_game(r, o) for o in act[2])), None)
        if same:
            same[2].append(r)
        else:
            activities.append([*row_span(r), [r]])
    return activities


def ice_shares(rows: List[Dict]) -> Dict[int, int]:
    """Numéro de ligne (_ligne) de chaque ligne cochée demi-glace -> nombre d'activités en demi-glace sur la glace en même
    temps qu'elle, la sienne comprise, au plus fort de ses heures (share_label en fait « demi-glace » ou « glace
    partagée »). Toutes les lignes comptent, même celles cochées Exclure_validation."""
    by_place = defaultdict(list)
    for r in rows:
        if is_half_ice(r) and r["Affectation"] and r["Heure_debut"] and r["Heure_fin"]:
            by_place[(r["Date"], r["Arena"])].append(r)
    shares = {}
    for place_rows in by_place.values():
        activities = half_ice_activities(place_rows)
        for start, end, act_rows in activities:
            moments = {start} | {other[0] for other in activities if start < other[0] < end}
            n = max(sum(1 for other in activities if other[0] <= t < other[1]) for t in moments)
            for r in act_rows:
                shares[r["_ligne"]] = n
    return shares


def participants(affectation: str, teams: Set[str]) -> Set[str]:
    """Équipes concernées par une ligne du CSV (une pratique de niveau concerne ses sous-équipes)."""
    if not affectation:
        return set()
    if affectation in teams:
        return {affectation}
    m = re.match(r"^POWERSKATING-(.+)$", affectation)
    if m:
        return {t for t in teams if t == m.group(1) or t.startswith(m.group(1) + "-")}
    m = re.match(r"^(M\d+F?-AA)-GR\d+$", affectation)
    if m:
        return {t for t in teams if t.startswith(m.group(1))}
    if re.match(r"^M\d+F?-[A-D]$", affectation):  # niveau : M13-A -> M13-A-PHENIX, M13-A-FAUCONS
        return {t for t in teams if t.startswith(affectation + "-")} or {affectation}
    if re.match(r"^M\d+F?$", affectation):  # groupe d'âge : M22 -> M22-C, M22-D (sans les AA)
        return {t for t in teams if re.match(rf"^{affectation}-[A-D](-|$)", t)} or {affectation}
    return {affectation}


def is_powerskating(row):
    return any(re.search(r"power[\s-]*skating", row[key], re.I)
               for key in ("Affectation", "Commentaire"))


def row_times(r):
    try:
        start, end = row_span(r)
    except ValueError:
        return None
    return start, MIDNIGHT if end == MIDNIGHT - 1 else end


OURS = {arena_key(name): name for name in HOME_ARENAS}
OURS["saintlouis"] = OURS["stlouis"]
HOME_RINKS = {"stlouis", "saintlouis", "camillienhoude", "montroyal", "francisbouillon"}
HOME, AWAY = "À domicile", "À l’extérieur"
CJ_HOURS = {3: (20 * 60, MIDNIGHT), 5: (16 * 60, 22 * 60)}
DONAT_TRANSFER = re.compile(r"^(?:pris[e]? par|donne[e]? a|cede[e]? a|reserve[e]? pour) (?:st|saint)[ -]donat\b")
ICE_FORMAT = re.compile(r"\b(pleine|demi|tiers|quart)(?:[ -]+de)?[ -]+glace\b", re.I)
ICE_PARTS = {"pleine": 1, "demi": 2, "tiers": 3, "quart": 4}


def season_teams(rows: List[Dict], registered: Set[str]) -> Set[str]:
    """Retire les codes collectifs que participants traiterait sinon comme des équipes individuelles."""
    codes = {r["Affectation"] for r in rows if r["Affectation"]}
    parents = set()
    for code in codes:
        m = re.fullmatch(r"(M\d+F?)-([A-D])(?:-(.+))?", code)
        if m:
            parents.add(m[1])
            if m[3]:
                parents.add(f"{m[1]}-{m[2]}")
    # Deux équipes inscrites peuvent partager un préfixe (M15F-B et M15F-B-VILLERAY).
    return codes - (parents - registered)


def donated_slots(rows: List[Dict]) -> Dict:
    """Les cessions à Clément-Jetté ont leur propre ligne, souvent sans équipe."""
    slots = {}
    for r in rows:
        if arena_key(r["Arena"]) != "clementjette":
            continue
        if any(DONAT_TRANSFER.match(plain(r.get(col, ""))) for col in ("Commentaire", "Note_privee")):
            times = row_times(r)
            if times:
                slots.setdefault(r["Date"], []).append(times)
    return slots


def at_home(r: Dict, day: date, times: tuple, donated: Dict) -> bool:
    """Un match à domicile exige aussi que JSH soit l'équipe qui reçoit."""
    if is_game(r) and not re.match(r"^vs\s", r["Commentaire"], re.I):
        return False
    rink = arena_key(r["Arena"])
    if rink != "clementjette":
        return rink in HOME_RINKS
    window = CJ_HOURS.get(day.weekday())
    start, end = times
    return bool(window and window[0] <= start and end <= window[1]
                and not any(start < b and end > a for a, b in donated.get(r["Date"], ())))


def activities(rows: List[Dict], first: date, last: date) -> List[Dict]:
    """Matchs et pratiques d'équipe du premier au dernier jour, dans toutes les arénas : équipe (code de la feuille), aréna
    (le nom de nos arénas uniformisé), date, jour, début et fin (minutes), minutes, genre (Matchs ou Pratiques) et, pour
    un match, l'adversaire (« vs Mustangs SO », « @ Laval »). Un match de tournoi garde son genre pour les totaux."""
    found, shared = [], []
    inferred = {id(r): len(group) for group in shared_slots(rows) for r in group}
    low, high = first.isoformat(), last.isoformat()
    donated = donated_slots(rows)
    for r in rows:
        times = row_times(r) if low <= r["Date"] <= high else None
        kind = "Matchs" if is_game(r) else "Pratiques" if not r["Affectation"].startswith("BENEVOLES") else None
        if not times or not kind or not r["Affectation"] or times[0] < FIRST_ICE:
            continue
        day = date.fromisoformat(r["Date"])
        arena = OURS.get(arena_key(r["Arena"]), r["Arena"])
        # Une demi-glace et deux quarts peuvent coexister. La mention écrite prime sur le décompte.
        mention = ICE_FORMAT.search(r["Commentaire"]) if kind == "Pratiques" else None
        parts = 1
        if mention:
            parts = ICE_PARTS[mention[1].lower()]
        elif id(r) in inferred:
            parts = inferred[id(r)]
        elif shares_ice(r):
            parts = None if arena else 2
        if parts != 1 and arena:
            shared.append({**r, "_ligne": len(found), "Arena": arena, half_ice_column(r) or "demi-glace": "TRUE"})
        found.append({"Équipe": r["Affectation"], "Aréna": arena, "date": r["Date"], "parts": parts,
                      "lieu": HOME if at_home(r, day, times, donated) else AWAY,
                      "tournoi": kind == "Matchs" and str(r.get("Tournoi", "")).strip().upper() == "TRUE",
                      "start": times[0], "end": times[1],
                      "minutes": times[1] - times[0], "genre": kind, "contre": r["Commentaire"] if kind == "Matchs" else ""})
    # Avant les filtres, une équipe masquée partage toujours la glace. Un match interne occupe une seule place.
    for index, count in ice_shares(shared).items():
        if found[index]["parts"] is None:
            found[index]["parts"] = max(2, count)
    return found


def team(code: str) -> bool:
    """Une équipe, un niveau ou un groupe (M11-A-FAUCONS, M13-A, M7-MAHG1, SENIOR), pas le hockey libre."""
    return code == "SENIOR" or (bool(re.match(r"M\d+", code)) and "HOCKEYLIBRE" not in code.replace(" ", ""))


def kind(r: Dict) -> str:
    """Genre d'une ligne de nos arénas : joute, equipe (pratique d'équipe), autre (gardiens, powerskating…), attente,
    retourne, libre (glace disponible, pas encore attribuée) ou indisponible.  « EN ATTENTE » passe avant les autres plages
    sans Affectation."""
    c = r["Commentaire"].upper()
    power = is_powerskating(r)  # « Power Skating (facultatif) », « POWERSKATING? »
    if (is_game(r) or (not r["Affectation"] and "HQRM" in c and "BOOK" in c)
            or "PLACE HOLDER" in c):
        return "joute"  # « PLACE HOLDER, ARBITRE AA … » : glace gardée pour une joute AA
    if r["Affectation"]:
        if power:
            return "powerskating"
        return "equipe" if team(r["Affectation"]) else "autre"
    if "EN ATTENTE" in c:
        return "attente"
    if power:
        return "powerskating"
    if "retourn" in plain(c):
        return "retourne"
    if (re.match(r"M\d+", c) or not c or c.startswith(("HQRM-SIMPLE-LETTRE", "DISPONIBLE"))
            or ("POSSIBLE" in c and "IMPOSSIBLE" not in c)):
        return "libre"  # « M15F? » : pour qui elle est prévue ; « FINALEMENT POSSIBLE » : glace redevenue disponible
    return "indisponible"


def split(items):
    """Une minute de glace partagée compte une fois, au prorata des activités."""
    cuts = sorted({t for _, span in items for t in span})
    totals = Counter()
    for start, end in zip(cuts, cuts[1:]):
        active = Counter(k for k, (a, b) in items if a <= start and end <= b)
        for priority in ("joute", "indisponible", "retourne"):
            if active[priority]:
                totals[priority] += end - start
                break
        else:
            used = active["equipe"] + active["autre"] + active["powerskating"]
            if used:
                for k in ("equipe", "autre", "powerskating"):
                    totals[k] += (end - start) * active[k] / used
            elif active["libre"]:
                totals["libre"] += end - start
            elif active["attente"]:
                totals["attente"] += end - start
    return [totals[k] for k in ("attente", "joute", "equipe", "autre", "libre",
                                "retourne", "indisponible", "powerskating")]


def rink_addresses(names, addresses):
    """Donner la même adresse aux glaces d’un site, y compris Jarry E et Jarry Est."""
    sites, result = {}, {}
    for name in sorted(names):
        address = addresses.get(name, "")
        if not address:
            continue
        key = re.sub(r"\b(est|ouest|nord|sud)\b", lambda m: m[1][0], plain(address))
        key = re.sub(r"[\s,.]+", " ", key).strip()
        result[name] = sites.setdefault(key, address)
    return result


def snapshot(rows, groups, addresses):
    """Les reports ont déjà été retirés par generate_ics. Seuls les champs publics sont exportés."""
    rows = [r for r in rows if FIRST <= r["Date"] <= LAST and not is_proposal(r)]
    teams = season_teams(rows, set(groups))
    visible = [r for r in rows if not is_powerskating(r)]
    events = []
    for a in activities(visible, date.fromisoformat(FIRST), date.fromisoformat(LAST)):
        category = "Tournoi" if a["tournoi"] else "Joute" if a["genre"] == "Matchs" else "Pratique"
        opponent = re.fullmatch(r"(?:vs\.?|@)\s+[\wÀ-ÿ ,.’'&()/\-]{1,85}", a["contre"].strip(), re.I)
        events.append([a["date"], a["Aréna"], a["start"], a["end"], a["Équipe"], category,
                       a["parts"], a["lieu"] == HOME, opponent[0] if opponent else ""])
    codes = {e[4] for e in events}
    codes |= {m[1] for code in codes if (m := re.match(r"^(M\d+F?-[A-D])-", code))}
    members = {code: sorted(participants(code, teams) or {code}) for code in sorted(codes)}
    days = defaultdict(list)
    for r in rows:
        arena = OURS.get(arena_key(r["Arena"]))
        span = row_times(r)
        if arena and span:
            days[r["Date"], arena].append((kind(r), span))
    ice = [[day, arena, *split(items)] for (day, arena), items in sorted(days.items())]
    if not events or not ice or not groups:
        raise ValueError("Données de saison incomplètes pour Spolbordle")
    coords = json.loads((ROOT / "arenas_points.json").read_text("utf8"))
    points = {name: coords[name] for name in sorted({e[1] for e in events}) if name in coords}
    return dict(events=sorted(events), ice=ice, members=members, points=points,
                home=HOME_ARENAS, calendarTeams=groups,
                addresses=rink_addresses({e[1] for e in events}, addresses))


def generate(rows, calendars_file, addresses):
    calendars = json.loads(Path(calendars_file).read_text("utf-8-sig"))
    data = snapshot(rows, list(dict.fromkeys(group["name"] for group in calendars["groupes"])), addresses)
    dest = Path("spolbordle/stats.json")
    dest.parent.mkdir(exist_ok=True)
    previous = json.loads(dest.read_text("utf8")) if dest.exists() else {}
    previous.pop("updatedAt", None)
    if previous != data:
        data["updatedAt"] = datetime.now(ZoneInfo("America/Toronto")).isoformat(timespec="seconds")
        temp = dest.with_suffix(".tmp")
        temp.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", "utf8")
        temp.replace(dest)
    print(f"Spolbordle : {len(data['events'])} activités et {len(data['ice'])} jours-arénas.")
