import csv
import json
import os
import pandas as pd
from datetime import datetime, timedelta
from typing import Dict, List, Optional
import re
import unicodedata

import generate_stats

def clean_text_for_ics(text: str) -> str:
    """Nettoie un champ TEXT pour l'inclure dans un ICS (RFC 5545 §3.3.11)"""
    if not text:
        return ""

    text = str(text)

    # Normaliser les fins de ligne (toujours \n)
    text = text.replace("\r\n", "\n").replace("\r", "\n")

    # Échapper les caractères spéciaux autorisés
    text = (
        text.replace("\\", "\\\\")  # backslash
            .replace("\n", "\\n")   # retour ligne
            .replace(";", "\\;")    # point-virgule
            .replace(",", "\\,")    # virgule
    )

    return text.strip()

def load_arena_addresses(filename: str) -> Dict[str, str]:
    """Charge le mapping arena -> adresse depuis le fichier CSV"""
    arena_map = {}
    
    try:
        df = pd.read_csv(filename, encoding='utf-8', sep=None, engine='python')
        df.columns = df.columns.str.strip()
        df = df.fillna('').astype(str)
        for col in df.columns:
            df[col] = df[col].str.strip()
        
        arena_col = None
        address_col = None
        
        for col in df.columns:
            col_lower = col.lower()
            if col_lower in ['arena', 'arene']:
                arena_col = col
            elif col_lower in ['adresse', 'address']:
                address_col = col
        
        if not arena_col or not address_col:
            print(f"📋 Colonnes disponibles: {list(df.columns)}")
            if not arena_col:
                print("⚠️ Colonne 'arena/arene' non trouvée")
            if not address_col:
                print("⚠️ Colonne 'adresse/address' non trouvée")
        
        if arena_col and address_col:
            for index, row in df.iterrows():
                arena_name = row[arena_col]
                address = row[address_col]
                if arena_name and address:
                    arena_map[arena_name] = address
        
        print(f"✅ {len(arena_map)} adresses chargées:")
        for arena, addr in arena_map.items():
            print(f"  📍 {arena} → {addr}")
            
    except Exception as e:
        print(f"❌ Erreur chargement adresses: {e}")
    
    return arena_map

def load_team_names(filename: str) -> Dict[str, str]:
    """Charge le nom affiché de chaque équipe (colonnes id et nom de l'onglet des équipes)"""
    try:
        df = pd.read_csv(filename, encoding='utf-8', dtype=str, keep_default_na=False)
        names = {}
        for _, row in df.iterrows():
            if row['id'].strip() and row['nom'].strip():
                names[row['id'].strip()] = row['nom'].strip()
        print(f"✅ {len(names)} noms d'équipes chargés")
        return names
    except Exception as e:
        print(f"❌ Erreur chargement noms d'équipes: {e}")
        return {}

def load_published_arenas(filename: str):
    """Noms de fichier des arénas publiées (liste « arenas » de calendars.json), ou None si illisible"""
    try:
        with open(filename, encoding='utf-8') as f:
            published = {arena['fileName'] for arena in json.load(f).get('arenas', [])}
        print(f"✅ {len(published)} arénas publiées dans {filename}")
        return published
    except Exception as e:
        print(f"❌ Erreur lecture {filename}, tous les calendriers d'arénas seront créés: {e}")
        return None

def create_notice_event(group: str, date_str: str, title: str, text: str = "", link: str = "") -> str:
    """Avis d'une journée entière, sans heure ni aréna pour qu'il ne passe pas pour une pratique"""
    day = parse_date_iso(date_str)
    if not day:
        return ""
    start, end = day.strftime('%Y%m%d'), (day + timedelta(days=1)).strftime('%Y%m%d')
    safe_group = re.sub(r'[^\w-]', '_', group.lower())
    lines = ["BEGIN:VEVENT",
             f"UID:avis-{safe_group}-{start}@calendar.local",
             f"DTSTART;VALUE=DATE:{start}",
             f"DTEND;VALUE=DATE:{end}",
             f"SUMMARY:{clean_text_for_ics(title)}",
             f"DESCRIPTION:{clean_text_for_ics(chr(10).join(p for p in (text, link) if p))}"]
    if link:
        lines.append(f"URL:{link}")
    lines += ["TRANSP:TRANSPARENT", "STATUS:CONFIRMED", "END:VEVENT"]
    return "\n".join(lines)

def load_notices(filename: str) -> Dict[str, List[str]]:
    """Avis de la liste « avis » de calendars.json, par groupe : un événement à chaque date de l'avis.

    Quand un groupe est remplacé (M9-GR1 par les équipes M9), les familles abonnées à son ancien calendrier ne
    reviennent pas sur la page des calendriers : l'avis, dans ce calendrier, leur dit de s'abonner au nouveau.
    Le calendrier d'un groupe qui n'a plus aucune ligne dans la feuille est quand même écrit, avec ses avis."""
    try:
        with open(filename, encoding='utf-8') as f:
            notices = json.load(f).get('avis', [])
        events = {}
        for notice in notices:
            for group in notice['groupes']:
                for date_str in notice['dates']:
                    event = create_notice_event(group, date_str, notice['titre'], notice.get('texte', ''),
                                                notice.get('lien', ''))
                    if event:
                        events.setdefault(group, []).append(event)
    except Exception as e:
        print(f"❌ Erreur lecture des avis de {filename}, aucun avis ajouté: {e}")
        return {}
    if events:
        print(f"📣 Avis ajoutés: {', '.join(f'{g} ({len(e)})' for g, e in sorted(events.items()))}")
    return events

def parse_date_iso(date_str):
    """Parse une date au format ISO YYYY-MM-DD ou DD/MM/YYYY"""
    try:
        if '-' in date_str and len(date_str.strip()) == 10:
            year, month, day = map(int, date_str.strip().split('-'))
            return datetime(year, month, day)
        elif '/' in date_str:
            day, month, year = map(int, date_str.strip().split('/'))
            return datetime(year, month, day)
    except (ValueError, IndexError):
        pass
    
    print(f"Attention: impossible de parser la date '{date_str}'")
    return None

def parse_time(time_str: str) -> tuple:
    """Parse l'heure et retourne (heures, minutes)"""
    if not time_str:
        return (0, 0)
    
    time_str = str(time_str).strip()
    
    try:
        if ':' in time_str:
            parts = time_str.split(':')
            hours = int(parts[0])
            minutes = int(parts[1])
            return (hours, minutes)
        elif 'h' in time_str.lower():
            parts = time_str.lower().split('h')
            hours = int(parts[0])
            minutes = int(parts[1]) if parts[1] else 0
            return (hours, minutes)
        else:
            return (int(time_str), 0)
    except:
        print(f"❌ Heure non reconnue: '{time_str}'")
        return (0, 0)
    
def sort_events_by_datetime(events: List[str]) -> List[str]:
    """Trie les événements ICS par date/heure de début"""
    def get_start_datetime(event: str) -> datetime:
        for line in event.split('\n'):
            if line.startswith('DTSTART'):
                dt_str = line.split(':', 1)[1].strip()
                return datetime.strptime(dt_str, '%Y%m%d' if len(dt_str) == 8 else '%Y%m%dT%H%M%S')  # avis : une date seule
        return datetime.min
    
    return sorted(events, key=get_start_datetime)    

def get_group_name(affectation: str) -> str:
    """Retourne le nom du groupe selon l'affectation"""
    if not affectation or affectation.strip() == '':
        return "Non affecté"
    return affectation.strip()

def match_tournoi_externe(row: Dict) -> bool:
    """Match d'un tournoi organisé par JSH entre deux équipes de l'extérieur : sans Affectation, avec un numéro
    de match et la case Tournoi cochée. Il va seulement dans le calendrier de son aréna, titré par son commentaire,
    écrit comme ceux de nos équipes (« M11-BB ATTACK H.S.O. vs TEAL GRIZZLIES C.H.A. (TOURNOI …) »)."""
    return (not row.get('Affectation', '').strip() and row.get('Tournoi', '').strip().upper() == 'TRUE'
            and bool(row.get('No_match', '').strip()))

def is_half_ice(row: Dict) -> bool:
    """Demi-glace : case cochée dans la colonne « demi-glace » de la feuille (Demi_glace… aussi), ou l'ancienne façon,
    le commentaire « demi-glace »."""
    return (generate_stats.is_half_ice(row) or
            row.get('Commentaire', '').strip().lower() in ('demi-glace', 'glace partagée'))

PARTENAIRES_DEPUIS = datetime(2026, 12, 1)  # les demi-glaces passées gardent « Pratique (demi-glace) » sans les partenaires

def share_label(n: int) -> str:
    """Ce qu'on écrit d'une activité en demi-glace quand n activités occupent la glace en même temps (count_ice_shares) :
    « demi-glace » jusqu'à deux (une case cochée seule aussi), « glace partagée » au-delà (M7 et M9)."""
    return 'demi-glace' if n <= 2 else 'glace partagée'

def row_minutes(row: Dict) -> Optional[tuple]:
    """(début, fin) en minutes depuis minuit, une fin après minuit comptée le lendemain ; None sans heures."""
    if not (row.get('Heure_debut', '').strip() and row.get('Heure_fin', '').strip()):
        return None
    (sh, sm), (eh, em) = parse_time(row['Heure_debut']), parse_time(row['Heure_fin'])
    start, end = sh * 60 + sm, eh * 60 + em
    return start, end if end > start else end + 24 * 60

def count_ice_shares(rows: List[Dict]) -> List[Dict]:
    """Une ligne cochée ou un partage déduit reçoit _partage : le nombre d'activités en demi-glace sur la même glace en
    même temps qu'elle, la sienne comprise, au plus fort de ses heures. 2 : demi-glace ; en M7 et M9, jusqu'à 4 (glace
    partagée). Un match JSH contre JSH compte une fois : name_internal_opponents, appelée avant, marque sa ligne
    visiteuse _visiteur_interne. Elle reçoit aussi _partenaires : les affectations des autres activités sur la même
    glace qui chevauchent ses heures, case demi-glace cochée ou non (un match sur l'autre moitié pendant la pratique
    des gardiens), dans l'ordre de la feuille."""
    # Une déduction ne modifie ni la feuille ni les lignes utilisées pour les statistiques.
    since = PARTENAIRES_DEPUIS.date().isoformat()
    inferred = {id(r) for group in generate_stats.shared_slots(rows) if group[0]['Date'] >= since for r in group}
    places, everyone = {}, {}
    for i, row in enumerate(rows):
        span = row_minutes(row)
        if span and row.get('Affectation', '').strip():
            everyone.setdefault((row.get('Date'), row.get('Arena')), []).append((i, span))
            # Le hockey libre réunit uniquement les groupes inscrits à la même séance.
            if id(row) in inferred or (is_half_ice(row) and not generate_stats.free_hockey(row)):
                places.setdefault((row.get('Date'), row.get('Arena')), []).append((i, span))
    rows = list(rows)
    for place, members in places.items():
        activities = [span for i, span in members if not rows[i].get('_visiteur_interne')]
        for i, (start, end) in members:
            moments = {start} | {s for s, _ in activities if start < s < end}
            partners = list(dict.fromkeys(
                rows[j]['Affectation'].strip() for j, (s, e) in everyone[place]
                if j != i and s < end and start < e and rows[j]['Affectation'].strip() != rows[i]['Affectation'].strip()))
            rows[i] = {**rows[i], '_partage': max(sum(1 for s, e in activities if s <= t < e) for t in moments),
                       '_partenaires': partners}
    return rows

def create_ics_event(row: Dict, arena_addresses: Dict[str, str], arena_mode: bool = False,
                     team_names: Dict[str, str] = None) -> str:
    """Crée un événement ICS à partir d'une ligne du CSV.

    Le titre d'une joute (Commentaire « vs … » ou « @ … ») commence par 🏒, celui d'un tournoi
    (colonne Tournoi cochée) par 🏆 et celui du power skating par ⛸️. Un événement sans description
    est décrit « Pratique » (« Power skating » au besoin), et une demi-glace (is_half_ice) « Pratique (demi-glace) »,
    ou « (glace partagée) » au-delà de deux activités sur la glace (_partage, count_ice_shares), suivi des groupes
    qui partagent la glace (« Pratique (demi-glace avec M11-A Phénix JSH) », _partenaires) à partir du
    PARTENAIRES_DEPUIS.

    arena_mode : calendrier d'une aréna. Le titre donne le nom de l'équipe (team_names, sinon le code
    d'affectation), sans l'aréna, et pour une joute l'adversaire, qui n'est alors plus dans la
    description. Calendrier d'équipe : le titre garde le code d'affectation et l'aréna, et la
    description d'une joute donne « équipe vs adversaire · Match #… ».

    _groupes (calendrier d'aréna) : activité commune à plusieurs groupes, voir merge_shared_activities.
    Le titre est le commentaire et la description la liste des groupes.

    Sans affectation (calendrier d'aréna, voir match_tournoi_externe) : le titre est le commentaire."""

    date_obj = parse_date_iso(row.get('Date', ''))
    if not date_obj:
        return ""
    
    start_h, start_m = parse_time(row.get('Heure_debut', ''))
    end_h, end_m = parse_time(row.get('Heure_fin', ''))
    
    start_dt = date_obj.replace(hour=start_h, minute=start_m)
    end_dt = date_obj.replace(hour=end_h, minute=end_m)
    
    start_ics = start_dt.strftime('%Y%m%dT%H%M%S')
    end_ics = end_dt.strftime('%Y%m%dT%H%M%S')
    
    affectation = row.get('Affectation', '').strip()
    arena = row.get('Arena', '')
    
    affectation_for_uid = affectation if affectation else "non_affecte"
    safe_affectation = affectation_for_uid.replace('&', '_')
    safe_affectation = re.sub(r'[^\w-]', '_', safe_affectation.lower())
    arena_for_uid = arena.replace('&', '_') if arena else "no_arena"
    arena_for_uid = re.sub(r'[^\w-]', '_', arena_for_uid.lower())
    
    uid = f"{safe_affectation}-{arena_for_uid}-{start_ics}@calendar.local"

    commentaire = row.get('Commentaire', '').strip()
    joute = re.match(r'(vs|@) ', commentaire) is not None
    power_skating = not joute and (affectation.upper().startswith('POWERSKATING')
                                   or re.search(r'power\s*skating', commentaire, re.IGNORECASE) is not None)
    team_name = (team_names or {}).get(affectation, affectation)

    if not affectation:
        title = clean_text_for_ics(commentaire) if arena_mode and commentaire else "Non affecté"
    elif arena_mode:
        title = clean_text_for_ics(team_name)
    else:
        title = clean_text_for_ics(affectation)

    if joute and arena_mode:
        title += f" {clean_text_for_ics(commentaire)}"
    elif arena and not arena_mode:
        title += f" ({arena})"

    groupes = row.get('_groupes')
    if groupes:
        activity_for_uid = re.sub(r'[^\w-]', '_', commentaire.lower())
        uid = f"groupes-{activity_for_uid}-{arena_for_uid}-{start_ics}@calendar.local"
        title = clean_text_for_ics(commentaire)

    location_parts = []
    if arena:
        location_parts.append(arena)
        if arena in arena_addresses:
            location_parts.append(arena_addresses[arena])
        else:
            for arena_key, address in arena_addresses.items():
                if arena.lower() in arena_key.lower() or arena_key.lower() in arena.lower():
                    location_parts.append(address)
                    print(f"🎯 Correspondance partielle: {arena} → {arena_key}")
                    break
            else:
                print(f"⚠️  Pas d'adresse pour: {arena}")
    
    location = clean_text_for_ics(", ".join(location_parts))
    
    desc_parts = []
    no_match = row.get('No_match', '').strip()
    if no_match:
        try:
            no_match_int = int(float(no_match))
            desc_parts.append(f"Match #{no_match_int}")
        except (ValueError, TypeError):
            desc_parts.append(f"Match #{no_match}")

    if commentaire and not joute and affectation and commentaire.lower() not in ('demi-glace', 'glace partagée'):  # sans affectation, le commentaire est déjà le titre
        desc_parts.append(commentaire)
    if joute and not arena_mode:
        desc_parts = [" · ".join([f"{team_name} {commentaire}"] + desc_parts)]
    photos = (not arena_mode and affectation and not joute and not power_skating
              and row.get('Tournoi', '').strip().upper() != 'TRUE'
              and str(row.get('Photos', '')).strip().upper() in ('TRUE', 'VRAI'))
    if photos:
        title = f"📸 {title}"
        if commentaire.lower() == 'pratique':
            desc_parts.pop()
        desc_parts.insert(0, "Photos et pratique" + (" —" if desc_parts else ""))
    if not desc_parts and affectation and not joute:
        desc_parts.append("Power skating" if power_skating else "Pratique")
    if desc_parts and affectation and not joute and not no_match and (is_half_ice(row) or row.get("_partage")):
        partners = [(team_names or {}).get(p, p) for p in row.get('_partenaires', [])] \
            if date_obj >= PARTENAIRES_DEPUIS else []
        avec = f" avec {', '.join(partners)}" if partners else ""
        if generate_stats.free_hockey(row):
            if partners:
                desc_parts[-1] += f" ({avec.strip()})"
        else:
            desc_parts[-1] += f" ({share_label(row.get('_partage', 2))}{avec})"
    if groupes:
        names = sorted(((team_names or {}).get(g, g) for g in groupes), key=category_sort_key)
        desc_parts = ["Groupes : " + ", ".join(names)]
    
    description = clean_text_for_ics(" ".join(desc_parts)) if desc_parts else ""

    if row.get('Tournoi', '').strip().upper() == 'TRUE':
        title = f"🏆 {title}"
    elif joute:
        title = f"🏒 {title}"
    elif power_skating:
        title = f"⛸️ {title}"
    
    event = f"""BEGIN:VEVENT
UID:{uid}
DTSTART;TZID=America/Montreal:{start_ics}
DTEND;TZID=America/Montreal:{end_ics}
SUMMARY:{title}
LOCATION:{location}
DESCRIPTION:{description}
STATUS:CONFIRMED
END:VEVENT"""
    
    return event

def category_sort_key(name: str) -> List:
    """Tri naturel sur la catégorie, le premier mot du nom (M5 < M11 < M13-A < M13-AA). Le tri
    étant stable, les groupes d'une même catégorie gardent l'ordre de la feuille."""
    return [int(part) if part.isdigit() else part for part in re.split(r'(\d+)', name.split(' ', 1)[0].lower())]

def strip_category(name: str, other: str) -> str:
    """Retire de name la catégorie qui commence aussi other (« M13-A Faucons JSH » → « Faucons JSH »)"""
    category = other.split(' ', 1)[0] + ' '
    return name[len(category):] if name.startswith(category) else name

def normalize_name(text: str) -> str:
    """Minuscules sans accents, pour comparer « Éclairs » à M9-C-ECLAIRS"""
    return unicodedata.normalize('NFKD', text).encode('ascii', 'ignore').decode().lower().strip()

def internal_game_pairs(indices: List[int], rows: List[Dict], team_names: Dict[str, str]) -> List[tuple]:
    """Les joutes (receveuse, visiteuse) parmi les lignes « vs »/« @ » d'un même créneau.

    Deux lignes : une seule joute. Plus de deux (plusieurs joutes M9 sur des demi-glaces à la même heure) :
    « vs X » va avec la visiteuse dont le nom contient X et qui nomme la receveuse en retour ; une ligne
    sans partenaire certain reste telle quelle."""
    homes = [i for i in indices if rows[i]['Commentaire'].startswith('vs ')]
    aways = [i for i in indices if rows[i]['Commentaire'].startswith('@ ')]
    if len(indices) == 2:
        return [(homes[0], aways[0])] if homes and aways else []

    def names(i):
        affectation = rows[i]['Affectation']
        return normalize_name(f"{team_names.get(affectation, affectation)} {affectation}")

    def opponent(i):
        return normalize_name(rows[i]['Commentaire'].split(' ', 1)[1])

    pairs = []
    for home in homes:
        matches = [away for away in aways if opponent(home) and opponent(away)
                   and opponent(home) in names(away) and opponent(away) in names(home)]
        if len(matches) == 1:
            pairs.append((home, matches[0]))
            aways.remove(matches[0])
    return pairs

def name_internal_opponents(rows: List[Dict], team_names: Dict[str, str]) -> List[Dict]:
    """Une joute JSH contre JSH occupe deux lignes à la même heure dans la même aréna, « vs … »
    pour l'équipe receveuse et « @ … » pour la visiteuse (voir internal_game_pairs quand plusieurs
    joutes partagent le créneau). Chacune reçoit en commentaire le nom de l'autre équipe, sans la
    catégorie commune (« vs Faucons JSH », « @ Phénix JSH »). La ligne de la visiteuse est marquée
    _visiteur_interne : le calendrier de l'aréna n'affiche la joute qu'une fois."""
    games = {}
    for i, row in enumerate(rows):
        if re.match(r'(vs|@) ', row.get('Commentaire', '')):
            slot = (row.get('Date'), row.get('Arena'), row.get('Heure_debut'), row.get('Heure_fin'),
                    row.get('No_match', ''))
            games.setdefault(slot, []).append(i)

    rows = list(rows)
    for indices in games.values():
        for home, away in internal_game_pairs(indices, rows, team_names):
            home_name = team_names.get(rows[home]['Affectation'], rows[home]['Affectation'])
            away_name = team_names.get(rows[away]['Affectation'], rows[away]['Affectation'])
            rows[home] = {**rows[home], 'Commentaire': f"vs {strip_category(away_name, home_name)}"}
            rows[away] = {**rows[away], 'Commentaire': f"@ {strip_category(home_name, away_name)}",
                          '_visiteur_interne': True}
    return rows

def merge_shared_activities(rows: List[Dict]) -> List[Dict]:
    """Calendrier d'une aréna : les groupes à la même heure avec le même commentaire, qui n'est ni une
    joute ni une pratique (power skating, hockey libre, patin libre…), ne forment qu'un événement.
    La première ligne reçoit la liste des affectations (_groupes), les autres sont retirées."""
    shared = {}
    for i, row in enumerate(rows):
        commentaire = row.get('Commentaire', '').strip()
        if not commentaire or re.match(r'(vs |@ |pratique|demi-glace|glace partagée)', commentaire, re.IGNORECASE):
            continue
        slot = (row.get('Date'), row.get('Heure_debut'), row.get('Heure_fin'), commentaire.lower())
        shared.setdefault(slot, []).append(i)

    rows = list(rows)
    for indices in shared.values():
        if len(indices) > 1:
            rows[indices[0]] = {**rows[indices[0]], '_groupes': [rows[i]['Affectation'] for i in indices]}
            for i in indices[1:]:
                rows[i] = None
    return [row for row in rows if row is not None]

def create_ics_file(events: List[str], calendar_name: str) -> str:
    """Crée le contenu complet d'un fichier ICS"""
    sorted_events = sort_events_by_datetime(events)
    
    header = f"""BEGIN:VCALENDAR
VERSION:2.0
PRODID:-//Calendrier Generator//FR
CALSCALE:GREGORIAN
METHOD:PUBLISH
X-WR-CALNAME:{clean_text_for_ics(calendar_name)}
X-WR-TIMEZONE:America/Montreal"""
    
    footer = "END:VCALENDAR"
    return header + "\n" + "\n".join(sorted_events) + "\n" + footer

def get_safe_filename(group_name: str) -> str:
    """Génère un nom de fichier sécurisé selon le groupe"""
    if group_name == "Non affecté":
        return "non_affecte"
    safe_name = group_name.replace('&', '_')
    safe_name = re.sub(r'[^\w\s-]', '', safe_name).strip()
    safe_name = re.sub(r'\s+', '_', safe_name)
    return safe_name

def process_csv(csv_file: str, arenas_file: str, include_non_affecte: bool = False, teams_file: str = None,
                calendars_file: str = None):
    """Traite le fichier principal et génère les calendriers.

    calendars_file : calendars.json. Seules les arénas de sa liste « arenas » ont un calendrier, et les avis de sa
    liste « avis » s'ajoutent aux calendriers de leurs groupes (voir load_notices)."""

    print("🏒 Chargement des adresses des arenas...")
    arena_addresses = load_arena_addresses(arenas_file)
    team_names = load_team_names(teams_file) if teams_file else {}
    published_arenas = load_published_arenas(calendars_file) if calendars_file else None
    notices = load_notices(calendars_file) if calendars_file else {}

    print(f"\n📖 Lecture de {csv_file}...")
    print(f"📋 Créneaux non affectés: {'✅ Inclus' if include_non_affecte else '❌ Exclus'}")
    
    events_by_group = {}
    events_by_arena = {}
    total_processed = 0
    non_affecte_count = 0
    excluded_count = 0

    try:
        df = pd.read_csv(csv_file, encoding='utf-8', sep=None, engine='python')
        
        print(f"📋 Délimiteur détecté automatiquement")
        print(f"📋 Colonnes: {list(df.columns)}")
        
        df.columns = df.columns.str.strip()
        df = df.fillna('').astype(str)
        for col in df.columns:
            df[col] = df[col].str.strip()
        # matchs reportés : au 1er avril à 0:00 en attendant leur nouvelle date (au 1er juillet, l'ancienne règle)
        reportes = ((df['Date'].str.endswith('-04-01') & df['Heure_debut'].isin(['0:00', '00:00']))
                    | df['Date'].str.endswith('-07-01'))
        if reportes.any():
            print(f"📅 {int(reportes.sum())} match(s) reporté(s) au 1er avril à 0:00 laissé(s) de côté")
            df = df[~reportes]
        
        total_processed = len(df)
        source_rows = df.to_dict("records")
        tous_rows = []

        for clean_row in count_ice_shares(name_internal_opponents([row.copy() for row in source_rows], team_names)):
            affectation = clean_row.get('Affectation', '').strip()
            arena = clean_row.get('Arena', '').strip()
            group = get_group_name(affectation)

            if group == "Non affecté":
                non_affecte_count += 1
                if arena and match_tournoi_externe(clean_row):
                    events_by_arena.setdefault(arena, []).append(clean_row)
                if not include_non_affecte:
                    excluded_count += 1
                    continue

            if re.match(r'^M\d+-TOUS$', affectation, re.IGNORECASE):
                tous_rows.append(clean_row)
                continue

            if group not in events_by_group:
                events_by_group[group] = []

            if affectation and arena:
                if arena not in events_by_arena:
                    events_by_arena[arena] = []
                events_by_arena[arena].append(clean_row)

            event_ics = create_ics_event(clean_row, arena_addresses, team_names=team_names)
            if event_ics:
                events_by_group[group].append(event_ics)

        for clean_row in tous_rows:
            affectation = clean_row.get('Affectation', '').strip()
            arena = clean_row.get('Arena', '').strip()
            prefix = re.match(r'^(M\d+)-TOUS$', affectation, re.IGNORECASE).group(1)

            event_ics = create_ics_event(clean_row, arena_addresses, team_names=team_names)
            if not event_ics:
                continue

            for existing_group in events_by_group:
                if re.match(rf'^{re.escape(prefix)}-[A-C]', existing_group, re.IGNORECASE):
                    events_by_group[existing_group].append(event_ics)

            if arena:
                if arena not in events_by_arena:
                    events_by_arena[arena] = []
                events_by_arena[arena].append(clean_row)
    
    except Exception as e:
        print(f"❌ Erreur lecture CSV: {e}")
        raise
    
    if calendars_file:
        generate_stats.generate(source_rows, calendars_file, arena_addresses)

    print(f"\n📊 {total_processed} événements traités")
    if non_affecte_count > 0:
        print(f"⚠️  {non_affecte_count} créneaux non affectés détectés")
        if excluded_count > 0:
            print(f"🚫 {excluded_count} créneaux non affectés exclus")
    print(f"👥 Groupes: {list(events_by_group.keys())}")
    print(f"🏟️  Arenas: {list(events_by_arena.keys())}")

    for group, notice_events in notices.items():
        events_by_group.setdefault(group, []).extend(notice_events)

    output_dir = "ics_groupes"
    os.makedirs(output_dir, exist_ok=True)
    
    for group, events in events_by_group.items():
        if events:
            calendar_content = create_ics_file(events, f"Calendrier {group}")
            safe_name = get_safe_filename(group)
            filename = f"{output_dir}/{safe_name}.ics"
            
            try:
                with open(filename, 'w', encoding='utf-8', newline='\n') as f:
                    f.write(calendar_content)
                print(f"✅ {filename} créé ({len(events)} événements)")
            except Exception as e:
                print(f"❌ Erreur création {filename}: {e}")
    
    arena_output_dir = "ics_arenas"
    os.makedirs(arena_output_dir, exist_ok=True)
    
    skipped_arenas = []
    for arena, rows in events_by_arena.items():
        safe_arena_name = get_safe_filename(arena)
        if published_arenas is not None and f"{safe_arena_name}.ics" not in published_arenas:
            skipped_arenas.append(arena)
            continue

        if rows:
            arena_events = []
            for row in merge_shared_activities([r for r in rows if not r.get('_visiteur_interne')]):
                event_ics = create_ics_event(row, arena_addresses, arena_mode=True, team_names=team_names)
                if event_ics:
                    arena_events.append(event_ics)
            
            if arena_events:
                calendar_content = create_ics_file(arena_events, f"Arena {arena}")
                filename = f"{arena_output_dir}/{safe_arena_name}.ics"
                
                try:
                    with open(filename, 'w', encoding='utf-8', newline='\n') as f:
                        f.write(calendar_content)
                    print(f"🏟️  {filename} créé ({len(arena_events)} événements)")
                except Exception as e:
                    print(f"❌ Erreur création {filename}: {e}")
    
    if skipped_arenas:
        print(f"⏭️  {len(skipped_arenas)} arénas absentes de calendars.json, sans calendrier: {skipped_arenas}")
    
    print(f"\n📁 Fichiers groupes dans: {output_dir}/")
    print(f"📁 Fichiers arenas dans: {arena_output_dir}/")

def main():
    print("🗓️  GÉNÉRATEUR CALENDRIERS ICS")
    print("=" * 40)
    
    INCLUDE_NON_AFFECTE = False
    
    csv_file = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTko9LGXacAQt9cVw019lXwRThQoUiQugy8yzoxSqIdt-ZjL-x8EuE2CK31AaXxyRcFnuaqtB7V_jY2/pub?gid=1017445105&single=true&output=csv"
    arenas_file = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTko9LGXacAQt9cVw019lXwRThQoUiQugy8yzoxSqIdt-ZjL-x8EuE2CK31AaXxyRcFnuaqtB7V_jY2/pub?gid=1484034317&single=true&output=csv"
    teams_file = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTko9LGXacAQt9cVw019lXwRThQoUiQugy8yzoxSqIdt-ZjL-x8EuE2CK31AaXxyRcFnuaqtB7V_jY2/pub?gid=2055974623&single=true&output=csv"
    calendars_file = "calendars.json"

    process_csv(csv_file, arenas_file, INCLUDE_NON_AFFECTE, teams_file, calendars_file)
    print("\n🎉 Terminé!")

if __name__ == "__main__":
    main()
