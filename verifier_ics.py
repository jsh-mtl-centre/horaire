"""Vérifie les calendriers versionnés et compte les changements depuis HEAD."""

import argparse
from collections import Counter
import json
from pathlib import Path
import re
import subprocess


CALENDAR_DIRS = ("ics_groupes", "ics_arenas")
EVENT = re.compile(r"^BEGIN:VEVENT\n(.*?)^END:VEVENT$", re.MULTILINE | re.DOTALL)
FIELD = re.compile(r"^([A-Z-]+)(?:;[^:]*)?:(.*)$", re.MULTILINE)
MATCH_NUMBER = re.compile(r"(?:^| · )Match #(\S+)")
REQUIRED_FIELDS = ("UID", "DTSTART", "DTEND", "SUMMARY")


def git(*args: str) -> str:
    return subprocess.check_output(["git", *args]).decode("utf-8")


def calendar_paths(*args: str) -> set[Path]:
    names = git(*args, "-z", "--", *CALENDAR_DIRS).split("\0")
    return {Path(name) for name in names if name.endswith(".ics")}


def read_events(content: str, source: str) -> Counter[str]:
    content = re.sub(r"\n[ \t]", "", content)
    lines = content.splitlines()
    if not lines or lines[0] != "BEGIN:VCALENDAR" or lines[-1] != "END:VCALENDAR":
        raise ValueError(f"{source} : en-tête ou fin de calendrier manquante.")
    events = EVENT.findall(content)
    if len(events) != lines.count("BEGIN:VEVENT") or len(events) != lines.count("END:VEVENT"):
        raise ValueError(f"{source} : blocs VEVENT incomplets.")
    for event in events:
        fields = dict(FIELD.findall(event))
        if any(not fields.get(name) for name in REQUIRED_FIELDS):
            raise ValueError(f"{source} : événement sans UID, dates ou titre.")
    return Counter(events)


def verify_catalog(paths: set[Path]) -> None:
    config = json.loads(Path("calendars.json").read_text(encoding="utf-8"))
    groups = config.get("groupes", []) + [
        group for section in config.get("sections", []) for group in section["groupes"]
    ]
    expected = {Path("ics_groupes", group["fileName"]) for group in groups}
    expected.update(Path("ics_arenas", arena["fileName"]) for arena in config.get("arenas", []))
    missing = expected - paths
    if missing:
        raise ValueError("Calendriers référencés et absents : " + ", ".join(map(str, sorted(missing))))


def event_key(event: str) -> tuple[str, ...]:
    fields = dict(FIELD.findall(event))
    number = MATCH_NUMBER.search(fields.get("DESCRIPTION", ""))
    if number:
        # Les calendriers d’aréna et de groupe peuvent afficher le même match.
        arena = fields.get("LOCATION", "").split(r"\,", 1)[0]
        return "match", number[1], fields["DTSTART"], arena
    return "uid", fields["UID"]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--compter", action="store_true", help="Affiche le nombre de changements depuis HEAD.")
    args = parser.parse_args()

    tracked = calendar_paths("ls-files", "--cached")
    untracked = calendar_paths("ls-files", "--others", "--exclude-standard")
    paths = {path for path in tracked | untracked if path.is_file()}
    try:
        verify_catalog(paths)
        current = {path: read_events(path.read_text(encoding="utf-8"), str(path)) for path in sorted(paths)}
        if not args.compter:
            print(f"{len(current)} calendriers ICS vérifiés.")
            return

        changed = calendar_paths("diff", "HEAD", "--name-only", "--no-renames") | untracked
        base_paths = set(git("ls-tree", "-r", "--name-only", "-z", "HEAD", "--", *CALENDAR_DIRS).split("\0"))
        keys = set()
        for path in sorted(changed):
            name = path.as_posix()
            previous = read_events(git("show", f"HEAD:{name}"), f"HEAD:{name}") if name in base_paths else Counter()
            updated = current.get(path, Counter())
            keys.update(map(event_key, (previous - updated) | (updated - previous)))
        print(len(keys))
    except (KeyError, OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()
