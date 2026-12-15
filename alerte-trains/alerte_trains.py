#!/usr/bin/env python3
"""Alerte retards / suppressions des TER Pont-Saint-Vincent -> Nancy.

Lit les horaires théoriques SNCF (GTFS) et le temps réel (GTFS-RT, données
ouvertes publiées sur transport.data.gouv.fr), puis envoie un message Telegram
seulement si un train de la plage surveillée est supprimé ou en retard.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import os
import sys
import zipfile
from pathlib import Path
from zoneinfo import ZoneInfo

import holidays
import requests
from google.transit import gtfs_realtime_pb2

# --- Réglages ---------------------------------------------------------------
GTFS_URL = "https://eu.ftp.opendatasoft.com/sncf/plandata/Export_OpenData_SNCF_GTFS_NewTripId.zip"
GTFS_RT_URL = "https://proxy.transport.data.gouv.fr/resource/sncf-gtfs-rt-trip-updates"

DEPART_UIC = "87141523"   # Pont-Saint-Vincent
ARRIVEE_UIC = "87141002"  # Nancy
NOM_DEPART, NOM_ARRIVEE = "Pont-Saint-Vincent", "Nancy"

HEURE_DEBUT = "07:00"     # départs surveillés : de 7h00...
HEURE_FIN = "09:00"       # ... jusqu'à 9h00 (exclu)
SEUIL_RETARD_MIN = 5      # alerte à partir de 5 minutes de retard

# Heures (Paris) des vérifications ; servent à filtrer les crons UTC doublés
# pour l'heure d'été / d'hiver.
HEURES_VERIF = {"06:45", "07:30", "08:00"}

PARIS = ZoneInfo("Europe/Paris")
TIMEOUT = 120


# --- Horaires théoriques ----------------------------------------------------
def _uic(stop_id: str) -> str:
    return stop_id.rsplit("-", 1)[-1]


def _hms_to_sec(t: str) -> int:
    h, m, s = (int(x) for x in t.split(":"))
    return h * 3600 + m * 60 + s


def trains_theoriques(jour: dt.date, debut: str, fin: str) -> list[dict]:
    """Trains du jour partant de DEPART entre debut et fin, et desservant ARRIVEE ensuite."""
    r = requests.get(GTFS_URL, timeout=TIMEOUT)
    r.raise_for_status()
    z = zipfile.ZipFile(io.BytesIO(r.content))

    def lire(nom):
        return csv.DictReader(io.TextIOWrapper(z.open(nom), encoding="utf-8-sig"))

    # Passages au départ et à l'arrivée (trains uniquement, pas les cars).
    passages: dict[str, dict[str, dict]] = {}
    for row in lire("stop_times.txt"):
        sid = row["stop_id"]
        if "Train" not in sid and "TER" not in sid:
            continue
        uic = _uic(sid)
        if uic in (DEPART_UIC, ARRIVEE_UIC):
            passages.setdefault(row["trip_id"], {})[uic] = row

    candidats = {}
    d0, d1 = _hms_to_sec(debut + ":00"), _hms_to_sec(fin + ":00")
    for trip_id, p in passages.items():
        if DEPART_UIC not in p or ARRIVEE_UIC not in p:
            continue
        dep, arr = p[DEPART_UIC], p[ARRIVEE_UIC]
        if int(dep["stop_sequence"]) >= int(arr["stop_sequence"]):
            continue  # mauvais sens
        sec = _hms_to_sec(dep["departure_time"])
        if d0 <= sec < d1:
            candidats[trip_id] = {"dep": dep, "arr": arr}
    if not candidats:
        return []

    services = {}
    for row in lire("trips.txt"):
        if row["trip_id"] in candidats:
            services[row["trip_id"]] = row["service_id"]

    jour_str = jour.strftime("%Y%m%d")
    actifs: set[str] = set()
    retires: set[str] = set()
    for row in lire("calendar_dates.txt"):
        if row["date"] == jour_str:
            (actifs if row["exception_type"] == "1" else retires).add(row["service_id"])
    if "calendar.txt" in z.namelist():
        jour_sem = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"][jour.weekday()]
        for row in lire("calendar.txt"):
            if row["start_date"] <= jour_str <= row["end_date"] and row[jour_sem] == "1":
                actifs.add(row["service_id"])
    actifs -= retires

    minuit = dt.datetime.combine(jour, dt.time(0), PARIS)
    trains = []
    for trip_id, c in candidats.items():
        if services.get(trip_id) not in actifs:
            continue
        dep_sec = _hms_to_sec(c["dep"]["departure_time"])
        trains.append({
            "trip_id": trip_id,
            "numero": numero_train(trip_id),
            "depart": minuit + dt.timedelta(seconds=dep_sec),
            "arrivee": minuit + dt.timedelta(seconds=_hms_to_sec(c["arr"]["arrival_time"])),
        })
    return sorted(trains, key=lambda t: t["depart"])


def numero_train(trip_id: str) -> str:
    # ex. "OCESN836204F1187_F:TER:..." -> "836204"
    if trip_id.startswith("OCESN"):
        num = trip_id[5:].split("F", 1)[0]
        if num.isdigit():
            return num
    return trip_id.split(":", 1)[0]


# --- Temps réel -------------------------------------------------------------
def etat_temps_reel(trains: list[dict], jour: dt.date) -> list[dict]:
    r = requests.get(GTFS_RT_URL, timeout=TIMEOUT)
    r.raise_for_status()
    feed = gtfs_realtime_pb2.FeedMessage()
    feed.ParseFromString(r.content)

    TD = gtfs_realtime_pb2.TripDescriptor
    STU = gtfs_realtime_pb2.TripUpdate.StopTimeUpdate
    jour_str = jour.strftime("%Y%m%d")

    par_trip, par_numero = {}, {}
    for e in feed.entity:
        if not e.HasField("trip_update"):
            continue
        tu = e.trip_update
        if tu.trip.start_date and tu.trip.start_date != jour_str:
            continue
        par_trip[tu.trip.trip_id] = tu
        par_numero.setdefault(numero_train(tu.trip.trip_id), []).append(tu)

    resultats = []
    for t in trains:
        tu = par_trip.get(t["trip_id"])
        if tu is None:
            # Repli : même numéro de train (trajet modifié avec un autre identifiant).
            for cand in par_numero.get(t["numero"], []):
                if any(_uic(s.stop_id) == DEPART_UIC for s in cand.stop_time_update):
                    tu = cand
                    break
        statut, retard = "ok", 0
        if tu is not None:
            if tu.trip.schedule_relationship == TD.CANCELED:
                statut = "supprime"
            else:
                arrets = {_uic(s.stop_id): s for s in tu.stop_time_update}
                dep = arrets.get(DEPART_UIC)
                arr = arrets.get(ARRIVEE_UIC)
                if dep is not None and dep.schedule_relationship == STU.SKIPPED:
                    statut = "supprime"  # ne s'arrête plus à Pont-Saint-Vincent
                elif arr is not None and arr.schedule_relationship == STU.SKIPPED:
                    statut = "supprime"  # n'ira pas jusqu'à Nancy
                elif dep is not None:
                    if dep.departure.time:
                        retard = int(dep.departure.time - t["depart"].timestamp())
                    elif dep.departure.delay:
                        retard = dep.departure.delay
                    if retard >= SEUIL_RETARD_MIN * 60:
                        statut = "retard"
        resultats.append({**t, "statut": statut, "retard_min": max(retard, 0) // 60})
    return resultats


# --- Mémoire entre les vérifications d'une même journée ----------------------
def charger_etat(chemin: Path, jour: dt.date) -> dict:
    try:
        data = json.loads(chemin.read_text())
        if data.get("jour") == jour.isoformat():
            return data
    except (OSError, ValueError):
        pass
    return {"jour": jour.isoformat(), "signales": {}}


def a_signaler(r: dict, deja: dict) -> bool:
    avant = deja.get(r["trip_id"])
    if r["statut"] == "supprime":
        return avant != "supprime"
    if r["statut"] == "retard":
        if avant is None:
            return True
        if avant == "supprime":
            return False
        # On ne renvoie que si le retard s'aggrave d'au moins 5 min.
        return r["retard_min"] >= int(avant) + SEUIL_RETARD_MIN
    return False


# --- Telegram ---------------------------------------------------------------
def hm(d: dt.datetime) -> str:
    return d.astimezone(PARIS).strftime("%Hh%M")


def composer_message(alertes: list[dict]) -> str:
    lignes = [f"🚆 {NOM_DEPART} → {NOM_ARRIVEE}"]
    for a in alertes:
        if a["statut"] == "supprime":
            lignes.append(f"❌ Train de {hm(a['depart'])} (TER {a['numero']}) : SUPPRIMÉ")
        else:
            nouveau = a["depart"] + dt.timedelta(minutes=a["retard_min"])
            lignes.append(
                f"⏱️ Train de {hm(a['depart'])} (TER {a['numero']}) : +{a['retard_min']} min,"
                f" départ prévu vers {hm(nouveau)}"
            )
    return "\n".join(lignes)


def envoyer_telegram(texte: str) -> None:
    token = os.environ["TELEGRAM_BOT_TOKEN"]
    chat_id = os.environ["TELEGRAM_CHAT_ID"]
    r = requests.post(
        f"https://api.telegram.org/bot{token}/sendMessage",
        data={"chat_id": chat_id, "text": texte},
        timeout=30,
    )
    if not r.ok:
        # Ne pas afficher l'URL : elle contient le token.
        raise RuntimeError(f"Telegram a refusé le message ({r.status_code}) : {r.text[:200]}")


# --- Programme principal ----------------------------------------------------
def heure_prevue_ok(cron: str | None, maintenant: dt.datetime) -> bool:
    """Les crons GitHub sont en UTC : on en programme deux par vérification
    (heure d'été / d'hiver) et on ne garde que celui qui tombe sur l'heure de Paris voulue."""
    if not cron:
        return True
    minute, heure = cron.split()[:2]
    utc = dt.datetime.combine(maintenant.date(), dt.time(int(heure), int(minute)), dt.timezone.utc)
    return utc.astimezone(PARIS).strftime("%H:%M") in HEURES_VERIF


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--date", help="jour à vérifier (AAAA-MM-JJ), par défaut aujourd'hui")
    ap.add_argument("--debut", default=HEURE_DEBUT)
    ap.add_argument("--fin", default=HEURE_FIN)
    ap.add_argument("--cron", default=os.environ.get("CRON_SCHEDULE") or None,
                    help="cron UTC qui a lancé l'exécution (fourni par GitHub Actions)")
    ap.add_argument("--forcer", action="store_true", help="ignorer jour férié / week-end / heure")
    ap.add_argument("--essai", action="store_true", help="afficher sans envoyer sur Telegram")
    ap.add_argument("--test-telegram", action="store_true", help="envoyer un message de test")
    ap.add_argument("--etat", default="etat_alertes.json")
    args = ap.parse_args()

    if args.test_telegram:
        envoyer_telegram("✅ Test : le bot d'alerte des trains Pont-Saint-Vincent → Nancy fonctionne.")
        print("Message de test envoyé.")
        return 0

    maintenant = dt.datetime.now(PARIS)
    jour = dt.date.fromisoformat(args.date) if args.date else maintenant.date()

    if not args.forcer:
        if not heure_prevue_ok(args.cron, dt.datetime.now(dt.timezone.utc)):
            print(f"Cron {args.cron} hors horaire à Paris (changement d'heure) : rien à faire.")
            return 0
        if jour.weekday() >= 5:
            print("Week-end : rien à faire.")
            return 0
        if jour in holidays.France(years=jour.year):
            print("Jour férié : rien à faire.")
            return 0

    try:
        trains = trains_theoriques(jour, args.debut, args.fin)
        if not trains:
            raise RuntimeError("aucun train trouvé dans les horaires théoriques pour ce créneau")
        resultats = etat_temps_reel(trains, jour)
    except Exception as exc:  # noqa: BLE001
        msg = f"⚠️ Alerte trains : impossible de vérifier les trains aujourd'hui ({exc})."
        print(msg, file=sys.stderr)
        if not args.essai:
            envoyer_telegram(msg)
        return 1

    for r in resultats:
        detail = {"ok": "à l'heure", "supprime": "SUPPRIMÉ", "retard": f"+{r['retard_min']} min"}[r["statut"]]
        print(f"{hm(r['depart'])}  TER {r['numero']}  {detail}")

    chemin = Path(args.etat)
    etat = charger_etat(chemin, jour)
    alertes = [r for r in resultats if a_signaler(r, etat["signales"])]
    if not alertes:
        print("Rien à signaler.")
        return 0

    texte = composer_message(alertes)
    print("\n" + texte)
    if args.essai:
        return 0
    envoyer_telegram(texte)
    for a in alertes:
        etat["signales"][a["trip_id"]] = "supprime" if a["statut"] == "supprime" else a["retard_min"]
    chemin.write_text(json.dumps(etat, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
