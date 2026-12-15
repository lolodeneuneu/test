# Alerte trains Pont-Saint-Vincent → Nancy

Du lundi au vendredi (hors jours fériés), à **6h45, 7h30 et 8h00**, le programme
vérifie les TER qui partent de Pont-Saint-Vincent vers Nancy **entre 7h00 et 9h00**
(7h14, 7h42, 8h14 et 8h44 au service 2026-2027).

Il envoie un message Telegram **seulement** si un train est :
- **supprimé** (ou ne dessert plus Pont-Saint-Vincent ou Nancy) ;
- **en retard de 5 minutes ou plus**.

Un même problème n'est signalé qu'une fois par jour. Un retard n'est renvoyé que
s'il s'aggrave d'au moins 5 minutes, et une suppression annoncée après un retard
est toujours signalée. Si les données SNCF sont inaccessibles, un message
« impossible de vérifier » est envoyé, pour qu'une absence de message veuille
bien dire « tout va bien ».

## Données
Données ouvertes SNCF publiées sur transport.data.gouv.fr, sans clé :
- horaires théoriques (GTFS) : `Export_OpenData_SNCF_GTFS_NewTripId.zip` ;
- temps réel (GTFS-RT) : `sncf-gtfs-rt-trip-updates`.

## Mise en place
1. Dans le dépôt GitHub : *Settings → Secrets and variables → Actions → New repository secret*
   - `TELEGRAM_BOT_TOKEN` : le token donné par @BotFather ;
   - `TELEGRAM_CHAT_ID` : votre identifiant Telegram (envoyez un message à @userinfobot, il vous le donne).
2. Envoyez au moins un message à votre bot (sinon il n'a pas le droit de vous écrire).
3. *Actions → Alerte trains → Run workflow*, mode `test` : vous devez recevoir un message.

Les exécutions programmées ne tournent que depuis la **branche par défaut** du dépôt.

## Essai en local
```bash
pip install -r requirements.txt
python alerte_trains.py --essai --forcer                         # créneau 7h-9h, sans envoyer
python alerte_trains.py --essai --forcer --debut 19:00 --fin 23:00
```
Les réglages (gares, créneau, seuil) sont en tête de `alerte_trains.py`.
