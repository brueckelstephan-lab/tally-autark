# Isso (früher Tally Autark): Lebensmitteldatenbank und App-Releases

Dieses Repo baut die Lebensmitteldatenbank für die App **Isso** und verteilt sie. Isso heißt seit Version 2.0.0 so, vorher Tally Autark. Die Dateinamen im Release sind gleich geblieben. Dafür braucht es keinen eigenen Server.

- **Jeden Sonntag** baut GitHub Actions (`.github/workflows/db.yml`) die Datenbank neu: Es lädt den aktuellen Dump von Open Food Facts, filtert ihn auf DACH und führt ihn mit dem BLS 4.0 zusammen.
- Das Ergebnis liegt im Release **`db`**: `info.json` und `tally_food-<Stand>-<sha8>.db.gz`. Die App fragt `releases/download/db/info.json` ab, lädt die Datei, prüft die SHA-256 und tauscht die Datenbank erst danach aus.
- Die **App (APK)** liegt im Release **`app`**: `app.json` und `Tally-Autark-<version>.apk`. Die App zeigt unter *Mehr → App-Update* an, wenn es eine neue Version gibt.
- Die **Produktlisten** der Laden-Hilfe liegen in `laden/` (`de/` für Isso, `pl/` für Smako).

Von Hand neu bauen: Actions → „Lebensmitteldatenbank bauen“ → *Run workflow* (dauert etwa 15–30 Minuten).

## Quellen und Lizenzen
- **Open Food Facts**, https://world.openfoodfacts.org, Datenbank unter der Open Database License (ODbL).
- **Bundeslebensmittelschlüssel (BLS) 4.0**, Max Rubner-Institut, https://www.blsdb.de, CC BY 4.0. Die Datei liegt unverändert in `data/bls/`.

Der Quellcode der App liegt im privaten Repo `tally`, Branch `isso`.
