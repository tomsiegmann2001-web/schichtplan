# Schichtplan App – Deployment auf Render.com (kostenlos)

## Was du brauchst
- GitHub Account (kostenlos): https://github.com
- Render Account (kostenlos): https://render.com

---

## Schritt 1: Code auf GitHub hochladen

1. Geh auf https://github.com → "New repository"
2. Name: `schichtplan` → Public → "Create repository"
3. Klick auf "uploading an existing file"
4. Ziehe den Ordner `schichtplan-app` komplett rein
5. "Commit changes" klicken

---

## Schritt 2: App auf Render deployen

1. Geh auf https://render.com → "New +" → "Web Service"
2. "Connect a repository" → dein GitHub Repo auswählen
3. Einstellungen:
   - **Name:** schichtplan
   - **Runtime:** Python 3
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn wsgi:app --preload`
   - **Plan:** Free
4. "Create Web Service" klicken
5. Render baut die App automatisch (ca. 2 Minuten)
6. Du bekommst eine URL wie: `https://schichtplan.onrender.com`

---

## Fertig!
- Alle Mitarbeiter können die URL im Browser öffnen
- Keine Installation nötig, läuft auf jedem Gerät (Mac, Windows, Handy)

## Wichtig beim kostenlosen Plan:
- Die App "schläft" nach 15 Minuten Inaktivität
- Erster Aufruf danach dauert ~30 Sekunden (einmaliges Aufwachen)
- Für kleines Team völlig ausreichend

---

## Daten-Hinweis
Render Free speichert die SQLite-Datenbank im Arbeitsspeicher.
Nach einem Neustart (täglich) sind manuell eingetragene Änderungen weg.

**Lösung für dauerhafte Daten:** In Render ein "Disk" hinzufügen:
- Render Dashboard → dein Service → "Disks" → "Add Disk"
- Mount Path: `/data`
- Dann in wsgi.py: `os.environ['DB_PATH'] = '/data/schichtplan.db'`
(Der Disk kostet $0.25/GB/Monat, meist unter $1/Monat)
