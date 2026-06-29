import sqlite3
import datetime
import os

DB_PATH = os.environ.get('DB_PATH', 'schichtplan.db')

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    c = conn.cursor()

    c.executescript('''
        CREATE TABLE IF NOT EXISTS mitarbeiter (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            bereich TEXT NOT NULL,
            standard TEXT NOT NULL,
            rhythmus_sheet TEXT DEFAULT '',
            rhythmus_col INTEGER DEFAULT 0,
            sort_order INTEGER DEFAULT 99
        );

        CREATE TABLE IF NOT EXISTS schichtzeiten (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            bereich TEXT NOT NULL,
            code TEXT NOT NULL,
            zeit TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS rhythmus (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sheet_name TEXT NOT NULL,
            kw INTEGER NOT NULL,
            col_index INTEGER NOT NULL,
            wert TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS abwesenheiten (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mitarbeiter TEXT NOT NULL,
            von DATE NOT NULL,
            bis DATE NOT NULL,
            grund TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS schichtplan (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kw INTEGER NOT NULL,
            jahr INTEGER NOT NULL,
            mitarbeiter TEXT NOT NULL,
            bereich TEXT NOT NULL,
            schichtzeit TEXT DEFAULT '',
            montag TEXT DEFAULT 'v',
            dienstag TEXT DEFAULT 'v',
            mittwoch TEXT DEFAULT 'v',
            donnerstag TEXT DEFAULT 'v',
            freitag TEXT DEFAULT 'v',
            UNIQUE(kw, jahr, mitarbeiter)
        );
    ''')
    conn.commit()

    # Seed data if empty
    if c.execute('SELECT COUNT(*) FROM mitarbeiter').fetchone()[0] == 0:
        seed_data(conn)

    conn.close()

def seed_data(conn):
    c = conn.cursor()

    employees = [
        # (name, bereich, standard, rhythmus_sheet, rhythmus_col, sort_order)
        ('Mahler Joachim (EH)',        'Versand',           'Rhythmus', 'Rhytmus Versand',        3, 1),
        ('Stamatie Bogdan-Francesco',  'Versand',           '07:00-14:30', '',                   0, 2),
        ('Markovic Novo',              'Versand',           'Rhythmus', 'Rhytmus Versand',        2, 3),
        ('Knoops Jacobus',             'Versand',           '07:00-14:30', '',                   0, 4),
        ('Siebert Pascal',             'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  2, 5),
        ('Strnad Alexander',           'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  4, 6),
        ('Brehm Christoph',            'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  3, 7),
        ('Hörning Tim',                'Zwischenlager',     '07:00-15:30', '',                   0, 8),
        ('Sendelbach Leon',            'Papierlager',       '07:00-15:00', '',                   0, 9),
        ('Kaufmann Sven (BSH)',        'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    2, 10),
        ('Kopietz Rene (BSH)',         'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    3, 11),
        ('Kaps Christian',             'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    5, 12),
        ('Gramer Aaron',               'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    4, 13),
        ('Cebir Tamer',                'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         2, 14),
        ('Diezel Ronny',               'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         4, 15),
        ('Geis Manuel',                'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         3, 16),
        ('Beck Carsten (BSH)',         'Spedition/Versand', '07:00',    '',                       0, 17),
        ('Ordnung Sven (EH)',          'Spedition/Versand', '07:00',    '',                       0, 18),
    ]
    c.executemany(
        'INSERT OR IGNORE INTO mitarbeiter (name,bereich,standard,rhythmus_sheet,rhythmus_col,sort_order) VALUES (?,?,?,?,?,?)',
        employees
    )

    schichtzeiten = [
        ('Zwischenlager','Früh','06:00-14:00'),
        ('Zwischenlager','Spät','14:00-22:00'),
        ('Zwischenlager','Nacht','22:00-06:00'),
        ('Fahrer','Früh','06:00-14:30'),
        ('Fahrer','Spät','13:30-22:00'),
        ('Fahrer','7','07:00-15:30'),
        ('Papierlager','Früh','06:00-14:30'),
        ('Papierlager','Spät','13:30-22:00'),
        ('Papierlager','7','07:00-15:30'),
        ('Versand','6.5','06:00-14:00'),
        ('Versand','7.5','07:00-15:00'),
        ('Versand','7','06:00-14:30'),
        ('Versand','8','07:00-15:30'),
        ('Versand','7.3','07:00-14:30'),
        ('Spedition/Versand','7','07:00'),
    ]
    c.executemany(
        'INSERT INTO schichtzeiten (bereich,code,zeit) VALUES (?,?,?)',
        schichtzeiten
    )

    # Rhythmus data
    rhythmus_versand = {2: [], 3: [], 4: []}
    for kw in range(1, 53):
        rhythmus_versand[2].append((kw, '7' if kw % 2 == 1 else '8'))
        rhythmus_versand[3].append((kw, '7.5' if kw % 2 == 1 else '6.5'))
        rhythmus_versand[4].append((kw, '7.3'))

    rhythmus_zwischen = {2: [], 3: [], 4: []}
    pattern = ['Nacht','Spät','Früh']
    for kw in range(1, 53):
        idx = (kw - 1) % 3
        rhythmus_zwischen[2].append((kw, pattern[idx]))
        rhythmus_zwischen[3].append((kw, pattern[(idx+1)%3]))
        rhythmus_zwischen[4].append((kw, pattern[(idx+2)%3]))

    rhythmus_fahrer = {2: [], 3: [], 4: []}
    pf = ['Spät','Früh','7']
    for kw in range(1, 53):
        idx = (kw - 1) % 3
        rhythmus_fahrer[2].append((kw, pf[idx]))
        rhythmus_fahrer[3].append((kw, pf[(idx+1)%3]))
        rhythmus_fahrer[4].append((kw, pf[(idx+2)%3]))

    rhythmus_papier = {2: [], 3: [], 4: [], 5: []}
    pp2 = ['Spät','Früh']; pp3 = ['Früh','7','Spät','7','7']; 
    kw_pap_data = [
        (3,'Spät','Früh','7','7'),(4,'Früh','7','Spät','7'),(5,'Spät','7','Früh','7'),
        (6,'Früh','7','7','Spät'),(7,'Spät','7','7','Früh'),(8,'Früh','Spät','7','7'),
    ]
    for kw in range(1, 53):
        base = ((kw - 3) % 6) if kw >= 3 else 0
        patterns = [
            ['Spät','Früh','7','7'],['Früh','7','Spät','7'],
            ['Spät','7','Früh','7'],['Früh','7','7','Spät'],
            ['Spät','7','7','Früh'],['Früh','Spät','7','7'],
        ]
        p = patterns[base % 6]
        rhythmus_papier[2].append((kw, p[0]))
        rhythmus_papier[3].append((kw, p[1]))
        rhythmus_papier[4].append((kw, p[2]))
        rhythmus_papier[5].append((kw, p[3]))

    for col, rows in rhythmus_versand.items():
        for kw, wert in rows:
            c.execute('INSERT INTO rhythmus (sheet_name,kw,col_index,wert) VALUES (?,?,?,?)',
                      ('Rhytmus Versand', kw, col, str(wert)))
    for col, rows in rhythmus_zwischen.items():
        for kw, wert in rows:
            c.execute('INSERT INTO rhythmus (sheet_name,kw,col_index,wert) VALUES (?,?,?,?)',
                      ('Rhytmus Zwischenlager', kw, col, wert))
    for col, rows in rhythmus_fahrer.items():
        for kw, wert in rows:
            c.execute('INSERT INTO rhythmus (sheet_name,kw,col_index,wert) VALUES (?,?,?,?)',
                      ('Rhytmus Fahrer', kw, col, wert))
    for col, rows in rhythmus_papier.items():
        for kw, wert in rows:
            c.execute('INSERT INTO rhythmus (sheet_name,kw,col_index,wert) VALUES (?,?,?,?)',
                      ('Rhytmus Papierlager', kw, col, wert))

    conn.commit()
