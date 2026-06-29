from flask import Flask, render_template, request, redirect, url_for, jsonify, make_response
import datetime
import database as db

app = Flask(__name__)

DEPT_ORDER = ['Versand', 'Zwischenlager', 'Papierlager', 'Fahrer', 'Spedition/Versand']
DEPT_COLORS = {
    'Versand':           '#00B050',
    'Zwischenlager':     '#4472C4',
    'Papierlager':       '#ED7D31',
    'Fahrer':            '#FF0000',
    'Spedition/Versand': '#1F1F1F',
}
DAYS = ['montag','dienstag','mittwoch','donnerstag','freitag']
DAY_LABELS = ['Montag','Dienstag','Mittwoch','Donnerstag','Freitag']

def monday_of_kw(kw, year):
    jan4 = datetime.date(year, 1, 4)
    weekday = jan4.isoweekday()
    monday_w1 = jan4 - datetime.timedelta(days=weekday - 1)
    return monday_w1 + datetime.timedelta(weeks=kw - 1)

def current_kw():
    today = datetime.date.today()
    return today.isocalendar()[1], today.year

def get_schichtzeit(bereich, code):
    conn = db.get_db()
    row = conn.execute(
        'SELECT zeit FROM schichtzeiten WHERE bereich=? AND code=?', (bereich, code)
    ).fetchone()
    conn.close()
    return row['zeit'] if row else code

def get_rhythmus_code(sheet_name, kw, col_index):
    conn = db.get_db()
    row = conn.execute(
        'SELECT wert FROM rhythmus WHERE sheet_name=? AND kw=? AND col_index=?',
        (sheet_name, kw, col_index)
    ).fetchone()
    conn.close()
    return row['wert'] if row else ''

def get_mitarbeiter_schichtzeit(emp, kw):
    if emp['standard'].lower() == 'rhythmus' and emp['rhythmus_sheet']:
        code = get_rhythmus_code(emp['rhythmus_sheet'], kw, emp['rhythmus_col'])
        if code:
            return get_schichtzeit(emp['bereich'], code)
    return emp['standard']

def get_abwesenheit(name, datum):
    conn = db.get_db()
    row = conn.execute(
        'SELECT grund FROM abwesenheiten WHERE mitarbeiter=? AND von<=? AND bis>=?',
        (name, datum.isoformat(), datum.isoformat())
    ).fetchone()
    conn.close()
    return row['grund'] if row else None

def build_kw(kw, year):
    """Generate shift plan entries for a given KW."""
    monday = monday_of_kw(kw, year)
    conn = db.get_db()
    employees = conn.execute(
        'SELECT * FROM mitarbeiter ORDER BY sort_order'
    ).fetchall()
    conn.close()

    entries = []
    for emp in employees:
        schichtzeit = get_mitarbeiter_schichtzeit(emp, kw)
        days = {}
        for i, day in enumerate(DAYS):
            datum = monday + datetime.timedelta(days=i)
            abw = get_abwesenheit(emp['name'], datum)
            days[day] = abw if abw else 'v'
        entries.append({
            'mitarbeiter': emp['name'],
            'bereich': emp['bereich'],
            'schichtzeit': schichtzeit,
            **days
        })
    return entries

def save_kw(kw, year, entries):
    conn = db.get_db()
    for e in entries:
        conn.execute('''
            INSERT INTO schichtplan (kw,jahr,mitarbeiter,bereich,schichtzeit,montag,dienstag,mittwoch,donnerstag,freitag)
            VALUES (?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(kw,jahr,mitarbeiter) DO UPDATE SET
              schichtzeit=excluded.schichtzeit,
              montag=excluded.montag, dienstag=excluded.dienstag,
              mittwoch=excluded.mittwoch, donnerstag=excluded.donnerstag,
              freitag=excluded.freitag
        ''', (kw, year, e['mitarbeiter'], e['bereich'], e['schichtzeit'],
              e['montag'], e['dienstag'], e['mittwoch'], e['donnerstag'], e['freitag']))
    conn.commit()
    conn.close()

def load_kw(kw, year):
    conn = db.get_db()
    rows = conn.execute(
        'SELECT * FROM schichtplan WHERE kw=? AND jahr=? ORDER BY rowid',
        (kw, year)
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]

def group_by_dept(entries):
    grouped = {d: [] for d in DEPT_ORDER}
    for e in entries:
        dept = e['bereich'] if e['bereich'] in grouped else 'Versand'
        grouped[dept].append(e)
    return grouped

@app.route('/')
def index():
    kw, year = current_kw()
    return redirect(url_for('schichtplan', year=year, kw=kw))

@app.route('/kw/<int:year>/<int:kw>')
def schichtplan(year, kw):
    entries = load_kw(kw, year)
    generated = bool(entries)
    if not entries:
        entries = build_kw(kw, year)

    monday = monday_of_kw(kw, year)
    friday = monday + datetime.timedelta(days=4)
    grouped = group_by_dept(entries)

    prev_kw, prev_year = (kw-1, year) if kw > 1 else (52, year-1)
    next_kw, next_year = (kw+1, year) if kw < 52 else (1, year+1)

    # Get absences for this week (for Besonderheiten)
    conn = db.get_db()
    abwesenheiten = conn.execute(
        'SELECT * FROM abwesenheiten WHERE von<=? AND bis>=? ORDER BY von',
        (friday.isoformat(), monday.isoformat())
    ).fetchall()
    conn.close()

    return render_template('schichtplan.html',
        kw=kw, year=year, monday=monday, friday=friday,
        grouped=grouped, dept_order=DEPT_ORDER, dept_colors=DEPT_COLORS,
        days=DAYS, day_labels=DAY_LABELS, generated=generated,
        prev_kw=prev_kw, prev_year=prev_year,
        next_kw=next_kw, next_year=next_year,
        abwesenheiten=abwesenheiten,
    )

@app.route('/kw/<int:year>/<int:kw>/erstellen', methods=['POST'])
def kw_erstellen(year, kw):
    entries = build_kw(kw, year)
    save_kw(kw, year, entries)
    return redirect(url_for('schichtplan', year=year, kw=kw))

@app.route('/kw/<int:year>/<int:kw>/zelle', methods=['POST'])
def zelle_speichern(year, kw):
    data = request.json
    conn = db.get_db()
    field = data['field']
    if field in ['schichtzeit'] + DAYS:
        conn.execute(f'''
            UPDATE schichtplan SET {field}=?
            WHERE kw=? AND jahr=? AND mitarbeiter=?
        ''', (data['value'], kw, year, data['mitarbeiter']))
        conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/abwesenheiten')
def abwesenheiten():
    conn = db.get_db()
    rows = conn.execute('SELECT * FROM abwesenheiten ORDER BY von DESC').fetchall()
    conn.close()
    return render_template('abwesenheiten.html', abwesenheiten=rows)

@app.route('/abwesenheiten/neu', methods=['POST'])
def abwesenheit_neu():
    name = request.form['mitarbeiter']
    von = request.form['von']
    bis = request.form['bis']
    grund = request.form['grund']
    conn = db.get_db()
    conn.execute('INSERT INTO abwesenheiten (mitarbeiter,von,bis,grund) VALUES (?,?,?,?)',
                 (name, von, bis, grund))
    conn.commit()
    conn.close()
    return redirect(url_for('abwesenheiten'))

@app.route('/abwesenheiten/<int:id>/loeschen', methods=['POST'])
def abwesenheit_loeschen(id):
    conn = db.get_db()
    conn.execute('DELETE FROM abwesenheiten WHERE id=?', (id,))
    conn.commit()
    conn.close()
    return redirect(url_for('abwesenheiten'))

@app.route('/mitarbeiter')
def mitarbeiter():
    conn = db.get_db()
    rows = conn.execute('SELECT * FROM mitarbeiter ORDER BY sort_order').fetchall()
    conn.close()
    return render_template('mitarbeiter.html', mitarbeiter=rows, dept_order=DEPT_ORDER)

@app.route('/api/mitarbeiter')
def api_mitarbeiter():
    conn = db.get_db()
    rows = conn.execute('SELECT name FROM mitarbeiter ORDER BY name').fetchall()
    conn.close()
    return jsonify([r['name'] for r in rows])

if __name__ == '__main__':
    db.init_db()
    app.run(debug=True, host='0.0.0.0', port=5000)
