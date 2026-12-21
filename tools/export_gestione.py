#!/usr/bin/env python3
"""Esporta dal planner i dati per la webapp Le Maree gestione (booknow.lemareedicarloforte.it/gestione).

Uso:
    python3 export_gestione.py PLANNER.xlsx DISPONIBILITA.json USCITA.json

- PLANNER.xlsx: il booking planner attivo (solo lettura, con i valori calcolati salvati da Excel).
- DISPONIBILITA.json: data/disponibilita.json di questo repository (appartamenti, tariffe, aperture).
- USCITA.json: il file da importare nella webapp (Admin > Importa dal planner).

ATTENZIONE: il file prodotto contiene dati degli ospiti (nomi, telefoni, importi).
Non va MAI aggiunto a questo repository: tenerlo in OneDrive e caricarlo solo nella webapp.
"""
import datetime
import json
import sys

import openpyxl


def d(v):
    return v.strftime('%Y-%m-%d') if isinstance(v, (datetime.date, datetime.datetime)) else None


def n(v):
    return round(v, 2) if isinstance(v, (int, float)) else v


def main(planner, disp_path, out_path):
    wb = openpyxl.load_workbook(planner, data_only=True, read_only=True)
    rows = list(wb['RICHIESTE'].iter_rows(min_row=4, values_only=True))
    ix = {k: i for i, k in enumerate(rows[0]) if k}
    richieste = []
    for r in rows[1:]:
        g = lambda k: r[ix[k]]
        if not g('Appartamento') or not g('Arrivo'):
            continue
        richieste.append({
            'id': g('ID'), 'richiesta': d(g('Data richiesta')), 'nome': g('Richiedente'),
            'telefono': g('Telefono'), 'canale': g('Canale'), 'adulti': g('Adulti'),
            'bambini': g('Bambini'), 'ospiti': g('Tot. persone'), 'appartamento': g('Appartamento'),
            'checkin': d(g('Arrivo')), 'checkout': d(g('Partenza')), 'notti': g('Notti'),
            'stato': g('Stato'), 'controlli': g('Controlli'), 'stagione': g('Stagione'),
            'totale': n(g('Totale €')), 'acconto': n(g('Acconto €')), 'saldo': n(g('Saldo €')),
            'commissione': n(g('Commissione canale €')), 'netto': n(g('Netto €')), 'note': g('Note'),
        })
    # Vista staff: solo confermate, senza importi, telefoni e note interne.
    staff = [{k: r[k] for k in ('id', 'nome', 'ospiti', 'bambini', 'appartamento', 'checkin',
                                'checkout', 'notti', 'canale')}
             for r in richieste if r['stato'] == 'Confermata']
    disp = json.load(open(disp_path, encoding='utf-8'))
    apts = [{'name': a['name'], 'ordine': i, 'guests': a['guests'], 'rates': a['rates'],
             'cleaning': a['cleaning'], 'min': a['min'], 'hours': a['hours'],
             'avail': a['avail'], 'start': disp['start']}
            for i, a in enumerate(disp['apartments'])]
    out = {'generato': datetime.datetime.now().isoformat(timespec='minutes'),
           'fonte': planner.split('/')[-1], 'apts': apts, 'richieste': richieste, 'staff': staff}
    json.dump(out, open(out_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'{len(richieste)} richieste ({len(staff)} confermate), {len(apts)} appartamenti -> {out_path}')


if __name__ == '__main__':
    main(*sys.argv[1:4])
