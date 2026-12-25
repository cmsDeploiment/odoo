#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Import du parc LLD (onglet "ETAT DES VEHICULES") dans Odoo 15.

  - 1 fleet.vehicle par immatriculation (clé d'unicité = license_plate)
  - 1 fleet.vehicle.log.contract (leasing) par véhicule créé
  - les véhicules déjà présents ne sont JAMAIS modifiés (ils sont sautés)
  - aucune suppression ; aucun hr.employee créé

Usage :
  python3 import_parc_lld.py --dry-run --limit 3        # simulation, rollback
  python3 import_parc_lld.py --dry-run                  # simulation complète
  python3 import_parc_lld.py                            # import réel (commit)

  python3 import_parc_lld.py --complete-lld --dry-run  # complément des LLD déjà importés

--complete-lld : pour un véhicule déjà en base, uniquement s'il est en LLD (x_acquisition_mode='lld')
et a un contrat de leasing, applique les ajouts A-D (état LLD, carburant, date d'attribution,
odomètre/vidange, nettoyage du commentaire). Les véhicules Achat ne sont JAMAIS modifiés.

Le mode réel s'exécute dans une seule transaction : erreur => rien n'est commité.
"""
import argparse
import csv
import datetime
import os
import re
import sys
import unicodedata

ODOO_ROOT = '/data/instances/prod/odoo'
sys.path.insert(0, ODOO_ROOT)

import openpyxl  # noqa: E402
from markupsafe import Markup  # noqa: E402

SHEET = 'ETAT DES VEHICULES'
COLS = {  # index des colonnes (ligne d'en-tête 1)
    'contrat': 0, 'modele': 1, 'immat': 3, 'beneficiaire': 4, 'fonction': 5,
    'ville': 6, 'puissance': 7, 'debut': 8, 'fin': 9, 'duree': 10, 'km': 11,
    'genre': 12, 'loyer': 13, 'prestataire': 14, 'km_vidange': 15,
    'date_vidange': 16, 'remarques': 17,
}

# Ligne de regroupement (colonne Modele sans Immat) -> code building.site (champ number).
# Seules les correspondances CONFIRMEES sont renseignées. None = pas de chantier.
# Groupe sans chantier -> x_building_site_id vide, x_affectation_type='parking' (2e passe).
SITE_MAP = {
    'BIR ANZARAN': 'BAWF',
    'SATT': 'SATT',
    'EXTENSION MELLOUSSA': 'EPMT',
    'CEVM': 'CEVM',
    'STATION DESSALEMENT NADOR': 'SALN',
    'MRMM': 'MRMM',
    'RMA': 'HRMA',
    'LGV': 'LGV1',
    'RMR': 'HRMR',
    'SIEGE': 'SIEG',
    'OCE': 'BOCE',
    'AWB': 'TAWB',
    'AFTISSATE': 'PAWF',
    'BOUJDOUR': 'PBWF',
    'SAFIEC': 'CRCS',
    'STADE HASSAN II': 'SH2E',
    'MUC': 'HH2C',
    'PARKING SIEGE': None,
}

# Doublons d'immatriculation dans le fichier : immat -> ligne Excel à conserver.
DUP_KEEP = {
    'WW037672': 28,   # confirmé : L28 JORTI (Boujdour) ; L106 EL YACOUBI (Siège) sautée
}

# Corrections de dates validées : immat -> (champ, valeur attendue dans le fichier, valeur corrigée)
DATE_FIX = {
    '30855-Y-6': [('debut', datetime.date(2023, 4, 28), datetime.date(2026, 4, 28))],   # L21
    '31567-Y-6': [('debut', datetime.date(2023, 4, 28), datetime.date(2026, 4, 28))],   # L38
    '35823-Y-6': [('fin', datetime.date(2026, 6, 17), datetime.date(2030, 6, 17))],     # L54
}

FUEL_SHEET = 'TYPE DE CARBURANT'   # nom réel avec espace final : recherche par nom normalisé
# Type de carburant (feuille) -> fleet.vehicle.fuel_type. Valeur absente du dict = non renseigné + logué.
FUEL_MAP = {
    'DIESEL': 'diesel',
    'ESSENCE': 'gasoline',
    'HYBRIDE': 'full_hybrid_gasoline',   # Haval Jolion / H6 HEV = hybride essence (« Hybrid Gasoline »)
}
SERVICE_VIDANGE = 'Vidange'

FUZZY_MAX_DIST = 2   # les 10 matchs flous du dry-run du 22/12/2026 ont été validés
FUZZY_MIN_TOKEN_LEN = 4

LEASING_PARTNERS = {'WAFA LLD': 'WAFA LLD', 'CHAABI LLD': 'CHAABI LLD'}

# (mot-clé dans la désignation, marque, modèle Odoo) — premier match gagnant
MODEL_RULES = [
    ('SANDERO STEPWAY', 'Dacia', 'STEPWAY'),
    ('SANDERO', 'Dacia', 'SANDERO'),
    ('DUSTER', 'Dacia', 'DUSTER'),
    ('SELTOS', 'Kia', 'SELTOS'),
    ('SPORTAGE', 'Kia', 'SPORTAGE'),
    ('KODIAQ', 'Skoda', 'KODIAQ'),
    ('KARDIAN', 'Renault', 'KARDIAN'),
    ('JOLION', 'Haval', 'JOLION'),
    ('H6', 'Haval', 'H6'),
    ('TIGUAN', 'Volkswagen', 'TIGUAN'),
]


def norm(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return re.sub(r'[^A-Z0-9]+', ' ', s).strip()


def lev(a, b):
    if a == b:
        return 0
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def norm_plate(s):
    return re.sub(r'[^A-Z0-9]', '', str(s or '').upper())


def clean(v):
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    return None


def to_number(v):
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        s = v.replace(' ', '').replace('\xa0', '').replace(',', '.')
        try:
            return float(s)
        except ValueError:
            return None
    return None


def read_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[SHEET]
    group = None
    for idx, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        r = list(r) + [None] * 20
        immat = clean(r[COLS['immat']])
        if not immat:
            label = clean(r[COLS['modele']])
            if label and not str(label).upper().startswith('TOTAL'):
                group = str(label)
            continue
        row = {k: clean(r[i]) for k, i in COLS.items()}
        row['line'] = idx
        row['group'] = group
        yield row


def clean_contract_notes(html):
    """Retire Durée / Kilométrage contractuel des notes (désormais x_duree_mois / x_km_contractuel)
    et répare la ligne « Bénéficiaire (Excel) » enregistrée échappée par la passe du 23/12."""
    s = str(html or '')
    s = re.sub(r'&lt;p&gt;(Bénéficiaire \(Excel\) : .*?)&lt;/p&gt;', r'<p>\1</p>', s)
    s = re.sub(r'Durée : [^<]*?mois<br\s*/?>', '', s)
    s = re.sub(r'Kilométrage contractuel : [^<]*?km<br\s*/?>', '', s)
    return s


def to_int(v):
    n = to_number(v)
    return int(n) if n else 0


def read_fuel_sheet(path):
    """Feuille TYPE DE CARBURANT : immat -> {fuel, attribution, line}."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    names = [n for n in wb.sheetnames if norm(n) == norm(FUEL_SHEET)]
    if not names:
        raise SystemExit('Feuille %r introuvable' % FUEL_SHEET)
    ws = wb[names[0]]
    out = {}
    for idx, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        r = list(r) + [None] * 5
        plate = clean(r[4])
        if not plate:
            continue
        out[norm_plate(plate)] = {'fuel': norm(r[2]), 'attribution': to_date(r[3]), 'line': idx}
    return out


class Importer:
    def __init__(self, env, out, fuel_data=None, complete_lld=False, odo_fallback='contract', clear_state_id=False,
                 scope='all', fill_site_city=False):
        self.env = env
        self.scope = scope
        self.fill_site_city = fill_site_city
        self.city_votes = {}
        self.city_report = []
        self.odo_fallback = odo_fallback
        self.export_date = None
        self.clear_state_id = clear_state_id
        self.fuel_data = fuel_data or {}
        self.complete_lld = complete_lld
        self.vidange_type = None
        self.created_service_type = False
        self.out = out
        self.report = []
        self.created_models = []
        self.created_partners = []
        today = datetime.date.today()
        self.today = today
        Emp = env['hr.employee']
        self.emp_tokens = [(e, set(norm(e.name).split())) for e in Emp.search([])]
        V = env['fleet.vehicle'].with_context(active_test=False)
        self.existing = {norm_plate(v.license_plate): v for v in V.search([('license_plate', '!=', False)])}
        self.seen = {}
        if 'x_acquisition_mode' not in V._fields:
            raise SystemExit("Champ fleet.vehicle.x_acquisition_mode absent : installer cms_fleet_lld d'abord.")
        self.emp_names = [(e, norm(e.name).split()) for e in Emp.search([])]
        C = env['fleet.vehicle.log.contract']
        checks = [(V, 'x_lld_state'), (V, 'x_attribution_date'), (C, 'x_duree_mois'), (C, 'x_km_contractuel'),
                  (env['building.site'], 'x_city')]
        for model, f in checks:
            if f not in model._fields:
                raise SystemExit("Champ %s.%s absent : installer cms_fleet_lld d'abord." % (model._name, f))

    # ---------- résolution ----------
    def match_employee(self, name):
        toks = set(norm(name).split())
        if not toks:
            return None, 'vide'
        cands = [e for e, et in self.emp_tokens if toks <= et]
        if len(cands) == 1:
            return cands[0], 'OK'
        if cands:
            return None, 'AMBIGU (%s)' % ', '.join(c.name for c in cands[:5])
        return self.fuzzy_employee(norm(name).split())

    def fuzzy_employee(self, xt):
        """Passe floue conservatrice : distance d'édition <= 2 ET candidat unique."""
        if not xt or any(len(t) < FUZZY_MIN_TOKEN_LEN for t in xt if len(xt) == 1):
            return None, 'INTROUVABLE'
        hits = []
        for e, et in self.emp_names:
            if len(et) < len(xt):
                continue
            # chaque token Excel apparié à un token distinct de l'employé (glouton sur la distance)
            pool, total = list(et), 0
            for t in sorted(xt, key=len, reverse=True):
                best = min(pool, key=lambda u: lev(t, u))
                total += lev(t, best)
                pool.remove(best)
                if total > FUZZY_MAX_DIST:
                    break
            d = min(total, lev(''.join(xt), ''.join(et)))
            if d <= FUZZY_MAX_DIST:
                hits.append((d, e))
        if len(hits) == 1:
            return hits[0][1], 'FLOU d=%s' % hits[0][0]
        if hits:
            return None, 'INTROUVABLE (flou ambigu : %s)' % ', '.join('%s d=%s' % (e.name, d) for d, e in hits[:5])
        return None, 'INTROUVABLE'

    def employee_partner(self, emp):
        """Partner individuel du conducteur, trouvé par e-mail pro (unique), sans en créer.
        NB : address_home_id n'est PAS utilisé : tous les employés partagent le partner
        'CMS_NDF_EMPS'. Le conducteur du contrat (purchaser_id) est un related de
        vehicle_id.driver_id ; purchaser_employee_id (related driver_employee_id, calculé via
        address_home_id) restera donc vide."""
        P = self.env['res.partner']
        if not emp or not emp.work_email:
            return P
        p = P.search([('email', '=ilike', emp.work_email.strip())])
        if len(p) == 1 and p.name != 'CMS_NDF_EMPS':
            return p
        return P

    def match_site(self, group, ville):
        Site = self.env['building.site']
        key = norm(group)
        for g, code in SITE_MAP.items():
            if norm(g) == key:
                if not code:
                    return Site, 'sans chantier (groupe %s)' % group
                s = Site.search([('number', '=ilike', code)])
                if not s:
                    s = Site.search([('number', '=ilike', code + '%')])
                if len(s) == 1:
                    return s, 'OK via groupe %s' % group
                return Site, 'ERREUR code %s : %d résultat(s)' % (code, len(s))
        return Site, 'non mappé, 2e passe (groupe %s)' % group

    def get_model(self, label):
        n = norm(label)
        for kw, brand_name, model_name in MODEL_RULES:
            if kw in n:
                Brand = self.env['fleet.vehicle.model.brand']
                brand = Brand.search([('name', '=ilike', brand_name)], limit=1)
                if not brand:
                    brand = Brand.create({'name': brand_name})
                    self.created_models.append('marque %s' % brand_name)
                Model = self.env['fleet.vehicle.model']
                model = Model.search([('brand_id', '=', brand.id), ('name', '=ilike', model_name)], limit=1)
                if not model:
                    model = Model.create({'brand_id': brand.id, 'name': model_name, 'vehicle_type': 'car'})
                    self.created_models.append('%s %s' % (brand_name, model_name))
                return model
        raise ValueError('Modèle non reconnu : %r' % label)

    def get_leasing_partner(self, name):
        if not name:
            return self.env['res.partner']
        key = norm(name)
        target = LEASING_PARTNERS.get(key, name)
        P = self.env['res.partner']
        p = P.search([('name', '=ilike', target), ('is_company', '=', True)], limit=1) or \
            P.search([('name', '=ilike', target)], limit=1)
        if not p:
            p = P.create({'name': target, 'is_company': True})
            self.created_partners.append(target)
        return p

    # ---------- ajouts A-D ----------
    def get_vidange_type(self):
        if not self.vidange_type:
            T = self.env['fleet.service.type']
            self.vidange_type = T.search([('name', '=ilike', SERVICE_VIDANGE)], limit=1)
            if not self.vidange_type:
                self.vidange_type = T.create({'name': SERVICE_VIDANGE, 'category': 'service'})
                self.created_service_type = True
        return self.vidange_type

    @staticmethod
    def build_comment(row):
        """x_comment_general : Fonction et Remarques uniquement."""
        lines = []
        if row['fonction']:
            lines.append('Fonction bénéficiaire : %s' % row['fonction'])
        remarks = [row['remarques']] if row['remarques'] else []
        # texte saisi dans la colonne kilométrage (ex. 'EX VEHICULE DOUBBI') = remarque
        if row['km_vidange'] and to_number(row['km_vidange']) is None:
            remarks.append(str(row['km_vidange']))
        if remarks:
            lines.append('Remarques : %s' % ' ; '.join(remarks))
        return '\n'.join(lines)

    def extras_vals(self, row, key, rep, alerts):
        """Valeurs véhicule A, C, D (+ commentaire)."""
        vals = {'x_lld_state': 'affecte', 'x_comment_general': self.build_comment(row)}
        if self.clear_state_id:
            vals['state_id'] = False   # LLD : l'état standard (défaut 'EN PANNE') est vidé
        rep['x_lld_state'] = 'affecte'
        fd = self.fuel_data.get(key)
        if not fd:
            rep['carburant'] = 'ABSENT de la feuille carburant'
            rep['date_attribution'] = 'ABSENT de la feuille carburant'
            alerts.append('immat absente de la feuille carburant')
            return vals
        fuel = FUEL_MAP.get(fd['fuel'])
        if fuel:
            vals['fuel_type'] = fuel
            rep['carburant'] = '%s -> %s' % (fd['fuel'], fuel)
        else:
            rep['carburant'] = 'NON MAPPE (%s)' % (fd['fuel'] or 'vide')
            alerts.append('carburant non mappé : %s' % (fd['fuel'] or 'vide'))
        if fd['attribution']:
            vals['x_attribution_date'] = fd['attribution']
            rep['date_attribution'] = fd['attribution'].isoformat()
        else:
            rep['date_attribution'] = 'MANQUANTE'
            alerts.append("date d'attribution manquante")
        return vals

    def apply_odometer(self, vehicle, row, contract_start, rep, alerts):
        """B : relevé d'odomètre via un log de service Vidange (le service crée l'odomètre)."""
        km = to_number(row['km_vidange'])
        if km is None or km <= 0:
            rep['odometre'] = 'non (kilométrage vide/non numérique)'
            return
        date = to_date(row['date_vidange'])
        src = 'DATE vidange'
        if not date:
            if self.odo_fallback == 'skip':
                rep['odometre'] = 'NON (%s km sans DATE, option skip)' % int(km)
                alerts.append('kilométrage %s sans DATE : odomètre non créé' % int(km))
                return
            if self.odo_fallback == 'export' and self.export_date:
                date, src = self.export_date, "date d'export du fichier"
            elif self.odo_fallback == 'today':
                date, src = self.today, "date d'import"
            else:
                date, src = contract_start, 'début contrat'
        if not date:
            rep['odometre'] = 'NON (%s km sans date)' % int(km)
            alerts.append('kilométrage %s sans date : odomètre non créé' % int(km))
            return
        Odo = self.env['fleet.vehicle.odometer']
        if Odo.search_count([('vehicle_id', '=', vehicle.id), ('value', '=', km)]):
            rep['odometre'] = 'déjà présent (%s km)' % int(km)
            return
        svc = self.env['fleet.vehicle.log.services'].create({
            'vehicle_id': vehicle.id,
            'service_type_id': self.get_vidange_type().id,
            'date': date,
            'odometer': km,
            'state': 'done',
            'notes': 'Dernière vidange (import PARC LLD)',
        })
        rep['odometre'] = '%s km le %s (%s) - service id %s / odomètre id %s' % (
            int(km), date.isoformat(), src, svc.id, svc.odometer_id.id)

    def complete_existing(self, v, row, key, rep, alerts):
        """--complete-lld : ajouts A-D sur un LLD déjà importé."""
        contract = v.log_contracts.filtered(lambda c: c.insurer_id)[:1]
        emp = v.x_driver_employee_id
        if self.scope == 'all':
            vals = self.extras_vals(row, key, rep, alerts)
            v.write(vals)
            if contract and row['beneficiaire'] and not emp and 'Bénéficiaire (Excel)' not in (contract.notes or ''):
                contract.notes = Markup(str(contract.notes or '')) + Markup('<p>%s</p>') % (
                    'Bénéficiaire (Excel) : %s' % row['beneficiaire'])
            self.apply_odometer(v, row, contract.start_date if contract else None, rep, alerts)
        else:
            rep.update(x_lld_state='(inchangé)', carburant='(inchangé)', date_attribution='(inchangé)',
                       odometre='(inchangé)')
        if contract:
            self.update_contract(contract, row, rep, alerts)
        else:
            alerts.append('aucun contrat de leasing trouvé')
        self.vote_city(v.x_building_site_id, row)
        rep['employe'] = 'inchangé -> %s' % (emp.name or '-')
        rep['chantier'] = 'inchangé -> %s' % (v.x_building_site_id.display_name or '-')
        rep.update(action='COMPLETE', vehicule_id=v.id, contrat_id=contract.id or '', alertes='; '.join(alerts))
        rep['_detail'] = (v, contract)
        return rep

    def update_contract(self, contract, row, rep, alerts):
        duree, km = to_int(row['duree']), to_int(row['km'])
        old = str(contract.notes or '')
        new = clean_contract_notes(old)
        vals = {}
        if contract.x_duree_mois != duree:
            vals['x_duree_mois'] = duree
        if contract.x_km_contractuel != km:
            vals['x_km_contractuel'] = km
        if new != old:
            vals['notes'] = Markup(new)
        if vals:
            contract.write(vals)
        rep['duree_mois'] = duree or 'VIDE'
        rep['km_contractuel'] = km or 'VIDE'
        rep['notes_nettoyees'] = ('oui' + (' + HTML réparé' if '&lt;p&gt;' in old else '')) if new != old else 'non (déjà propres)'
        if not duree or not km:
            alerts.append('durée/km manquant dans le fichier')

    def vote_city(self, site, row):
        if site and row['ville']:
            self.city_votes.setdefault(site.id, {}).setdefault(norm(row['ville']), 0)
            self.city_votes[site.id][norm(row['ville'])] += 1

    def apply_site_cities(self):
        """x_city = ville majoritaire de l'Excel pour le chantier, seulement si x_city est vide."""
        Site = self.env['building.site']
        for site_id, votes in sorted(self.city_votes.items()):
            site = Site.browse(site_id)
            city = max(votes, key=votes.get)
            detail = ', '.join('%s x%d' % (c, n) for c, n in sorted(votes.items(), key=lambda x: -x[1]))
            if site.x_city:
                action = 'déjà renseignée (%s), inchangée' % site.x_city
            else:
                site.x_city = city
                action = 'renseignée'
            self.city_report.append((site.number.strip(), site.name, city, detail, action))

    # ---------- traitement ----------
    def process(self, row):
        rep = {'ligne': row['line'], 'immat': row['immat'], 'beneficiaire': row['beneficiaire'] or '',
               'action': '', 'vehicule_id': '', 'contrat_id': '', 'employe': '', 'chantier': '',
               'alertes': '', 'corrections': '', 'a_completer': '', 'conducteur_contrat': '',
               'x_lld_state': '', 'carburant': '', 'date_attribution': '', 'odometre': '',
               'duree_mois': '', 'km_contractuel': '', 'notes_nettoyees': ''}
        alerts = []
        key = norm_plate(row['immat'])
        keep = {norm_plate(k): v for k, v in DUP_KEEP.items()}.get(key)
        if keep and keep != row['line']:
            rep.update(action='SAUTE (doublon fichier, ligne %s conservée)' % keep)
            return rep
        if key in self.existing:
            v = self.existing[key]
            if self.complete_lld and v.x_acquisition_mode == 'lld' and v.log_contracts.filtered('insurer_id'):
                return self.complete_existing(v, row, key, rep, alerts)
            rep.update(action='SAUTE (existe déjà en base, id %s, %s)' % (v.id, v.x_acquisition_mode), vehicule_id=v.id)
            return rep
        if key in self.seen:
            rep.update(action='SAUTE (doublon dans le fichier, cf. ligne %s)' % self.seen[key])
            return rep
        self.seen[key] = row['line']

        model = self.get_model(row['modele'])
        emp, emp_status = self.match_employee(row['beneficiaire'])
        partner = self.employee_partner(emp)
        site, site_status = self.match_site(row['group'], row['ville'])
        rep['employe'] = '%s -> %s' % (emp_status, emp.name if emp else '-')
        rep['chantier'] = '%s -> %s' % (site_status, ('[%s] %s' % (site.number, site.name)) if site else '-')

        debut, fin = to_date(row['debut']), to_date(row['fin'])
        corrections = []
        for fname, expected, fixed in {norm_plate(k): v for k, v in DATE_FIX.items()}.get(key, []):
            cur = debut if fname == 'debut' else fin
            if cur == expected:
                corrections.append('%s %s -> %s' % (fname, cur, fixed))
                if fname == 'debut':
                    debut = fixed
                else:
                    fin = fixed
            else:
                alerts.append('correction %s non appliquée (valeur fichier %s != %s attendu)' % (fname, cur, expected))
        rep['corrections'] = '; '.join(corrections)
        duree, km = row['duree'], to_number(row['km'])
        loyer = to_number(row['loyer'])
        a_completer = []
        if not debut or not fin:
            a_completer.append('dates')
        if loyer is None:
            a_completer.append('mensualité')
        rep['a_completer'] = ', '.join(a_completer)
        if not debut or not fin:
            alerts.append('dates manquantes')
        elif fin <= debut:
            alerts.append('Fin <= Début')
        elif duree and abs((fin - debut).days / 30.44 - duree) > 3:
            alerts.append('écart Début/Fin vs Durée %s mois' % duree)
        if loyer is None:
            alerts.append('loyer manquant')
        if not row['contrat']:
            alerts.append('N° contrat vide')

        vvals = {
            'model_id': model.id,
            'license_plate': row['immat'],
            'horsepower_tax': to_number(row['puissance']) or 0.0,
            'horsepower': int(to_number(row['puissance']) or 0),  # libellé UI « Puissance fiscale »
            'x_acquisition_mode': 'lld',
            'x_driver_employee_id': emp.id if emp else False,
            'driver_id': partner.id if partner else False,
            'x_building_site_id': site.id if site else False,
            'x_affectation_type': 'site' if site else 'parking',
        }
        vvals.update(self.extras_vals(row, key, rep, alerts))
        vehicle = self.env['fleet.vehicle'].create(vvals)

        if debut and debut > self.today:
            state = 'futur'
        elif fin and fin < self.today:
            state = 'expired'
        else:
            state = 'open'
        notes = ('<p><b>A COMPLETER : %s</b></p>' % ', '.join(a_completer)) if a_completer else ''
        if corrections:
            notes += '<p>Dates corrigées à l\'import : %s</p>' % '; '.join(corrections)
        if row['beneficiaire'] and not emp:
            notes += '<p>Bénéficiaire (Excel) : %s</p>' % row['beneficiaire']
        notes += '<p>Genre : %s<br/>Désignation : %s</p>' % (row['genre'] or '-', row['modele'])
        cvals = {
            'vehicle_id': vehicle.id,
            'insurer_id': self.get_leasing_partner(row['prestataire']).id or False,
            'ins_ref': str(row['contrat']) if row['contrat'] else False,
            'cost_generated': loyer or 0.0,
            'cost_frequency': 'no',  # loyer = référence, pas de coût récurrent
            'start_date': debut or False,
            'expiration_date': fin or False,
            'notes': notes,
            'state': state,
            'x_duree_mois': to_int(duree),
            'x_km_contractuel': to_int(km),
        }
        contract = self.env['fleet.vehicle.log.contract'].create(cvals)
        self.apply_odometer(vehicle, row, debut, rep, alerts)
        rep['duree_mois'] = to_int(duree) or 'VIDE'
        rep['km_contractuel'] = to_int(km) or 'VIDE'
        self.vote_city(site, row)

        rep['conducteur_contrat'] = contract.purchaser_id.name or ''
        if emp and not partner:
            alerts.append('pas de partner individuel (e-mail pro) : conducteur du contrat vide')
        rep.update(action='CREE', vehicule_id=vehicle.id, contrat_id=contract.id, alertes='; '.join(alerts))
        rep['_detail'] = (vehicle, contract)
        return rep

    def run(self, rows, verbose):
        for row in rows:
            self.env.cr.execute('SAVEPOINT lld_row')
            try:
                rep = self.process(row)
                self.env.cr.execute('RELEASE SAVEPOINT lld_row')
            except Exception as e:  # noqa: BLE001
                self.env.cr.execute('ROLLBACK TO SAVEPOINT lld_row')
                self.env.clear()
                rep = {'ligne': row['line'], 'immat': row['immat'], 'beneficiaire': row['beneficiaire'] or '',
                       'action': 'ERREUR : %s' % e, 'vehicule_id': '', 'contrat_id': '',
                       'employe': '', 'chantier': '', 'alertes': '', 'corrections': '', 'a_completer': '',
                       'conducteur_contrat': '', 'x_lld_state': '', 'carburant': '', 'date_attribution': '',
                       'odometre': '', 'duree_mois': '', 'km_contractuel': '', 'notes_nettoyees': ''}
            self.report.append(rep)
            if verbose:
                self.print_row(rep)
        if self.fill_site_city:
            self.apply_site_cities()

    @staticmethod
    def print_row(rep):
        print('-' * 100)
        print('Ligne %(ligne)s  %(immat)s  [%(action)s]' % rep)
        det = rep.get('_detail')
        if not det:
            return
        v, c = det
        print('  VEHICULE  id=%s  %s' % (v.id, v.name))
        print('    model_id=%s/%s  license_plate=%s  horsepower_tax=%s' % (
            v.model_id.brand_id.name, v.model_id.name, v.license_plate, v.horsepower_tax))
        print('    x_driver_employee_id=%s  driver_id=%s' % (v.x_driver_employee_id.name or '-', v.driver_id.name or '-'))
        print('    x_affectation_type=%s  x_building_site_id=%s' % (v.x_affectation_type, v.x_building_site_id.display_name or '-'))
        print('    x_acquisition_mode=%s  horsepower=%s' % (v.x_acquisition_mode, v.horsepower))
        print('    x_comment_general=%s' % (v.x_comment_general or '').replace('\n', ' | '))
        print('    x_lld_state=%s  state_id=%s  fuel_type=%s  x_attribution_date=%s  odometer=%s' % (
            v.x_lld_state, v.state_id.name or '-', v.fuel_type, v.x_attribution_date, v.odometer))
        print('  Carburant : %s | Attribution : %s | Odomètre : %s' % (rep['carburant'], rep['date_attribution'], rep['odometre']))
        if not c:
            return
        print('  CONTRAT   id=%s  %s' % (c.id, c.name))
        print('    insurer_id (Société de Leasing)=%s [id %s]  ins_ref (N° dossier)=%s' % (c.insurer_id.name, c.insurer_id.id, c.ins_ref or '-'))
        print('    cost_generated (Mensualité HT)=%s  cost_frequency=%s' % (c.cost_generated, c.cost_frequency))
        print('    start_date (1re mensualité)=%s  expiration_date (dernière)=%s  state=%s' % (c.start_date, c.expiration_date, c.state))
        print('    purchaser_employee_id=%s  purchaser_id=%s  cost_subtype_id=%s' % (
            c.purchaser_employee_id.name or '-', c.purchaser_id.name or '-', c.cost_subtype_id.name or '-'))
        print('    x_duree_mois=%s  x_km_contractuel=%s' % (c.x_duree_mois, c.x_km_contractuel))
        print('    notes=%s' % re.sub('<[^>]+>', ' | ', str(c.notes or '')).strip(' |'))
        print('  Employé : %s' % rep['employe'])
        print('  Chantier: %s' % rep['chantier'])
        if rep['corrections']:
            print('  CORRIGE : %s' % rep['corrections'])
        if rep['a_completer']:
            print('  A COMPLETER : %s' % rep['a_completer'])
        if rep['alertes']:
            print('  ALERTES : %s' % rep['alertes'])

    def summary(self):
        r = self.report
        created = [x for x in r if x['action'] in ('CREE', 'COMPLETE')]
        print('=' * 100)
        print('RAPPORT')
        print('  lignes traitées      : %d' % len(r))
        print('  véhicules traités    : %d (avec contrat : %d)' % (len(created), len([x for x in created if x['contrat_id']])))
        print('  dont créés           : %d' % len([x for x in r if x['action'] == 'CREE']))
        print('  complétés (LLD existants, --complete-lld) : %d' % len([x for x in r if x['action'] == 'COMPLETE']))
        print('  Achat modifiés       : 0 (un véhicule Achat est toujours sauté)')
        print('  sautés               : %d' % len([x for x in r if x['action'].startswith('SAUTE')]))
        print('  erreurs              : %d' % len([x for x in r if x['action'].startswith('ERREUR')]))
        for x in r:
            if x['action'].startswith(('SAUTE', 'ERREUR')):
                print('     L%s %s : %s' % (x['ligne'], x['immat'], x['action']))
        fz = [x for x in created if x['employe'].startswith('FLOU')]
        print('  employé match flou   : %d  (à valider)' % len(fz))
        for x in fz:
            print('     L%s %s %-28s %s' % (x['ligne'], x['immat'], x['beneficiaire'], x['employe']))
        ne = [x for x in created if x['action'] == 'CREE' and not x['employe'].startswith(('OK', 'FLOU'))]
        print('  employé non matché   : %d' % len(ne))
        for x in ne:
            print('     L%s %s %-28s %s' % (x['ligne'], x['immat'], x['beneficiaire'], x['employe']))
        nd = [x for x in created if x['action'] == 'CREE' and x['employe'].startswith(('OK', 'FLOU')) and not x['conducteur_contrat']]
        print('  employé trouvé mais conducteur contrat vide (pas de partner e-mail) : %d' % len(nd))
        for x in nd:
            print('     L%s %s %s' % (x['ligne'], x['immat'], x['employe']))
        dk = [x for x in created if isinstance(x['duree_mois'], int) and isinstance(x['km_contractuel'], int)]
        print('  contrats durée + km renseignés : %d' % len(dk))
        for x in created:
            if x not in dk:
                print('     L%s %s durée=%s km=%s' % (x['ligne'], x['immat'], x['duree_mois'], x['km_contractuel']))
        nn = [x for x in created if str(x['notes_nettoyees']).startswith('oui')]
        print('  notes nettoyées      : %d (dont HTML réparé : %d)' % (
            len(nn), len([x for x in nn if 'réparé' in x['notes_nettoyees']])))
        if self.city_report:
            print('  villes des chantiers :')
            for num, name, city, detail, action in self.city_report:
                print('     [%s] %-45s -> %-12s (%s) %s' % (num, name[:45], city, detail, action))
        if self.scope == 'contracts':
            print('  véhicules            : non modifiés (portée contracts)')
        if self.scope != 'contracts':
            print('  x_lld_state=affecte  : %d' % len([x for x in created if x['x_lld_state'] == 'affecte']))
            fu = [x for x in created if '->' in x['carburant']]
            print('  carburant renseigné  : %d' % len(fu))
            nf = [x for x in created if '->' not in x['carburant']]
            print('  carburant non renseigné : %d' % len(nf))
            for x in nf:
                print('     L%s %s %s' % (x['ligne'], x['immat'], x['carburant']))
            da = [x for x in created if x['date_attribution'][:1].isdigit()]
            print("  date d'attribution   : %d renseignées" % len(da))
            for x in created:
                if not x['date_attribution'][:1].isdigit():
                    print('     L%s %s %s' % (x['ligne'], x['immat'], x['date_attribution']))
            od = [x for x in created if x['odometre'][:1].isdigit()]
            print('  odomètres + services Vidange créés : %d' % len(od))
            for x in created:
                if not x['odometre'][:1].isdigit():
                    print('     L%s %s %s' % (x['ligne'], x['immat'], x['odometre']))
            print("  type de service 'Vidange' : %s" % ('créé' if self.created_service_type else 'existant'))
        ns = [x for x in created if x['action'] == 'CREE' and not x['chantier'].startswith('OK')]
        print('  chantier non matché  : %d' % len(ns))
        for x in ns:
            print('     L%s %s %s' % (x['ligne'], x['immat'], x['chantier']))
        co = [x for x in created if x['corrections']]
        print('  dates corrigées      : %d' % len(co))
        for x in co:
            print('     L%s %s %s' % (x['ligne'], x['immat'], x['corrections']))
        ac = [x for x in created if x['a_completer']]
        print('  contrats à compléter : %d' % len(ac))
        for x in ac:
            print('     L%s %s %s' % (x['ligne'], x['immat'], x['a_completer']))
        al = [x for x in created if x['alertes']]
        print('  alertes de données   : %d' % len(al))
        for x in al:
            print('     L%s %s %s' % (x['ligne'], x['immat'], x['alertes']))
        print('  modèles/marques créés : %s' % (', '.join(self.created_models) or '-'))
        print('  partenaires créés     : %s' % (', '.join(self.created_partners) or '-'))
        with open(self.out, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=[k for k in r[0] if not k.startswith('_')] if r else ['ligne'],
                               extrasaction='ignore', delimiter=';')
            w.writeheader()
            w.writerows(r)
        print('  rapport CSV          : %s' % self.out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--file', default='/data/instances/prod/tmp/PARC LLD (2).xlsx')
    ap.add_argument('-c', '--config', default='/etc/odoo-prod.conf')
    ap.add_argument('-d', '--database', default='db_cms_prod')
    ap.add_argument('--dry-run', action='store_true', help='tout est annulé (rollback) à la fin')
    ap.add_argument('--limit', type=int, default=0, help='nombre de lignes véhicule à traiter')
    ap.add_argument('--quiet', action='store_true', help='pas de détail par ligne')
    ap.add_argument('--report', default=None, help='chemin du rapport CSV')
    ap.add_argument('--odometer-fallback', choices=['contract', 'export', 'today', 'skip'], default='contract',
                    help="date de l'odomètre si DATE vidange vide : début du contrat (défaut), date d'export du fichier "
                         "(dernier enregistrement Excel), date d'import, ou pas d'odomètre")
    ap.add_argument('--clear-lld-state-id', action='store_true',
                    help="vider state_id (état standard) des véhicules LLD traités")
    ap.add_argument('--complete-scope', choices=['all', 'contracts'], default='all',
                    help="--complete-lld : 'all' = ajouts A-D + contrat ; 'contracts' = contrat seul (durée, km, notes)")
    ap.add_argument('--fill-site-city', action='store_true',
                    help="renseigner building.site.x_city (ville majoritaire de l'Excel) si vide")
    ap.add_argument('--complete-lld', action='store_true',
                    help='compléter (A-D) les véhicules LLD déjà importés au lieu de les sauter')
    args = ap.parse_args()

    import odoo
    from odoo.tools import config
    config.parse_config(['-c', args.config, '-d', args.database, '--logfile', '/dev/null', '--no-http'])
    odoo.netsvc.init_logger()

    rows = list(read_rows(args.file))
    if args.limit:
        rows = rows[:args.limit]
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.report or '/data/instances/prod/tmp/import_lld_%s_%s.csv' % ('dryrun' if args.dry_run else 'reel', stamp)

    registry = odoo.registry(args.database)
    cr = registry.cursor()
    try:
        env = odoo.api.Environment(cr, odoo.SUPERUSER_ID, {
            'lang': 'fr_FR', 'tz': 'Africa/Casablanca',
            'tracking_disable': True, 'mail_create_nolog': True, 'mail_notrack': True,
            'mail_auto_subscribe_no_notify': True,
        })
        print('Mode : %s | lignes : %d | base : %s' % ('DRY-RUN (rollback)' if args.dry_run else 'REEL (commit)', len(rows), args.database))
        imp = Importer(env, out, fuel_data=read_fuel_sheet(args.file), complete_lld=args.complete_lld,
                       odo_fallback=args.odometer_fallback, clear_state_id=args.clear_lld_state_id,
                       scope=args.complete_scope, fill_site_city=args.fill_site_city)
        if args.odometer_fallback == 'export':
            mod = openpyxl.load_workbook(args.file, read_only=True).properties.modified
            if not mod:
                raise SystemExit("Date d'export introuvable dans les propriétés du fichier")
            imp.export_date = mod.date()
            print("Date d'export du fichier : %s" % imp.export_date)
        print('Feuille carburant : %d immatriculations | complément LLD : %s' % (len(imp.fuel_data), 'oui' if args.complete_lld else 'non'))
        imp.run(rows, verbose=not args.quiet)
        imp.summary()
        if args.dry_run:
            cr.rollback()
            print('\nDRY-RUN : ROLLBACK effectué, rien n\'a été écrit en base.')
        else:
            cr.commit()
            print('\nCOMMIT effectué.')
    except Exception:
        cr.rollback()
        print('\nERREUR : ROLLBACK effectué, rien n\'a été écrit en base.')
        raise
    finally:
        cr.close()


if __name__ == '__main__':
    main()
