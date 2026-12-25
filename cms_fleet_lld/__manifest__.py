# -*- coding: utf-8 -*-
{
    'name': 'CMS - Parc LLD',
    'version': '15.0.1.0.0',
    'summary': 'Gestion des véhicules en location longue durée (LLD)',
    'description': """
Extension de fleet_vehicule_plus pour le parc LLD :
- mode d'acquisition Achat / LLD et état LLD (barre d'état dédiée) ;
- date d'attribution, fonction du conducteur, ville du chantier ;
- groupe « Contrat LLD » (champs related du contrat de leasing en cours) ;
- durée et kilométrage contractuels sur le contrat ;
- champs Achat masqués pour les véhicules LLD ;
- script d'import du parc (scripts/import_parc_lld.py).
""",
    'category': 'Human Resources/Fleet',
    'author': 'CMS',
    'depends': ['fleet', 'fleet_vehicule_plus'],
    'data': [
        'views/fleet_vehicle_views.xml',
        'views/fleet_contract_views.xml',
        # 'views/building_site_views.xml',  # bloqué : vue building_account cassée (invoice_viewer_ids)
    ],
    'post_init_hook': 'post_init_hook',
    'installable': True,
    'application': False,
    'license': 'LGPL-3',
}
