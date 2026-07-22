# __manifest__.py
{
    'name': 'Fleet Vehicle Plus',
    'version': '1.0',
    'summary': 'Extension of Fleet module with custom views',
    'description': 'Inherits fleet.vehicle and provides only form, list, and kanban views',
    'category': 'Human Resources/Fleet',
    'author': 'Your Name',
    'depends': ['fleet','building'],  # CRITICAL: this tells Odoo we need the fleet module
    'data': [
        'security/ir.model.access.csv',
        'data/fleet_cron.xml',
        'views/fleet_vehicle_views.xml',
        'views/fleet_vehicle_log_contract_views.xml',  # ← Nouveau
        'report/fleet_authorization_report.xml',
    ],
    'installable': True,
    'application': False,
    'license': 'LGPL-3',
}