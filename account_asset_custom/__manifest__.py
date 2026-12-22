{
    'name': 'Account Asset Plus - Customizations',
    'version': '15.0.1.0.0',
    'summary': 'Adds the "Projet" (building.site) field to fixed assets (Immobilisations)',
    'author': 'CMS',
    'depends': ['account_asset_plus'],   # this guarantees load order
    'data': [
        'views/account_asset_views.xml',
    ],
    'installable': True,
    'application': False,
    'license': 'LGPL-3',
}
