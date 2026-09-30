{
    'name': 'Building Account - Customizations',
    'version': '15.0.1.0.0',
    'summary': 'View customizations on top of building_account',
    'author': 'CMS',
    'depends': ['building_account'],   # this guarantees load order
    'data': [
        'views/account_move_views.xml',
    ],
    'installable': True,
    'application': False,
    'license': 'LGPL-3',
}