# -*- coding: utf-8 -*-
from odoo import models, api


class BuildingSite(models.Model):
    _inherit = 'building.site'

    @api.model
    def name_search(self, name='', args=None, operator='ilike', limit=100):
        """
        Surcharge de la recherche pour permettre de trouver un chantier
        par son code (number) en plus de son nom (name).
        Exemple : taper "APRM" trouve le chantier dont number = "APRM"
        ou dont name contient "APRM".
        """
        args = args or []
        if name:
            # Recherche : (name CONTIENT le terme) OU (number CONTIENT le terme)
            domain = ['|',
                      ('name', operator, name),
                      ('number', operator, name)]
            records = self.search(domain + args, limit=limit)
            return records.name_get()
        # Si pas de terme de recherche, comportement standard
        return super().name_search(name=name, args=args, operator=operator, limit=limit)