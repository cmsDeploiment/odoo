# -*- coding: utf-8 -*-
from odoo import fields, models


class BuildingSite(models.Model):
    _inherit = 'building.site'

    x_city = fields.Char(string='Ville', help="Ville du chantier.")
