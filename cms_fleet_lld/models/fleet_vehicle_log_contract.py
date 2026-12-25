# -*- coding: utf-8 -*-
from odoo import fields, models


class FleetVehicleLogContract(models.Model):
    _inherit = 'fleet.vehicle.log.contract'

    x_duree_mois = fields.Integer(
        string='Durée (mois)',
        help="Durée contractuelle du leasing, en mois.",
    )
    x_km_contractuel = fields.Integer(
        string='Km contractuel',
        help="Kilométrage total prévu au contrat de leasing.",
    )
