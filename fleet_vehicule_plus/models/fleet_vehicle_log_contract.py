from odoo import models, fields


class FleetVehicleLogContract(models.Model):
    _inherit = 'fleet.vehicle.log.contract'

    # Valeur résiduelle HT (en plus du montant mensuel natif)
    x_residual_value_ht = fields.Monetary(
        string="Valeur résiduelle HT",
        currency_field='currency_id',
        help="Valeur résiduelle hors taxes prévue à la fin du contrat de leasing.",
    )

    # Indicateur de main levée
    x_main_levee_done = fields.Boolean(
        string='Main levée effectuée',
        help="Cocher quand la main levée du leasing a été effectuée pour ce contrat.",
    )
    
    # cost_generated = fields.Float(string="Mensualité HT")
