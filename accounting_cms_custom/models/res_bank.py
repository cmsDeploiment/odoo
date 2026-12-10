from odoo import fields, models


class ResBank(models.Model):
    _inherit = 'res.bank'

    # Rename the "IF" label (defined in accounting_cms) to "Acronyme"
    if_number = fields.Text(string="Acronyme")
    swift = fields.Text(string="Code Swift")
