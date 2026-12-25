# -*- coding: utf-8 -*-
from odoo import api, fields, models
from odoo.fields import Date


class FleetVehicle(models.Model):
    _inherit = 'fleet.vehicle'

    x_acquisition_mode = fields.Selection([
        ('achat', 'Achat'),
        ('lld', 'LLD'),
    ], string='Achat / LLD', default='achat', required=True, tracking=True, index=True,
        help="Mode d'acquisition : véhicule en propriété (Achat) ou en location longue durée (LLD).")

    x_lld_state = fields.Selection([
        ('en_attente', "En attente d'affectation"),
        ('affecte', 'Affecté'),
        ('restitue', 'Restitué'),
    ], string='État LLD', tracking=True, index=True,
        help="État d'un véhicule en LLD (remplace l'état standard pour les véhicules LLD).")

    x_attribution_date = fields.Date(
        string="Date d'attribution",
        help="Date d'attribution du véhicule au conducteur actuel.",
    )

    # --- Lecture seule, non stockés : la donnée reste sur l'employé / le chantier / le contrat ---
    # x_driver_employee_id et x_building_site_id sont définis dans fleet_vehicule_plus.
    x_driver_job_id = fields.Many2one(
        related='x_driver_employee_id.job_id', string='Fonction', readonly=True)
    x_site_city = fields.Char(
        related='x_building_site_id.x_city', string='Ville', readonly=True)

    x_active_contract_id = fields.Many2one(
        'fleet.vehicle.log.contract', string='Contrat LLD en cours',
        compute='_compute_active_contract_id',
        help="Contrat de leasing (avec société de leasing) en cours le plus récent ; "
             "à défaut, le plus récent en réception.")
    x_contract_insurer_id = fields.Many2one(
        related='x_active_contract_id.insurer_id', string='Société de Leasing', readonly=True)
    x_contract_ref = fields.Char(
        related='x_active_contract_id.ins_ref', string='N° dossier leasing', readonly=True)
    x_contract_rent = fields.Monetary(
        related='x_active_contract_id.cost_generated', string='Mensualité HT', readonly=True)
    x_contract_start = fields.Date(
        related='x_active_contract_id.start_date', string='Date première mensualité', readonly=True)
    x_contract_end = fields.Date(
        related='x_active_contract_id.expiration_date', string='Date dernière mensualité', readonly=True)
    x_contract_duration = fields.Integer(
        related='x_active_contract_id.x_duree_mois', string='Durée (mois)', readonly=True)
    x_contract_km = fields.Integer(
        related='x_active_contract_id.x_km_contractuel', string='Km contractuel', readonly=True)

    @api.depends('log_contracts.state', 'log_contracts.start_date', 'log_contracts.insurer_id')
    def _compute_active_contract_id(self):
        for vehicle in self:
            leasing = vehicle.log_contracts.filtered(lambda c: c.insurer_id)
            contract = self.env['fleet.vehicle.log.contract']
            for state in ('open', 'futur'):
                cands = leasing.filtered(lambda c: c.state == state)
                if cands:
                    contract = cands.sorted(
                        key=lambda c: (c.start_date or Date.to_date('1900-01-01'), c.id), reverse=True)[:1]
                    break
            vehicle.x_active_contract_id = contract

    # --- Date de mise en circulation : pas de date par défaut (aujourd'hui) pour les LLD ---
    @api.onchange('x_acquisition_mode')
    def _onchange_acquisition_mode_lld(self):
        if self.x_acquisition_mode == 'lld':
            self.acquisition_date = False

    @api.model_create_multi
    def create(self, vals_list):
        for vals in vals_list:
            if vals.get('x_acquisition_mode') == 'lld' and 'acquisition_date' not in vals:
                vals['acquisition_date'] = False
        return super().create(vals_list)
