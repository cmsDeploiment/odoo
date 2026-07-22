# fleet_vehicle_plus/models/fleet_vehicle.py
from odoo import models, fields, api
from dateutil.relativedelta import relativedelta
from odoo.fields import Date


class FleetVehiclePlus(models.Model):
    _inherit = 'fleet.vehicle'  # KEY: this extends the existing model
    
    # Optional: add custom fields
    custom_note = fields.Text(string='Custom Note')
    is_premium = fields.Boolean(string='Premium Vehicle')
    acquisition_date = fields.Date(string="Date de mise en circulation")
    x_affectation_type = fields.Selection([
        ('parking', 'Parking (siège)'),
        ('parking_mg', 'PARKING MG'),
        ('site', 'Chantier'),
    ], string='Affectation', default='parking', required=True)

    x_building_site_id = fields.Many2one(
        comodel_name='building.site',
        string='Chantier',
        help="Chantier auquel le véhicule est affecté.",
        ondelete='set null',
        index=True,
    )

    x_affectation_display = fields.Char(
        string='Affectation',
        compute='_compute_affectation_display',
        store=False,
    )
    
    # 1. Plaque WW provisoire
    x_temp_plate = fields.Char(
        string="Plaque WW (provisoire)",
        help="Numéro d'immatriculation provisoire (WW), avant attribution définitive.",
    )

    # 2. État physique
    x_condition = fields.Selection(
        selection=[
            ('to_diagnose', 'À diagnostiquer'),
            ('bad', 'Mauvais'),
            ('average', 'Moyen'),
            ('good', 'Bon'),
            ('very_good', 'Très bon'),
        ],
        string='État physique',
        default='to_diagnose',
        help="État général du véhicule, évalué visuellement et techniquement.",
    )

    # 3. Date de visite technique
    x_technical_inspection_date = fields.Date(
        string='Date de visite technique',
        help="Date de la prochaine visite technique obligatoire.",
    )

    # 4. Proposition (à vendre, à réformer...)
    x_disposal_proposal = fields.Char(
        string='Proposition',
        help="Proposition formulée par le gestionnaire (ex: 'À vendre validée par le DG').",
    )

    # 5. Commentaire général
    x_comment_general = fields.Text(
        string='Commentaire',
        help="Commentaire général sur le véhicule.",
    )

    # 6. Main levée effectuée
    x_vehicle_age = fields.Char(
        string='Vétusté',
        compute='_compute_vehicle_age',
        store=False,
        help="Âge du véhicule depuis sa mise en circulation, mis à jour automatiquement.",
    )
    x_driver_employee_id = fields.Many2one(
        comodel_name='hr.employee',
        string='Conducteur actuel',
        help="Employé qui conduit ce véhicule.",
    )
    x_driver_civility = fields.Selection([
        ('mr', 'Monsieur'),
        ('mrs', 'Madame'),
    ], string='Civilité conducteur', default='mr')
    x_driver_cin = fields.Char(
        string="CIN du conducteur",
        related='x_driver_employee_id.identification_id',
        store=False,
        readonly=True,
    )
    x_driver_permis = fields.Char(string="Permis de conduire")

    x_km_alert_sent = fields.Boolean(string='Alerte km envoyée', default=False)
    x_age_alert_sent = fields.Boolean(string='Alerte vétusté envoyée', default=False)

    fuel_type = fields.Selection(
            selection=[
                ('diesel', 'Diesel'),
                ('gasoline', 'Gasoline'),
                ('hybrid', 'Hybrid Diesel'),
                ('full_hybrid_gasoline', 'Hybrid Gasoline'),
                ('plug_in_hybrid_diesel', 'Plug-in Hybrid Diesel'),
                ('plug_in_hybrid_gasoline', 'Plug-in Hybrid Gasoline'),
                ('hydrogen', 'Hydrogen'),
                ('electric', 'Electric'),
            ],
            string='Fuel Type',
            help='Fuel Used by the vehicle',
            compute='_compute_model_fields',
            store=True,
            readonly=False,
            ondelete={
                'lpg': 'set default',
                'cng': 'set default',
            },
        )
    @api.depends('x_affectation_type', 'x_building_site_id')
    def _compute_affectation_display(self):
        labels = {'parking': 'Parking (siège)', 'parking_mg': 'PARKING MG'}
        for vehicle in self:
            if vehicle.x_affectation_type == 'site':
                vehicle.x_affectation_display = vehicle.x_building_site_id.name or 'Chantier (non défini)'
            else:
                vehicle.x_affectation_display = labels.get(vehicle.x_affectation_type, '')

    @api.onchange('x_affectation_type')
    def _onchange_affectation_type(self):
        if self.x_affectation_type != 'site':
            self.x_building_site_id = False

    @api.depends('acquisition_date')
    def _compute_vehicle_age(self):
        today = Date.today()
        for vehicle in self:
            if vehicle.acquisition_date:
                delta = relativedelta(today, vehicle.acquisition_date)
                years = delta.years
                months = delta.months
                if years > 0 and months > 0:
                    vehicle.x_vehicle_age = f"{years} an(s) {months} mois"
                elif years > 0:
                    vehicle.x_vehicle_age = f"{years} an(s)"
                elif months > 0:
                    vehicle.x_vehicle_age = f"{months} mois"
                else:
                    vehicle.x_vehicle_age = "Moins d'un mois"
            else:
                vehicle.x_vehicle_age = False
                
    @api.onchange('x_driver_employee_id')
    def _onchange_driver_employee_id(self):
        """Synchronise driver_id avec le partner de l'employé sélectionné."""
        for vehicle in self:
            if vehicle.x_driver_employee_id:
                partner = vehicle.x_driver_employee_id._ensure_work_partner()
                vehicle.driver_id = partner
            else:
                vehicle.driver_id = False

    def _cron_check_vehicle_alerts(self):
        today = Date.today()
        age_threshold = today - relativedelta(years=4)

        km_candidates = self.search([('x_km_alert_sent', '=', False)])
        for vehicle in km_candidates:
            if vehicle.odometer > 200000:
                self._send_vehicle_alert(vehicle, 'km')
                vehicle.x_km_alert_sent = True

        age_vehicles = self.search([
            ('x_age_alert_sent', '=', False),
            ('acquisition_date', '!=', False),
            ('acquisition_date', '<=', age_threshold),
        ])
        for vehicle in age_vehicles:
            self._send_vehicle_alert(vehicle, 'age')
            vehicle.x_age_alert_sent = True

    def _send_vehicle_alert(self, vehicle, alert_type):
        driver = vehicle.x_driver_employee_id
        recipient = driver.work_email if driver else None
        if not recipient:
            return

        vehicle_label = f"{vehicle.name} ({vehicle.license_plate or '—'})"
        driver_name = driver.name or 'Conducteur'

        if alert_type == 'km':
            subject = f"Alerte kilométrage — {vehicle_label}"
            body = f"""
<p>Bonjour {driver_name},</p>
<p>Le véhicule <strong>{vehicle_label}</strong> a atteint
<strong>{int(vehicle.odometer):,} km</strong>, dépassant le seuil de <strong>200 000 km</strong>.</p>
<p>Merci de procéder à une vérification et de planifier l'entretien nécessaire.</p>
<br/>
<p>Cordialement,<br/><strong>Construction Management Services SA</strong></p>
"""
        else:
            subject = f"Alerte vétusté — {vehicle_label}"
            body = f"""
<p>Bonjour {driver_name},</p>
<p>Le véhicule <strong>{vehicle_label}</strong> a dépassé <strong>4 ans</strong>
de mise en circulation (date : {vehicle.acquisition_date}).</p>
<p>Merci de procéder à une évaluation technique de l'état du véhicule.</p>
<br/>
<p>Cordialement,<br/><strong>Construction Management Services SA</strong></p>
"""

        self.env['mail.mail'].sudo().create({
            'subject': subject,
            'body_html': body,
            'email_to': recipient,
            'email_from': self.env.company.email or 'noreply@cmscompany.net',
        }).send()