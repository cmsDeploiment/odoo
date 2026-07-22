# -*- coding: utf-8 -*-
from odoo import models, api


class HrEmployee(models.Model):
    _inherit = 'hr.employee'

    def _ensure_work_partner(self):
        """Récupère ou crée le partner correspondant à l'employé,
        en utilisant work_email comme clé d'identification unique.
        Retourne le partner."""
        self.ensure_one()
        
        # Pas d'email pro = on ne peut pas faire la correspondance fiable
        if not self.work_email:
            return False
        
        # Étape 1 : chercher un partner existant avec cet email
        partner = self.env['res.partner'].search([
            ('email', '=', self.work_email),
        ], limit=1)
        
        # Étape 2 : si pas trouvé, créer un nouveau partner
        if not partner:
            partner = self.env['res.partner'].create({
                'name': self.name,
                'email': self.work_email,
                'phone': self.work_phone or False,
                'is_company': False,
                'employee': True,
            })
        
        return partner
    # def _ensure_work_partner(self):
    #     """Assure que l'employé a un partner associé. En crée un si nécessaire.
    #     Retourne le partner."""
    #     for employee in self:
    #         # Cascade pour trouver un partner existant
    #         partner = (
    #             employee.work_contact_id 
    #             if 'work_contact_id' in employee._fields and employee.work_contact_id
    #             else False
    #         )
    #         if not partner and 'address_home_id' in employee._fields:
    #             partner = employee.address_home_id
    #         if not partner and employee.user_id:
    #             partner = employee.user_id.partner_id
            
    #         # Si rien trouvé, on crée
    #         if not partner:
    #             partner_vals = {
    #                 'name': employee.name,
    #                 'email': employee.work_email or False,
    #                 'phone': employee.work_phone or False,
    #                 'is_company': False,
    #                 'employee': True,
    #             }
    #             partner = self.env['res.partner'].create(partner_vals)
    #             # On l'attache à l'employé
    #             if 'work_contact_id' in employee._fields:
    #                 employee.work_contact_id = partner
    #             elif 'address_home_id' in employee._fields:
    #                 employee.address_home_id = partner
        
    #     return partner