from odoo import api, fields, models


class AccountAsset(models.Model):
    _inherit = "account.asset"

    site_id = fields.Many2one(
        "building.site", string="Projet", domain=[("project_categ", "=", "site")],
        compute="_compute_site_id", store=True, readonly=False, index=True,
    )

    @api.depends("original_move_line_ids.move_id.site_id")
    def _compute_site_id(self):
        """Take the project from the source invoice; keep a manually set value otherwise."""
        for asset in self:
            sites = asset.original_move_line_ids.move_id.site_id
            if sites:
                asset.site_id = sites[0]
            elif not asset.site_id:
                asset.site_id = False

    def fields_get(self, allfields=None, attributes=None):
        # account_asset_plus restricts searchable / groupable fields on the
        # Immobilisations menu: re-enable "Projet" there.
        res = super().fields_get(allfields, attributes)
        if self.env.context.get("context_key") == "accounting_fixed_assets" and "site_id" in res:
            res["site_id"]["searchable"] = True
            res["site_id"]["sortable"] = True
        return res
