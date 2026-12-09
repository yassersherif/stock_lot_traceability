# -*- coding: utf-8 -*-
from odoo import _, models


class MrpProduction(models.Model):
    _inherit = 'mrp.production'

    def action_open_trace_tree(self):
        self.ensure_one()
        wizard = self.env['stock.lot.trace.wizard'].create({
            'production_id': self.id,
            'direction': 'up',
        })
        return {
            'type': 'ir.actions.act_window',
            'name': _('Consumed Lots: %s', self.name),
            'res_model': 'stock.lot.trace.wizard',
            'res_id': wizard.id,
            'view_mode': 'form',
            'target': 'new',
        }
