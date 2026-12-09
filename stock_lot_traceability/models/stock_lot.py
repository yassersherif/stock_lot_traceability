# -*- coding: utf-8 -*-
from odoo import _, models


class StockLot(models.Model):
    _inherit = 'stock.lot'

    def action_open_trace_tree(self):
        self.ensure_one()
        wizard = self.env['stock.lot.trace.wizard'].create({
            'lot_id': self.id,
            'direction': 'up',
        })
        return {
            'type': 'ir.actions.act_window',
            'name': _('Traceability Tree: %s', self.name),
            'res_model': 'stock.lot.trace.wizard',
            'res_id': wizard.id,
            'view_mode': 'form',
            'target': 'new',
        }
