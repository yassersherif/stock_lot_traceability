# -*- coding: utf-8 -*-
from odoo import http
from odoo.http import content_disposition, request


class LotTraceabilityExcel(http.Controller):

    @http.route('/stock_lot_traceability/excel/<int:wizard_id>', type='http', auth='user')
    def lot_trace_excel(self, wizard_id, **kwargs):
        wizard = request.env['stock.lot.trace.wizard'].browse(wizard_id).exists()
        if not wizard or not wizard.line_ids:
            return request.not_found()
        content = wizard._get_excel_content()
        return request.make_response(content, headers=[
            ('Content-Type',
             'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
            ('Content-Disposition',
             content_disposition('%s.xlsx' % wizard._export_filename())),
        ])
