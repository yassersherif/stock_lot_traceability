# -*- coding: utf-8 -*-
import io
import re
from collections import OrderedDict

from odoo import _, api, fields, models
from odoo.exceptions import UserError

try:
    import xlsxwriter
except ImportError:  # pragma: no cover
    xlsxwriter = None


PURPLE = '#2B1B4A'
BAND = '#ECE8F3'
INDENT = '\u00a0' * 4


class StockLotTraceWizard(models.TransientModel):
    _name = 'stock.lot.trace.wizard'
    _description = 'Lot / Serial Traceability Tree'

    company_id = fields.Many2one(
        'res.company', string='Company', required=True,
        default=lambda self: self.env.company)
    lot_id = fields.Many2one('stock.lot', string='Lot / Serial Number')
    production_id = fields.Many2one('mrp.production', string='Manufacturing Order')
    direction = fields.Selection([
        ('up', 'Where it came from (raw lots to this lot)'),
        ('down', 'Where it went (this lot to finished / delivered)'),
    ], string='Direction', required=True, default='up')
    max_depth = fields.Integer(
        string='Maximum Depth', default=8, required=True,
        help='Stop the tree after this many levels, so a very large tree cannot freeze the page.')
    max_nodes = fields.Integer(
        string='Maximum Rows', default=300, required=True,
        help='Stop the tree after this many rows.')
    line_ids = fields.One2many('stock.lot.trace.line', 'wizard_id', string='Tree')
    root_label = fields.Char(compute='_compute_labels')
    summary = fields.Char(compute='_compute_labels')
    truncated = fields.Boolean(compute='_compute_labels')

    # ------------------------------------------------------------------
    # Labels
    # ------------------------------------------------------------------
    @api.depends('lot_id', 'production_id', 'direction', 'line_ids.kind', 'line_ids.is_limit')
    def _compute_labels(self):
        for wiz in self:
            if wiz.lot_id:
                wiz.root_label = wiz.lot_id.display_name
            elif wiz.production_id:
                wiz.root_label = wiz.production_id.name
            else:
                wiz.root_label = False
            docs = len(wiz.line_ids.filtered(lambda l: l.kind == 'doc'))
            lots = len(wiz.line_ids.filtered(lambda l: l.kind == 'lot'))
            rows = len(wiz.line_ids)
            wiz.truncated = any(wiz.line_ids.mapped('is_limit'))
            if rows:
                text = _('%(docs)s documents, %(lots)s lots, %(rows)s rows',
                         docs=docs, lots=lots, rows=rows)
                if wiz.truncated:
                    text += ' - ' + _('stopped at the limits')
                wiz.summary = text
            else:
                wiz.summary = _('No tree yet: pick a lot/serial or a manufacturing order and press Build Tree.')

    def _direction_label(self):
        self.ensure_one()
        return dict(self._fields['direction'].selection).get(self.direction, '')

    def _count_documents(self):
        self.ensure_one()
        return len(self.line_ids.filtered(lambda l: l.kind == 'doc'))

    def _count_lots(self):
        self.ensure_one()
        return len(self.line_ids.filtered(lambda l: l.kind == 'lot'))

    def _count_rows(self):
        self.ensure_one()
        return len(self.line_ids)

    def _on_hand_label(self):
        self.ensure_one()
        if not self.lot_id:
            return ''
        return _('On hand: %(qty)s %(uom)s',
                 qty=('%.2f' % self.lot_id.product_qty),
                 uom=self.lot_id.product_uom_id.name or '')

    def _generated_label(self):
        self.ensure_one()
        return _('Generated on %(date)s by %(user)s',
                 date=self._fmt_dt(fields.Datetime.now()),
                 user=self.env.user.name)

    def _company_address(self):
        self.ensure_one()
        company = self.company_id
        parts = [company.street, company.street2, company.city, company.state_id.name,
                 company.zip, company.country_id.name]
        return ' - '.join(p for p in parts if p)

    @api.model
    def _fmt_dt(self, value):
        if not value:
            return ''
        local = fields.Datetime.context_timestamp(self, value)
        return local.strftime('%d/%m/%Y %H:%M')

    # ------------------------------------------------------------------
    # Actions
    # ------------------------------------------------------------------
    @api.model_create_multi
    def create(self, vals_list):
        records = super().create(vals_list)
        for rec in records:
            if rec.lot_id or rec.production_id:
                rec._build_tree()
        return records

    def action_build(self):
        self.ensure_one()
        if not (self.lot_id or self.production_id):
            raise UserError(_('Pick a lot/serial number or a manufacturing order first.'))
        self._build_tree()
        return {
            'type': 'ir.actions.act_window',
            'name': _('Lot / Serial Traceability'),
            'res_model': self._name,
            'res_id': self.id,
            'view_mode': 'form',
            'target': 'new',
        }

    def action_export_excel(self):
        self.ensure_one()
        if not self.line_ids:
            raise UserError(_('Build the tree first.'))
        return {
            'type': 'ir.actions.act_url',
            'url': '/stock_lot_traceability/excel/%s' % self.id,
            'target': 'self',
        }

    def action_print_pdf(self):
        self.ensure_one()
        if not self.line_ids:
            raise UserError(_('Build the tree first.'))
        return self.env.ref('stock_lot_traceability.action_report_lot_trace').report_action(self)

    def _build_tree(self):
        self.ensure_one()
        self.line_ids.unlink()
        TraceBuilder(self).build()

    # ------------------------------------------------------------------
    # Exports
    # ------------------------------------------------------------------
    def _export_filename(self):
        self.ensure_one()
        base = self.lot_id.name or self.production_id.name or 'trace'
        base = re.sub(r'[^A-Za-z0-9._-]+', '_', base)
        return 'Lot_Trace_%s' % base

    def _get_excel_content(self):
        self.ensure_one()
        if xlsxwriter is None:
            raise UserError(_('The xlsxwriter python library is required to export Excel files.'))
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        sheet = workbook.add_worksheet('Traceability')

        f_title = workbook.add_format({'bold': True, 'font_size': 15, 'font_color': PURPLE})
        f_sub = workbook.add_format({'font_size': 10, 'font_color': '#444444'})
        f_head = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': PURPLE,
                                      'border': 1, 'border_color': '#FFFFFF', 'text_wrap': True,
                                      'valign': 'vcenter'})
        f_doc = workbook.add_format({'bold': True, 'bg_color': BAND, 'border': 1,
                                     'border_color': '#D8D2E6'})
        f_doc_num = workbook.add_format({'bold': True, 'bg_color': BAND, 'border': 1,
                                         'border_color': '#D8D2E6', 'num_format': '#,##0.00'})
        f_lot = workbook.add_format({'border': 1, 'border_color': '#E6E2F0'})
        f_lot_num = workbook.add_format({'border': 1, 'border_color': '#E6E2F0',
                                         'num_format': '#,##0.00'})
        f_note = workbook.add_format({'italic': True, 'font_color': '#B00020'})

        company = self.company_id
        sheet.write(0, 0, company.name, f_title)
        sheet.write(1, 0, _('Lot / Serial Traceability'), f_title)
        sheet.write(2, 0, '%s: %s' % (_('Root'), self.root_label or ''), f_sub)
        sheet.write(3, 0, '%s: %s' % (_('Direction'), self._direction_label()), f_sub)
        sheet.write(4, 0, self._generated_label(), f_sub)

        headers = [_('Item'), _('Type'), _('Document'), _('Date'), _('Product'),
                   _('Lot / Serial'), _('Qty'), _('Unit')]
        head_row = 6
        for col, label in enumerate(headers):
            sheet.write(head_row, col, label, f_head)

        row = head_row + 1
        for line in self.line_ids:
            if line.kind == 'note':
                sheet.merge_range(row, 0, row, len(headers) - 1, line.name, f_note)
                row += 1
                continue
            is_doc = line.kind == 'doc'
            fmt = f_doc if is_doc else f_lot
            fmt_num = f_doc_num if is_doc else f_lot_num
            sheet.write(row, 0, line.name, fmt)
            sheet.write(row, 1, line.doc_type or '', fmt)
            sheet.write(row, 2, line.doc_name or '', fmt)
            sheet.write(row, 3, self._fmt_dt(line.date), fmt)
            sheet.write(row, 4, line.product_id.display_name or '', fmt)
            sheet.write(row, 5, line.lot_id.name or '', fmt)
            sheet.write(row, 6, line.quantity if line.quantity else '', fmt_num)
            sheet.write(row, 7, line.uom_id.name or '', fmt)
            row += 1

        sheet.set_column(0, 0, 46)
        sheet.set_column(1, 1, 18)
        sheet.set_column(2, 2, 20)
        sheet.set_column(3, 3, 17)
        sheet.set_column(4, 4, 30)
        sheet.set_column(5, 5, 20)
        sheet.set_column(6, 6, 12)
        sheet.set_column(7, 7, 10)
        sheet.freeze_panes(head_row + 1, 0)
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        workbook.close()
        return output.getvalue()

    @api.model
    def _plain_name(self, line):
        if line.kind == 'lot':
            return line.lot_id.name or ''
        if line.kind == 'doc':
            return line.doc_name or ''
        return (line.name or '').replace('\u00a0', ' ').strip()

    def _get_report_lines(self):
        self.ensure_one()
        result = []
        for line in self.line_ids:
            result.append({
                'kind': line.kind,
                'name': self._plain_name(line),
                'indent': (line.level or 0) * 14,
                'type': line.doc_type or '',
                'date': self._fmt_dt(line.date),
                'product': line.product_id.display_name or '',
                'lot': line.lot_id.name or '',
                'qty': line.quantity,
                'uom': line.uom_id.name or '',
                'is_root': line.is_root,
            })
        return result


class StockLotTraceLine(models.TransientModel):
    _name = 'stock.lot.trace.line'
    _description = 'Lot / Serial Traceability Tree Line'
    _order = 'sequence, id'

    wizard_id = fields.Many2one('stock.lot.trace.wizard', required=True,
                                ondelete='cascade', index=True)
    sequence = fields.Integer()
    level = fields.Integer()
    kind = fields.Selection([
        ('lot', 'Lot / Serial'),
        ('doc', 'Document'),
        ('note', 'Note'),
    ], required=True)
    name = fields.Char(string='Item')
    doc_type = fields.Char(string='Type')
    doc_name = fields.Char(string='Document')
    doc_model = fields.Char()
    doc_id = fields.Integer()
    date = fields.Datetime()
    product_id = fields.Many2one('product.product', string='Product')
    lot_id = fields.Many2one('stock.lot', string='Lot / Serial Number')
    quantity = fields.Float(digits='Product Unit')
    uom_id = fields.Many2one('uom.uom', string='Unit')
    is_root = fields.Boolean()
    is_limit = fields.Boolean()

    def action_open_document(self):
        self.ensure_one()
        if not self.doc_model or not self.doc_id:
            return False
        return {
            'type': 'ir.actions.act_window',
            'res_model': self.doc_model,
            'res_id': self.doc_id,
            'view_mode': 'form',
            'target': 'new',
        }


class TraceBuilder:
    """Walks the stock moves of a lot and writes one row per document / lot."""

    def __init__(self, wizard):
        self.wizard = wizard
        self.env = wizard.env
        self.direction = wizard.direction
        self.depth_limit = wizard.max_depth or 8
        self.nodes_left = max(wizard.max_nodes or 1, 1)
        self.seq = 0
        self.visited_lots = set()
        self.visited_docs = set()
        self.ml_cache = {}
        self.limit_note_added = False

    # -- entry point ---------------------------------------------------
    def build(self):
        wizard = self.wizard
        if wizard.lot_id:
            lot = wizard.lot_id
            self.add_lot(lot, 0, 0.0, root=True)
            self.expand_lot(lot, 1)
        elif wizard.production_id:
            mo = wizard.production_id
            self.add_doc(0, 'mrp.production', mo.id, _('Manufacturing Order'), mo.name,
                         mo.date_finished or mo.date_start, mo.product_id,
                         mo.product_qty, mo.product_uom_id, root=True)
            self.expand_production(mo, 1)

    # -- row helpers ---------------------------------------------------
    @staticmethod
    def indent(level, text):
        if not level:
            return text
        return (INDENT * level) + '\u21b3 ' + text

    def create_line(self, force=False, **vals):
        if self.nodes_left <= 0 and not force:
            return False
        self.seq += 1
        vals['wizard_id'] = self.wizard.id
        vals['sequence'] = self.seq
        self.env['stock.lot.trace.line'].create(vals)
        if not force:
            self.nodes_left -= 1
        return True

    def add_lot(self, lot, level, qty, root=False):
        return self.create_line(
            kind='lot', level=level, name=self.indent(level, lot.name),
            doc_type=_('Lot / Serial'), doc_name=lot.name, date=False,
            product_id=lot.product_id.id, lot_id=lot.id,
            quantity=qty or 0.0, uom_id=lot.product_uom_id.id, is_root=root)

    def add_doc(self, level, model, doc_id, type_label, name, date, product, qty, uom, root=False):
        return self.create_line(
            kind='doc', level=level, name=self.indent(level, name or ''),
            doc_type=type_label, doc_name=name, doc_model=model, doc_id=doc_id,
            date=date, product_id=product.id if product else False,
            quantity=qty or 0.0, uom_id=uom.id if uom else False, is_root=root)

    def add_note(self, level, text, is_limit=False):
        if is_limit:
            if self.limit_note_added:
                return False
            self.limit_note_added = True
        return self.create_line(
            force=is_limit, kind='note', level=level,
            name=self.indent(level, '\u26a0 ' + text), is_limit=is_limit)

    def add_limit_note(self, level):
        return self.add_note(
            level, _('Stopped here: the tree reached the limit of %s rows.', self.wizard.max_nodes),
            is_limit=True)

    # -- data helpers --------------------------------------------------
    def done_move_lines(self, lot):
        if lot.id not in self.ml_cache:
            self.ml_cache[lot.id] = self.env['stock.move.line'].search([
                ('lot_id', '=', lot.id),
                ('state', '=', 'done'),
            ])
        return self.ml_cache[lot.id]

    def qty(self, ml, uom):
        if not uom:
            return ml.quantity
        try:
            return ml.product_uom_id._compute_quantity(ml.quantity, uom, round=False)
        except Exception:
            return ml.quantity

    def source_document(self, ml):
        """Document that brought this lot into stock."""
        move = ml.move_id
        if move.production_id:
            return {'model': 'mrp.production', 'id': move.production_id.id,
                    'name': move.production_id.name, 'type': _('Manufacturing Order')}
        if move.unbuild_id:
            return {'model': 'mrp.unbuild', 'id': move.unbuild_id.id,
                    'name': move.unbuild_id.name, 'type': _('Unbuild')}
        if move.picking_id:
            picking = move.picking_id
            if picking.picking_type_code == 'outgoing':
                label = _('Customer Return')
            elif picking.picking_type_code == 'incoming':
                label = _('Receipt')
            else:
                label = _('Transfer')
            return {'model': 'stock.picking', 'id': picking.id,
                    'name': picking.name, 'type': label}
        if move.scrap_id:
            return {'model': 'stock.scrap', 'id': move.scrap_id.id,
                    'name': move.scrap_id.name, 'type': _('Scrap')}
        if move.is_inventory or ml.location_id.usage == 'inventory':
            return {'model': 'stock.move', 'id': move.id,
                    'name': move.inventory_name or move.reference or _('Inventory Adjustment'),
                    'type': _('Inventory Adjustment')}
        if ml.location_id.usage == 'supplier':
            return {'model': 'stock.move', 'id': move.id,
                    'name': move.reference or _('Receipt'), 'type': _('Receipt')}
        return {'model': 'stock.move', 'id': move.id,
                'name': move.reference or _('Stock Move'), 'type': _('Stock Move')}

    def destination_document(self, ml):
        """Document that took this lot out of stock."""
        move = ml.move_id
        if move.raw_material_production_id:
            return {'model': 'mrp.production', 'id': move.raw_material_production_id.id,
                    'name': move.raw_material_production_id.name, 'type': _('Manufacturing Order')}
        if move.consume_unbuild_id:
            return {'model': 'mrp.unbuild', 'id': move.consume_unbuild_id.id,
                    'name': move.consume_unbuild_id.name, 'type': _('Unbuild')}
        if move.picking_id:
            picking = move.picking_id
            if picking.picking_type_code == 'outgoing':
                label = _('Delivery')
            elif picking.picking_type_code == 'incoming':
                label = _('Return to Supplier')
            else:
                label = _('Transfer')
            return {'model': 'stock.picking', 'id': picking.id,
                    'name': picking.name, 'type': label}
        if move.scrap_id:
            return {'model': 'stock.scrap', 'id': move.scrap_id.id,
                    'name': move.scrap_id.name, 'type': _('Scrap')}
        if move.is_inventory or ml.location_dest_id.usage == 'inventory':
            return {'model': 'stock.move', 'id': move.id,
                    'name': move.inventory_name or move.reference or _('Inventory Adjustment'),
                    'type': _('Inventory Adjustment')}
        if ml.location_dest_id.usage == 'customer':
            return {'model': 'stock.move', 'id': move.id,
                    'name': move.reference or _('Delivery'), 'type': _('Delivery')}
        return None

    def group_by_document(self, mls, lot):
        groups = OrderedDict()
        for ml in mls:
            move = ml.move_id
            # moves between two internal locations are not documents; the
            # standard traceability report already lists them.
            if move.picking_id and move.picking_id.picking_type_code == 'internal':
                continue
            if self.direction == 'up':
                if ml.location_dest_id.usage != 'internal':
                    continue
                doc = self.source_document(ml)
            else:
                if ml.location_id.usage != 'internal':
                    continue
                doc = self.destination_document(ml)
            if not doc:
                continue
            key = (doc['model'], doc['id'])
            entry = groups.get(key)
            if entry is None:
                entry = dict(doc)
                entry['qty'] = 0.0
                entry['date'] = ml.date
                groups[key] = entry
            entry['qty'] += self.qty(ml, lot.product_uom_id)
            if ml.date and (not entry['date'] or ml.date < entry['date']):
                entry['date'] = ml.date
        return groups

    # -- traversal -----------------------------------------------------
    def expand_lot(self, lot, level):
        if level > self.depth_limit:
            self.add_note(level, _('Stopped here: the tree reached the maximum depth of %s levels.',
                                   self.depth_limit), is_limit=True)
            return
        key = ('lot', lot.id)
        if key in self.visited_lots:
            self.add_note(level, _('%s is already shown above.', lot.name))
            return
        self.visited_lots.add(key)
        mls = self.done_move_lines(lot)
        if not mls:
            self.add_note(level, _('No done stock movement for this lot/serial.'))
            return
        groups = self.group_by_document(mls, lot)
        if not groups:
            if self.direction == 'up':
                self.add_note(level, _('No incoming document found for this lot/serial.'))
            else:
                self.add_note(level, _('Nothing was consumed or delivered for this lot/serial yet.'))
            return
        for data in groups.values():
            if not self.add_doc(level, data['model'], data['id'], data['type'], data['name'],
                                data['date'], lot.product_id, data['qty'], lot.product_uom_id):
                self.add_limit_note(level)
                return
            self.expand_document(data['model'], data['id'], level + 1)

    def expand_document(self, model, doc_id, level):
        if model == 'mrp.production':
            self.expand_production(self.env['mrp.production'].browse(doc_id), level)
        elif model == 'mrp.unbuild':
            self.expand_unbuild(self.env['mrp.unbuild'].browse(doc_id), level)

    def expand_production(self, mo, level):
        key = ('doc', 'mrp.production', mo.id)
        if key in self.visited_docs:
            self.add_note(level, _('%s is already shown above.', mo.name))
            return
        self.visited_docs.add(key)
        groups = OrderedDict()
        if self.direction == 'up':
            moves = mo.move_raw_ids.filtered(lambda m: m.state == 'done')
        else:
            moves = mo.move_finished_ids.filtered(lambda m: m.state == 'done')
        for move in moves:
            for ml in move.move_line_ids.filtered('lot_id'):
                entry = groups.setdefault(ml.lot_id.id, [ml.lot_id, 0.0])
                entry[1] += self.qty(ml, ml.lot_id.product_uom_id)
        if not groups and self.direction == 'down':
            for lot in mo.lot_producing_ids:
                groups[lot.id] = [lot, mo.qty_produced or mo.product_qty]
        if not groups:
            if mo.state != 'done':
                self.add_note(level, _('This manufacturing order is %(state)s; consumed lots are recorded when it is validated.',
                                       state=mo.state))
            elif self.direction == 'up':
                self.add_note(level, _('No consumed lot recorded on this manufacturing order.'))
            else:
                self.add_note(level, _('No produced lot recorded on this manufacturing order.'))
            return
        for lot, qty in groups.values():
            if not self.add_lot(lot, level, qty):
                self.add_limit_note(level)
                return
            self.expand_lot(lot, level + 1)

    def expand_unbuild(self, unbuild, level):
        key = ('doc', 'mrp.unbuild', unbuild.id)
        if key in self.visited_docs:
            self.add_note(level, _('%s is already shown above.', unbuild.name))
            return
        self.visited_docs.add(key)
        lines = unbuild.consume_line_ids if self.direction == 'up' else unbuild.produce_line_ids
        groups = OrderedDict()
        for ml in lines.filtered('lot_id'):
            entry = groups.setdefault(ml.lot_id.id, [ml.lot_id, 0.0])
            entry[1] += self.qty(ml, ml.lot_id.product_uom_id)
        if not groups:
            self.add_note(level, _('No lot recorded on this unbuild.'))
            return
        for lot, qty in groups.values():
            if not self.add_lot(lot, level, qty):
                self.add_limit_note(level)
                return
            self.expand_lot(lot, level + 1)
