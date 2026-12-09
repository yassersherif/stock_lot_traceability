# -*- coding: utf-8 -*-
{
    'name': 'Lot / Serial Traceability Tree',
    'version': '19.0.1.0.0',
    'summary': 'Readable lot/serial traceability tree in both directions (where it came from / where it went) with Excel and PDF export',
    'description': """
Lot / Serial Traceability Tree
==============================

Odoo already ships a traceability report that lists the stock moves of a lot.
This module adds a readable **tree** on top of it:

* From a lot/serial: the documents that produced it (receipt, manufacturing
  order) all the way up to the raw material lots, and the documents that
  consumed it (manufacturing orders, deliveries, scraps) all the way down.
* Every row is grouped by document, with quantity and date.
* Multi-level chains are followed: a finished lot made from a semi-finished lot
  that was itself produced from raw lots is shown level by level.
* Depth and row limits stop very large trees with a clear message instead of
  hanging the page.
* Export the tree to Excel or PDF.
""",
    'author': 'yasser sherif',
    'license': 'LGPL-3',
    'category': 'Inventory/Inventory',
    'depends': ['stock', 'mrp'],
    'data': [
        'security/ir.model.access.csv',
        'report/lot_trace_report.xml',
        'views/lot_trace_views.xml',
        'views/stock_lot_views.xml',
        'views/mrp_production_views.xml',
        'views/menus.xml',
    ],
    'installable': True,
    'application': False,
}
