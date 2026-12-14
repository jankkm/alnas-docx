import logging

_logger = logging.getLogger(__name__)

# Odoo 18 renamed list views from "tree" to "list", and alnas_docx renamed the
# XML ids of its list view records with it. Without this rename, updating a
# database from 17.0 creates a second list view for the same window action and
# stops on the unique constraint act_window_view_unique_mode_per_action.
RENAMES = [
    ("view_docx_report_config_tree", "view_docx_report_config_list"),
    ("docx_report_action_view_order_tree", "docx_report_action_view_order_list"),
]


def migrate(cr, version):
    for old, new in RENAMES:
        cr.execute(
            "SELECT 1 FROM ir_model_data WHERE module = 'alnas_docx' AND name = %s",
            (new,),
        )
        if cr.fetchone():
            continue
        cr.execute(
            "UPDATE ir_model_data SET name = %s WHERE module = 'alnas_docx' AND name = %s",
            (new, old),
        )
        if cr.rowcount:
            _logger.info("alnas_docx: renamed XML id %s to %s", old, new)
