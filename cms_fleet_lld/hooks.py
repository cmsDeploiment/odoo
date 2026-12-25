# -*- coding: utf-8 -*-
import logging

_logger = logging.getLogger(__name__)


def post_init_hook(cr, registry):
    """Retire la date de mise en circulation posée par défaut (= jour de création) sur les LLD.

    Le champ natif acquisition_date a pour défaut « aujourd'hui » : les LLD importés l'ont reçu
    sans que la donnée existe dans le fichier. Seuls les LLD dont la date égale le jour de création
    sont vidés ; les véhicules Achat ne sont jamais touchés.
    """
    cr.execute("""
        UPDATE fleet_vehicle SET acquisition_date = NULL
         WHERE x_acquisition_mode = 'lld'
           AND acquisition_date = create_date::date
    """)
    _logger.info("cms_fleet_lld : date de mise en circulation retirée sur %s véhicule(s) LLD", cr.rowcount)
