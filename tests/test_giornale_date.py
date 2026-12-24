import datetime
import os
import struct
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'src', 'Ultimus.oxt', 'python', 'pythonpath'))
_STUB = ('LeenoSettings', 'Dialogs', 'LeenoPagina', 'LeenoTimbro', 'LeenoUtils', 'SheetUtils', 'com', 'com.sun', 'com.sun.star', 'com.sun.star.awt', 'com.sun.star.beans', 'com.sun.star.lang', 'com.sun.star.table', 'com.sun.star.table.CellHoriJustify', 'com.sun.star.table.CellVertJustify2', 'pyleeno', 'uno', 'unohelper')


def _carica_modulo():
    """Importa LeenoGiornale con le dipendenze UNO sostituite, senza lasciarle in sys.modules."""
    with mock.patch.dict(sys.modules, {n: mock.MagicMock() for n in _STUB}):
        sys.modules.pop('LeenoGiornale', None)
        import LeenoGiornale
        return LeenoGiornale


class TestDataDaEtichetta(unittest.TestCase):
    def test_formati(self):
        data_da_etichetta = _carica_modulo().data_da_etichetta
        atteso = datetime.date(2026, 12, 1)
        self.assertEqual(data_da_etichetta('Data: mar 01/12/26'), atteso)
        self.assertEqual(data_da_etichetta('Data: mar 01/12/2026'), atteso)
        self.assertIsNone(data_da_etichetta('Meteo:'))
        self.assertIsNone(data_da_etichetta('Data: 31/02/2026'))

    def test_orientamento_exif(self):
        orientamento_exif = _carica_modulo().orientamento_exif
        for ordine, sigla in (('<', b'II'), ('>', b'MM')):
            tiff = (sigla + struct.pack(ordine + 'HIH', 42, 8, 1) +
                    struct.pack(ordine + 'HHIHH', 0x0112, 3, 1, 6, 0) + bytes(4))
            app1 = b'Exif\0\0' + tiff
            dati = b'\xff\xd8\xff\xe1' + struct.pack('>H', len(app1) + 2) + app1
            valore, posizione, _ = orientamento_exif(dati)
            self.assertEqual(valore, 6)
            self.assertEqual(struct.unpack(ordine + 'H', dati[posizione:posizione + 2])[0], 6)
        self.assertEqual(orientamento_exif(b'non un jpeg')[0], 1)
        self.assertEqual(orientamento_exif(b'\xff\xd8\xff')[0], 1)

    def test_nome_proposto_e_apertura_cartella(self):
        g = _carica_modulo()
        cartella = os.path.abspath('lavori')
        g.LeenoUtils.getDocument.return_value.getURL.return_value = 'file:///x'
        g.uno.fileUrlToSystemPath = lambda url: os.path.join(cartella, 'Via Roma.ods')
        g.Dialogs.FileSelect.return_value = os.path.join(cartella, 'Via Roma')
        g.testi_colonna_a = lambda foglio: ['Data: 01/12/2026']
        g.esporta_pdf = mock.MagicMock(return_value=[])
        pdf = mock.MagicMock()
        with mock.patch.dict(sys.modules, {'LeenoPdf': pdf}):
            g.MENU_pdf_giornale()
        opzioni = g.Dialogs.FileSelect.call_args.kwargs
        self.assertEqual(opzioni['defaultName'], 'Via Roma.pdf')
        self.assertEqual(opzioni['startPath'], cartella)
        pdf._apriCartella.assert_called_once_with(cartella)


if __name__ == '__main__':
    unittest.main()
