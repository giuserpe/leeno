# -*- coding: utf-8 -*-
"""
Prova su documento reale (LibreOffice headless) del timbro sul PDF finito (LeenoTimbro): il timbro va
sulle righe che iniziano con le diciture (celle, piè di pagina), non su frasi che le nominano a meta';
il PDF originale resta identico byte per byte (aggiornamento incrementale, PDF/A compreso).
Gira solo con LEENO_TEST_UNO=1, con uno e soffice.
"""
import importlib.util
import re
import shutil
import struct
import subprocess
import sys
import types
import unittest
import zlib
from pathlib import Path

try:
    from tests import uno_harness
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    import uno_harness

ROOT = Path(__file__).resolve().parent.parent
MODULO = ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoTimbro.py"


def _carica_modulo():
    spec = importlib.util.spec_from_file_location("LeenoTimbro_prova", MODULO)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _png(percorso, larghezza=40, altezza=20):
    """PNG RGBA rosso opaco scritto a mano (nessuna dipendenza)."""
    riga = b"\x00" + b"\xff\x00\x00\xff" * larghezza
    dati = zlib.compress(riga * altezza)

    def blocco(tipo, corpo):
        return (struct.pack(">I", len(corpo)) + tipo + corpo
                + struct.pack(">I", zlib.crc32(tipo + corpo) & 0xffffffff))

    Path(percorso).write_bytes(
        b"\x89PNG\r\n\x1a\n"
        + blocco(b"IHDR", struct.pack(">IIBBBBB", larghezza, altezza, 8, 6, 0, 0, 0))
        + blocco(b"IDAT", dati) + blocco(b"IEND", b""))


@unittest.skipUnless(uno_harness.uno_disponibile(), "richiede LEENO_TEST_UNO=1, uno e soffice")
class TestTimbroReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import uno
        cls.uno = uno
        cls.t = _carica_modulo()
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.png = str(Path(cls.sessione.tmp) / "timbro.png")
        _png(cls.png)
        cls.ctx = uno_harness.connetti()
        cls.grafica = cls.t.carica_grafica(cls.ctx, cls.png)

    def _pdf(self, nome="prova.pdf", pdfa=True):
        """PDF di piu' pagine: cella 'Il Direttore dei Lavori' e 'Il Progettista' sulla prima, una frase che nomina
        il direttore a meta' riga, e 'IL DIRETTORE DEI LAVORI' nel piè di pagina (a destra)."""
        uno = self.uno
        doc = self.sessione.desktop.loadComponentFromURL(
            "private:factory/scalc", "_blank", 0,
            (uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),))
        self.sessione.docs.append(doc)
        foglio = doc.Sheets.getByIndex(0)
        for riga in range(150):
            foglio.getCellByPosition(0, riga).String = "riga %d" % riga
        foglio.getCellByPosition(0, 3).String = "Il Direttore dei Lavori"
        foglio.getCellByPosition(0, 5).String = "il progettista"
        foglio.getCellByPosition(0, 7).String = "Ai sensi di legge il Direttore dei Lavori verifica"
        stile = doc.StyleFamilies.getByName("PageStyles").getByName(foglio.PageStyle)
        stile.FooterIsOn = True
        contenuto = stile.RightPageFooterContent
        contenuto.RightText.String = "IL DIRETTORE DEI LAVORI"
        stile.RightPageFooterContent = contenuto
        pdf = str(Path(self.sessione.tmp) / nome)
        filtro = [uno.createUnoStruct("com.sun.star.beans.PropertyValue", "FilterName", 0, "calc_pdf_Export", 0)]
        if pdfa:
            dati = uno.Any("[]com.sun.star.beans.PropertyValue", (
                uno.createUnoStruct("com.sun.star.beans.PropertyValue", "SelectPdfVersion", 0, 2, 0),))
            filtro.append(uno.createUnoStruct("com.sun.star.beans.PropertyValue", "FilterData", 0, dati, 0))
        doc.storeToURL(uno.systemPathToFileUrl(pdf), tuple(filtro))
        return pdf

    def _timbra(self, pdf, testi=("Il Direttore", "Il Progettista")):
        return self.t.timbra_pdf(self.ctx, pdf, self.grafica, list(testi))

    def test_conta_righe_che_iniziano_con_la_dicitura(self):
        pdf = self._pdf()
        pagine = len(self.t._pypdf2()[0].PdfFileReader(open(pdf, "rb")).pages)
        self.assertGreater(pagine, 1)
        n = self._timbra(pdf)
        # piè di pagina di ogni pagina + cella 'Il Direttore dei Lavori' + 'il progettista'; non la frase
        self.assertEqual(n, pagine + 2)

    def test_il_pdf_originale_resta_identico_e_valido(self):
        pdf = self._pdf()
        prima = Path(pdf).read_bytes()
        self._timbra(pdf)
        dopo = Path(pdf).read_bytes()
        self.assertGreater(len(dopo), len(prima))
        self.assertTrue(dopo.startswith(prima))  # nulla dell'originale e' stato riscritto
        self.assertFalse(Path(pdf + ".tmp").exists())
        if shutil.which("qpdf"):
            controllo = subprocess.run(["qpdf", "--check", pdf], capture_output=True, text=True)
            self.assertEqual(controllo.returncode, 0, controllo.stdout + controllo.stderr)
        # lo stesso PDF letto da un lettore indipendente: pagine, metadati e profilo colore
        pdf_mod = self.t._pypdf2()[0]
        lettore = pdf_mod.PdfFileReader(open(pdf, "rb"))
        radice = lettore.trailer["/Root"]
        self.assertIn("/OutputIntents", radice)
        self.assertIn(b"pdfaid", radice["/Metadata"].getObject().getData())

    def test_timbro_cade_sulla_dicitura_spostato_a_sinistra(self):
        for programma in ("pdftotext", "pdftoppm", "pdfimages"):
            if shutil.which(programma) is None:
                self.skipTest("richiede poppler (%s)" % programma)
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("richiede Pillow")
        pdf = self._pdf("posizione.pdf")
        self._timbra(pdf, ["Il Direttore"])
        bbox = subprocess.run(["pdftotext", "-bbox", "-f", "1", "-l", "1", pdf, "-"],
                              capture_output=True, text=True).stdout
        righe = re.findall(r'xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]+)</word>', bbox)
        piede = [r for r in righe if r[4] in ("IL", "DIRETTORE", "DEI", "LAVORI")]
        x0 = min(float(r[0]) for r in piede)
        x1 = max(float(r[2]) for r in piede)
        y_centro = (float(piede[0][1]) + float(piede[0][3])) / 2
        subprocess.run(["pdftoppm", "-r", "72", "-f", "1", "-l", "1", "-png", pdf,
                        str(Path(self.sessione.tmp) / "pg")], check=True)
        immagine = Image.open(next(Path(self.sessione.tmp).glob("pg-*.png"))).convert("RGB")
        rossi = [(x, y) for y in range(immagine.height // 2, immagine.height) for x in range(immagine.width)
                 if immagine.getpixel((x, y))[0] > 200 and immagine.getpixel((x, y))[1] < 60]
        self.assertTrue(rossi)
        cx = (min(x for x, _ in rossi) + max(x for x, _ in rossi)) / 2
        cy = (min(y for _, y in rossi) + max(y for _, y in rossi)) / 2
        # centro di "IL DIRETTORE" (6 caratteri su 23) meno 10 mm piu' 5 pt, a meno di qualche punto
        atteso = x0 + (x1 - x0) * 6 / 23 + self.t.SPOSTAMENTO_X * 72 / 2540
        self.assertLess(abs(cx - atteso), 6)
        self.assertLess(abs(cy - y_centro), 4)

    def test_id_del_pdf_letto_da_pypdf2_come_testo_o_come_byte(self):
        # PyPDF2 restituisce l'/ID come testo se i byte sono decodificabili (accadeva a caso sui PDF di LibreOffice)
        for esadecimale in (b"41424344454647484950515253545556", b"00FF00FF00FF00FF00FF00FF00FF00FF"):
            pdf = self._pdf("id.pdf")
            dati = Path(pdf).read_bytes()
            trovato = re.search(rb"/ID \[ <([0-9A-F]{32})>\s*<([0-9A-F]{32})>", dati)
            self.assertTrue(trovato)
            Path(pdf).write_bytes(dati.replace(trovato.group(1), esadecimale).replace(trovato.group(2), esadecimale))
            self.assertGreater(self._timbra(pdf), 0)
            nuovo = Path(pdf).read_bytes()
            ultimo = re.findall(rb"/ID \[<([0-9A-F]{32})> <([0-9A-F]{32})>\]", nuovo)
            self.assertEqual(ultimo[-1][0], esadecimale)  # il primo identificativo resta, il secondo cambia
            self.assertNotEqual(ultimo[-1][1], esadecimale)

    def test_nessuna_dicitura_non_tocca_il_file(self):
        pdf = self._pdf()
        prima = Path(pdf).read_bytes()
        self.assertEqual(self._timbra(pdf, ["Il Geologo"]), 0)
        self.assertEqual(Path(pdf).read_bytes(), prima)

    def test_senza_testi_o_senza_immagine_non_fa_nulla(self):
        pdf = self._pdf()
        prima = Path(pdf).read_bytes()
        self.assertEqual(self.t.timbra_pdf(self.ctx, pdf, self.grafica, []), 0)
        self.assertEqual(self.t.timbra_pdf(self.ctx, pdf, self.grafica, [""]), 0)
        self.assertEqual(self.t.timbra_pdf(self.ctx, pdf, None, ["Il Direttore"]), 0)
        self.assertEqual(Path(pdf).read_bytes(), prima)

    def test_file_non_pdf_solleva_e_resta_com_e(self):
        falso = Path(self.sessione.tmp) / "falso.pdf"
        falso.write_bytes(b"non e' un pdf")
        with self.assertRaises(Exception):
            self._timbra(str(falso))
        self.assertEqual(falso.read_bytes(), b"non e' un pdf")

    def test_altro_pypdf2_nel_percorso_non_oscura_quello_incluso(self):
        finto = types.ModuleType("PyPDF2")  # come un PyPDF2 3.x: niente modulo pdf
        originale = sys.modules.get("PyPDF2")
        sys.modules["PyPDF2"] = finto
        self.addCleanup(lambda: sys.modules.__setitem__("PyPDF2", originale) if originale else sys.modules.pop("PyPDF2", None))
        pdf, generic = self.t._pypdf2()
        self.assertTrue(hasattr(pdf, "PdfFileReader"))
        self.assertTrue(hasattr(generic, "IndirectObject"))

    def test_immagine_mancante_o_non_valida(self):
        self.assertIsNone(self.t.carica_grafica(self.ctx, ""))
        self.assertIsNone(self.t.carica_grafica(self.ctx, str(Path(self.sessione.tmp) / "non_esiste.png")))
        falso = Path(self.sessione.tmp) / "falso.png"
        falso.write_bytes(b"non e' un'immagine")
        self.assertIsNone(self.t.carica_grafica(self.ctx, str(falso)))

    def test_avvisi_senza_ripetizioni_e_azzerati(self):
        self.t.preleva_avvisi()
        self.t.avvisa("a")
        self.t.avvisa("a")
        self.t.avvisa("b")
        self.assertEqual(self.t.preleva_avvisi(), ["a", "b"])
        self.assertEqual(self.t.preleva_avvisi(), [])


if __name__ == "__main__":
    unittest.main()
