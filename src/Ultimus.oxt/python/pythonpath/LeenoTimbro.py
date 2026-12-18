########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################
"""
Timbro sulle firme dei PDF esportati.

Lavora sul PDF finito, qualunque sia l'elaborato (celle, piè di pagina, copertine):
1. importa il PDF in Draw, che ne legge le posizioni esatte dei testi, e cerca le righe che iniziano con una
   delle diciture (ad esempio "Il Direttore dei Lavori");
2. fa produrre a Draw un PDF con la sola immagine del timbro;
3. aggiunge il timbro sopra il contenuto delle pagine con un aggiornamento incrementale: i byte del PDF
   esportato da Calc restano identici e si accodano solo i nuovi oggetti. Cosi' non si altera nulla di
   cio' che rende il file PDF/A (metadati, profilo colore, font incorporati, struttura).

Il timbro e' sopra il contenuto perche' lo sfondo bianco delle celle resta anche nel PDF.
Il PyPDF2 incluso nell'estensione serve solo a leggere i PDF: si carica con un nome proprio
(`_pypdf2`), cosi' nessun altro PyPDF2 installato sul computer puo' prendere il suo posto.
"""

import hashlib
import importlib
import io
import os
import re
import sys
import tempfile
import time
import types

import uno

# Dimensione del lato lungo del timbro e spostamento orizzontale del suo centro rispetto al centro della
# dicitura, in 1/100 di mm: 5 pt a destra come nello script timbra_pdf.py da cui deriva la funzione,
# meno 10 mm verso sinistra.
DIMENSIONE_TIMBRO = 2822
SPOSTAMENTO_X = 176 - 1000

# Testi cercati se l'utente non ne ha impostati altri (ricerca senza distinzione tra maiuscole e minuscole).
TESTI_PREDEFINITI = ('Il Direttore', 'Il Responsabile', 'Il Progettista')

_avvisi = []


def avvisa(testo):
    """Registra un avviso da mostrare a fine esportazione."""
    if testo not in _avvisi:
        _avvisi.append(testo)


def preleva_avvisi():
    """Restituisce gli avvisi raccolti e li azzera."""
    res = list(_avvisi)
    del _avvisi[:]
    return res


def _pypdf2():
    """
    Moduli `pdf` e `generic` del PyPDF2 incluso nell'estensione. Si caricano con un nome di pacchetto
    privato perche' un altro PyPDF2 (anche piu' recente, senza il modulo `pdf`) potrebbe precederlo nel
    percorso di ricerca, e `PyPDF2/__init__.py` non e' nel repository (.gitignore).
    """
    nome = '_LeenoPyPDF2'
    if nome + '.pdf' not in sys.modules:
        pacchetto = types.ModuleType(nome)
        pacchetto.__path__ = [os.path.join(os.path.dirname(os.path.abspath(__file__)), 'PyPDF2')]
        sys.modules[nome] = pacchetto
    return importlib.import_module(nome + '.pdf'), importlib.import_module(nome + '.generic')


def carica_grafica(ctx, percorso):
    """
    Carica l'immagine del timbro come oggetto grafico UNO, leggendo il file da un flusso (indipendente
    dal sistema operativo e dai caratteri del percorso). Ritorna None se il file non esiste o non e'
    un'immagine leggibile; gli errori UNO passano a chi chiama.
    """
    if not percorso or not os.path.isfile(percorso):
        return None
    smgr = ctx.ServiceManager
    sfa = smgr.createInstanceWithContext('com.sun.star.ucb.SimpleFileAccess', ctx)
    provider = smgr.createInstanceWithContext('com.sun.star.graphic.GraphicProvider', ctx)
    flusso = sfa.openFileRead(uno.systemPathToFileUrl(percorso))
    try:
        proprieta = uno.createUnoStruct('com.sun.star.beans.PropertyValue', 'InputStream', 0, flusso, 0)
        return provider.queryGraphic((proprieta,))
    finally:
        flusso.closeInput()


def _proprieta(**valori):
    return tuple(uno.createUnoStruct('com.sun.star.beans.PropertyValue', nome, 0, valore, 0)
                 for nome, valore in valori.items())


def _normalizza(testo):
    """Minuscolo e spazi (anche tabulazioni e a capo) ridotti a uno: per confrontare testi di origine diversa."""
    return ' '.join(testo.lower().split())


def _misure(grafica):
    """Larghezza e altezza del timbro (1/100 di mm): il lato lungo e' DIMENSIONE_TIMBRO, proporzioni invariate."""
    px = grafica.SizePixel
    if not px or px.Width <= 0 or px.Height <= 0 or px.Width == px.Height:
        return DIMENSIONE_TIMBRO, DIMENSIONE_TIMBRO
    if px.Width > px.Height:
        return DIMENSIONE_TIMBRO, round(DIMENSIONE_TIMBRO * px.Height / px.Width)
    return round(DIMENSIONE_TIMBRO * px.Width / px.Height), DIMENSIONE_TIMBRO


def _forme(contenitore):
    """Forme di una pagina Draw, entrando nei gruppi."""
    for i in range(contenitore.getCount()):
        forma = contenitore.getByIndex(i)
        if forma.supportsService('com.sun.star.drawing.GroupShape'):
            yield from _forme(forma)
        else:
            yield forma


def _trova_nel_pdf(desktop, percorso_pdf, testi):
    """
    Importa il PDF in Draw e cerca le diciture. Ritorna, per ogni pagina, [(x, y)] in 1/100 di mm
    dall'angolo in alto a sinistra: il centro del testo cercato. Conta la riga che *inizia* con la dicitura
    (non una frase che la nomina a meta'); se la forma contiene anche altro testo il centro e' stimato in
    proporzione ai caratteri.
    """
    doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(percorso_pdf), '_blank', 0,
                                       _proprieta(Hidden=True, FilterName='draw_pdf_import'))
    if doc is None:
        raise RuntimeError('importazione del PDF in Draw non riuscita')
    try:
        cercati = [t.lower() for t in testi]
        pagine = []
        for i in range(doc.DrawPages.getCount()):
            trovati = []
            for forma in _forme(doc.DrawPages.getByIndex(i)):
                testo = getattr(forma, 'String', '')
                minuscolo = testo.lower()
                inizio = len(minuscolo) - len(minuscolo.lstrip())
                for t in cercati:
                    if t and minuscolo.startswith(t, inizio):
                        frazione = (inizio + len(t) / 2) / len(testo)
                        trovati.append((forma.Position.X + round(forma.Size.Width * frazione),
                                        forma.Position.Y + forma.Size.Height // 2))
                        break
            pagine.append(trovati)
        return pagine
    finally:
        doc.close(True)


def _esporta_timbro(desktop, grafica, percorso):
    """PDF di una pagina con il solo timbro: serve per prelevarne l'immagine."""
    doc = desktop.loadComponentFromURL('private:factory/sdraw', '_blank', 0, _proprieta(Hidden=True))
    try:
        w, h = _misure(grafica)
        pagina = doc.DrawPages.getByIndex(0)
        forma = doc.createInstance('com.sun.star.drawing.GraphicObjectShape')
        pagina.add(forma)
        forma.setPropertyValue('Graphic', grafica)
        forma.Size = uno.createUnoStruct('com.sun.star.awt.Size', w, h)
        forma.Position = uno.createUnoStruct('com.sun.star.awt.Point', 1000, 1000)
        dati = uno.Any('[]com.sun.star.beans.PropertyValue',
                       _proprieta(UseLosslessCompression=True, ReduceImageResolution=True, MaxImageResolution=300))
        doc.storeToURL(uno.systemPathToFileUrl(percorso),
                       _proprieta(FilterName='draw_pdf_Export', FilterData=dati))
    finally:
        doc.close(True)


class _Aggiornamento:
    """
    Aggiornamento incrementale di un PDF: gli oggetti nuovi o modificati si accodano al file originale con
    una nuova sezione xref e un nuovo trailer; il contenuto precedente non viene toccato.
    """

    def __init__(self, dati, lettore, generic):
        self._generic = generic
        self.dati = dati
        self.lettore = lettore
        self.trailer = lettore.trailer
        self.prossimo = int(dict.get(self.trailer, '/Size'))
        self.oggetti = {}  # numero -> (generazione, byte dell'oggetto)

    def nuovo_numero(self):
        numero = self.prossimo
        self.prossimo += 1
        return numero

    def _serializza(self, valore):
        flusso = io.BytesIO()
        valore.writeToStream(flusso, None)
        return flusso.getvalue()

    def scrivi(self, numero, valore, generazione=0):
        self.oggetti[numero] = (generazione, ('%d %d obj\n' % (numero, generazione)).encode('ascii')
                                + self._serializza(valore) + b'\nendobj\n')

    def riferimento(self, numero, generazione=0):
        return self._generic.IndirectObject(numero, generazione, None)

    def copia_da(self, altro_lettore, oggetto):
        """Copia nel PDF un oggetto di un altro PDF con tutto cio' che richiama; ritorna il suo riferimento."""
        g = self._generic
        mappa = {}
        coda = []

        def converti(v):
            if isinstance(v, g.IndirectObject):
                chiave = (v.idnum, v.generation)
                if chiave not in mappa:
                    mappa[chiave] = self.nuovo_numero()
                    coda.append((mappa[chiave], v.getObject()))
                return self.riferimento(mappa[chiave])
            if isinstance(v, g.StreamObject):
                copia = v.__class__()
                copia._data = v._data
                for k, x in dict.items(v):
                    dict.__setitem__(copia, k, converti(x))
                return copia
            if isinstance(v, g.DictionaryObject):
                copia = g.DictionaryObject()
                for k, x in dict.items(v):
                    dict.__setitem__(copia, k, converti(x))
                return copia
            if isinstance(v, g.ArrayObject):
                return g.ArrayObject([converti(x) for x in list.__iter__(v)])
            return v

        radice = self.nuovo_numero()
        coda.append((radice, oggetto))
        while coda:
            numero, valore = coda.pop()
            self.scrivi(numero, converti(valore))
        return self.riferimento(radice)

    def flusso_contenuto(self, testo):
        """Nuovo flusso di contenuto di pagina (non compresso); ritorna il suo riferimento."""
        flusso = self._generic.DecodedStreamObject()
        flusso.setData(testo.encode('ascii'))
        numero = self.nuovo_numero()
        self.scrivi(numero, flusso)
        return self.riferimento(numero)

    def risultato(self):
        """Byte del PDF aggiornato."""
        g = self._generic
        originale = self.dati if self.dati.endswith(b'\n') else self.dati + b'\n'
        trovato = re.search(rb'startxref\s+(\d+)\s+%%EOF\s*$', self.dati)
        if not trovato:
            raise ValueError('PDF senza startxref finale')
        precedente = int(trovato.group(1))
        if self.dati[precedente:precedente + 4] != b'xref':
            raise ValueError('PDF con tabella xref compressa: aggiornamento non supportato')
        uscita = io.BytesIO()
        uscita.write(originale)
        posizioni = {}
        for numero in sorted(self.oggetti):
            posizioni[numero] = uscita.tell()
            uscita.write(self.oggetti[numero][1])
        inizio_xref = uscita.tell()
        uscita.write(b'xref\n')
        numeri = sorted(self.oggetti)
        i = 0
        while i < len(numeri):
            j = i
            while j + 1 < len(numeri) and numeri[j + 1] == numeri[j] + 1:
                j += 1
            uscita.write(('%d %d\n' % (numeri[i], j - i + 1)).encode('ascii'))
            for n in numeri[i:j + 1]:
                uscita.write(('%010d %05d n \n' % (posizioni[n], self.oggetti[n][0])).encode('ascii'))
            i = j + 1
        voci = [b'/Size %d' % self.prossimo, b'/Prev %d' % precedente]
        for chiave in ('/Root', '/Info'):
            rif = dict.get(self.trailer, chiave)
            if rif is not None:
                voci.append(chiave.encode('ascii') + b' %d %d R' % (rif.idnum, rif.generation))
        # /ID letto dal trailer del file: PyPDF2 lo restituisce a volte come testo e a volte come byte
        identificativo = re.search(rb'/ID\s*\[\s*<([0-9A-Fa-f]+)>', self.dati[precedente:])
        if identificativo:
            primo = bytes.fromhex(identificativo.group(1).decode('ascii'))
            secondo = hashlib.md5(primo + repr(time.time()).encode('ascii') + originale[-64:]).digest()
            voci.append(b'/ID [<' + primo.hex().upper().encode('ascii') + b'> <'
                        + secondo.hex().upper().encode('ascii') + b'>]')
        uscita.write(b'trailer\n<<' + b'\n'.join(voci) + b'\n>>\nstartxref\n%d\n%%%%EOF\n' % inizio_xref)
        return uscita.getvalue()


def _pagine(lettore, generic):
    """Pagine del PDF in ordine: [(riferimento, dizionario, risorse ereditate, MediaBox ereditata)]."""
    risultato = []

    def visita(rif, ereditati):
        dizionario = rif.getObject()
        propri = dict(ereditati)
        for chiave in ('/Resources', '/MediaBox'):
            valore = dict.get(dizionario, chiave)
            if valore is not None:
                propri[chiave] = valore
        if dict.get(dizionario, '/Type') == '/Pages':
            for figlio in list.__iter__(dict.get(dizionario, '/Kids').getObject()):
                visita(figlio, propri)
        else:
            risultato.append((rif, dizionario, propri))

    visita(dict.get(lettore.trailer['/Root'].getObject(), '/Pages'), {})
    return risultato


def _immagine_del_timbro(lettore, generic):
    """Oggetto immagine (XObject) della prima pagina del PDF con il solo timbro."""
    pagina = lettore.getPage(0)
    risorse = pagina['/Resources'].getObject()

    def cerca(xobjects, livello):
        for _, voce in dict.items(xobjects.getObject()):
            oggetto = voce.getObject()
            sottotipo = dict.get(oggetto, '/Subtype')
            if sottotipo == '/Image':
                return oggetto
            if sottotipo == '/Form' and livello < 3 and '/Resources' in oggetto:
                interno = oggetto['/Resources'].getObject()
                if '/XObject' in interno:
                    trovato = cerca(interno['/XObject'], livello + 1)
                    if trovato is not None:
                        return trovato
        return None

    immagine = cerca(risorse['/XObject'], 0) if '/XObject' in risorse else None
    if immagine is None:
        raise ValueError('immagine del timbro non trovata nel PDF di Draw')
    return immagine


def _aggiungi_timbri(dati, dati_timbro, timbri, w, h):
    """
    Byte del PDF `dati` con il timbro sulle pagine indicate. `timbri`: {indice pagina: [(x, y)]} con x, y in
    1/100 di mm dall'angolo in alto a sinistra; w, h: misure del timbro in 1/100 di mm.
    """
    pdf, generic = _pypdf2()
    lettore = pdf.PdfFileReader(io.BytesIO(dati))
    sorgente = pdf.PdfFileReader(io.BytesIO(dati_timbro))
    agg = _Aggiornamento(dati, lettore, generic)
    immagine = agg.copia_da(sorgente, _immagine_del_timbro(sorgente, generic))
    aperto = agg.flusso_contenuto('q\n')
    pt = 72 / 2540
    for i, (rif, pagina, ereditati) in enumerate(_pagine(lettore, generic)):
        centri = timbri.get(i)
        if not centri:
            continue
        mediabox = [float(v) for v in ereditati['/MediaBox'].getObject()]
        sinistra, basso, alto = mediabox[0], mediabox[1], mediabox[3]
        comandi = ['Q\n']
        for x, y in centri:
            comandi.append('q %.3f 0 0 %.3f %.3f %.3f cm /LeenoTimbro Do Q\n'
                           % (w * pt, h * pt, sinistra + (x + SPOSTAMENTO_X - w / 2) * pt, alto - (y + h / 2) * pt))
        chiuso = agg.flusso_contenuto(''.join(comandi))
        # risorse: copia di quelle della pagina (anche ereditate o condivise) con il timbro in piu'
        risorse = generic.DictionaryObject()
        originali = ereditati['/Resources'].getObject()
        for k, v in dict.items(originali):
            dict.__setitem__(risorse, k, v)
        xobject = generic.DictionaryObject()
        if '/XObject' in originali:
            for k, v in dict.items(originali['/XObject'].getObject()):
                dict.__setitem__(xobject, k, v)
        dict.__setitem__(xobject, generic.NameObject('/LeenoTimbro'), immagine)
        dict.__setitem__(risorse, generic.NameObject('/XObject'), xobject)
        nuova = generic.DictionaryObject()
        for k, v in dict.items(pagina):
            dict.__setitem__(nuova, k, v)
        contenuti = dict.get(pagina, '/Contents')
        esistenti = contenuti.getObject() if contenuti is not None else None
        if isinstance(esistenti, generic.ArrayObject):
            elenco = list(list.__iter__(esistenti))
        else:
            elenco = [contenuti] if contenuti is not None else []
        dict.__setitem__(nuova, generic.NameObject('/Contents'), generic.ArrayObject([aperto] + elenco + [chiuso]))
        dict.__setitem__(nuova, generic.NameObject('/Resources'), risorse)
        agg.scrivi(rif.idnum, nuova, rif.generation)
    return agg.risultato()


def timbra_pdf(ctx, percorso_pdf, grafica, testi):
    """
    Timbra nel PDF gia' esportato le righe che iniziano con una delle diciture. Ritorna il numero di timbri
    inseriti; se non trova nessuna dicitura il file non e' toccato. Gli errori passano a chi chiama: il
    file originale resta com'e'.
    """
    testi = [t for t in testi if t]
    if not testi or grafica is None:
        return 0
    desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    pagine = _trova_nel_pdf(desktop, percorso_pdf, testi)
    timbri = {i: sorted(centri) for i, centri in enumerate(pagine) if centri}
    if not timbri:
        return 0
    descrittore, temporaneo = tempfile.mkstemp(suffix='.pdf')
    os.close(descrittore)
    try:
        _esporta_timbro(desktop, grafica, temporaneo)
        with open(percorso_pdf, 'rb') as f:
            dati = f.read()
        with open(temporaneo, 'rb') as f:
            dati_timbro = f.read()
    finally:
        os.remove(temporaneo)
    w, h = _misure(grafica)
    nuovi = _aggiungi_timbri(dati, dati_timbro, timbri, w, h)
    scritto = percorso_pdf + '.tmp'
    try:
        with open(scritto, 'wb') as f:
            f.write(nuovi)
        os.replace(scritto, percorso_pdf)
    finally:
        if os.path.exists(scritto):
            os.remove(scritto)
    return sum(len(c) for c in timbri.values())
