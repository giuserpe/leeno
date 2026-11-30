import xml.etree.ElementTree as ET
import zipfile
import os
import shutil

# This script is located in .agent/skills/leeno-sync-scorciatoie/scripts/
# The OXT source is at ../../../../src/Ultimus.oxt/ relative to this script's directory
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.abspath(os.path.join(SCRIPT_DIR, "..", "..", "..", ".."))
BASE_DIR = os.path.join(REPO_ROOT, "src", "Ultimus.oxt")

ACCEL_FILE = os.path.join(BASE_DIR, "Accelerators.xcu")
ADDONS_FILE = os.path.join(BASE_DIR, "Addons.xcu")
TEMPLATE_FILE = os.path.join(BASE_DIR, "template", "leeno", "Computo_LeenO.ods")

# Temporary working directory inside the repo (standard practice for LeenO tools)
TEMP_DIR = os.path.join(REPO_ROOT, "temp_sync_shortcuts")

# Descrizioni esplicite per comandi che non hanno un'etichetta parlante in Addons.xcu
# o la cui descrizione di fallback automatica risulterebbe criptica o incompleta.
CUSTOM_DESCRIPTIONS = {
    'pyleeno.MENU_hl': 'Converti testo cella in collegamento ipertestuale (file, web, email)',
    'pyleeno.vai_a_S2': 'Vai al foglio Situazione Contabile (S2)',
    'pyleeno.MENU_taglia_x': 'Taglia selezione (senza formattazione)',
    'pyleeno.MENU_undo': 'Annulla ultima operazione (Undo veloce)',
    'pyleeno.MENU_redo': 'Ripristina operazione annullata (Redo veloce)',
    'pyleeno.vai_a_Scorciatoie': 'Vai al foglio Scorciatoie (guida rapida)',
    'pyleeno.scelta_viste': 'Gestione e scelta viste del foglio (Viste)',
    'LeenoBasicBridge.Rinumera_TUTTI_Capitoli2': 'Rinumera capitoli/sottocapitoli e aggiorna subtotali',
    'pyleeno.MENU_colora_intera_voce': 'Colora intera voce con il colore della cella attiva',
    'pyleeno.MENU_numera_colonna': 'Inserisci/rimuovi numeri colonna guida',
    'pyleeno.MENU_filtro_descrizione': 'Filtra e raggruppa voci per testo nella descrizione',
    'pyleeno.MENU_copia_sorgente_per_git': 'Copia sorgenti nel repo locale e avvia interfaccia Git (DEV)',
    'Finale.Prepara_un_Doc_per_la_stampa': 'Prepara documento per la stampa (anteprima e impaginazione)',
    'pyleeno.MENU_avvia_IDE': 'Apri codice sorgente nell\'IDE esterno (DEV)',
    'pyleeno.zoom_ottimale': 'Zoom ottimale sulla selezione corrente',
    'pyleeno.paste_smart': 'Incolla speciale multi-rigo (crea righe di misura automatiche)',
}

# We dynamically register all namespaces later, but we need these for XPath queries in this script
NS = {
    'oor': 'http://openoffice.org/2001/registry',
    'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    'table': 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
    'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
    'calcext': 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0',
    'style': 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'
}

def format_shortcut_name(raw):
    parts = raw.split('_')
    key = parts[0]
    mods = parts[1:]
    key_map = {'DELETE': 'Del', 'INSERT': 'Ins', 'COMMA': ',', 'ADD': '+', 'SUBTRACT': '-'}
    res = []
    if 'MOD1' in mods: res.append('Ctrl')
    if 'SHIFT' in mods: res.append('Shift')
    if 'MOD2' in mods: res.append('Alt')
    res.append(key_map.get(key, key).capitalize())
    return '+'.join(res)

def sync():
    if not os.path.exists(TEMP_DIR):
        os.makedirs(TEMP_DIR)

    # 1. Parse Accelerators
    accel_shortcuts = []
    accel_tree = ET.parse(ACCEL_FILE)
    module_node = accel_tree.getroot().find(".//node[@oor:name='com.sun.star.sheet.SpreadsheetDocument']", NS)
    if module_node is not None:
        for node in module_node.findall("node", NS):
            name = node.get(f'{{{NS["oor"]}}}name')
            val = node.find(".//prop[@oor:name='Command']/value", NS)
            if val is not None:
                accel_shortcuts.append({'name': name, 'cmd': val.text})

    # 2. Parse Addons Labels
    labels = {}
    addons_tree = ET.parse(ADDONS_FILE)
    for node in addons_tree.getroot().findall(".//node"):
        u = node.find("prop[@oor:name='URL']/value", NS)
        t = node.find("prop[@oor:name='Title']/value", NS)
        if u is not None and t is not None:
            labels[u.text] = t.text

    # 3. Unzip ODS
    unzipped_path = os.path.join(TEMP_DIR, "ods_content")
    if os.path.exists(unzipped_path): shutil.rmtree(unzipped_path)
    with zipfile.ZipFile(TEMPLATE_FILE, 'r') as zip_ref:
        zip_ref.extractall(unzipped_path)

    content_xml = os.path.join(unzipped_path, "content.xml")
    
    # Read original root tag to preserve all namespaces perfectly
    with open(content_xml, 'r', encoding='utf-8') as f:
        xml_text = f.read()
    import re
    orig_root_tag_match = re.search(r'<office:document-content[^>]*>', xml_text)
    orig_root_tag = orig_root_tag_match.group(0) if orig_root_tag_match else None

    # Extract all namespaces to prevent corruption of prefix namespaces like 'of:'
    namespaces = dict([
        node for _, node in ET.iterparse(content_xml, events=['start-ns'])
    ])
    for prefix, uri in namespaces.items():
        if prefix != '':
            ET.register_namespace(prefix, uri)

    tree = ET.parse(content_xml)
    root = tree.getroot()
    sheet = root.find(".//table:table[@table:name='Scorciatoie']", NS)

    if sheet is None:
        print("Scorciatoie sheet not found!")
        return

    # Categorize
    groups = {'CTRL+SHIFT': [], 'CTRL': [], 'SHIFT': [], 'ALT': [], 'OTHER': []}
    for s in accel_shortcuts:
        name, cmd = s['name'], s['cmd']
        readable = format_shortcut_name(name)
        macro = cmd.replace("service:org.giuseppe-vizziello.leeno.dispatcher?", "").replace("vnd.sun.star.script:UltimusFree2.", "").split('?')[0]
        if macro in CUSTOM_DESCRIPTIONS:
            desc = CUSTOM_DESCRIPTIONS[macro]
        elif cmd in CUSTOM_DESCRIPTIONS:
            desc = CUSTOM_DESCRIPTIONS[cmd]
        elif cmd in labels:
            desc = labels[cmd]
        else:
            clean_cmd = cmd.split('?')[0]
            desc = clean_cmd.split('.')[-1].replace('MENU_', '').replace('_', ' ').capitalize()

        target = 'OTHER'
        if 'MOD1' in name and 'SHIFT' in name: target = 'CTRL+SHIFT'
        elif 'MOD1' in name: target = 'CTRL'
        elif 'SHIFT' in name: target = 'SHIFT'
        elif 'MOD2' in name: target = 'ALT'
        groups[target].append((readable, desc, macro))

    toolbar_combos = [
        ('Ctrl + Click', "Toolbar 'Filtra codice': vai alla prossima voce", 'MENU_filtra_codice'),
        ('Shift + Click', "Toolbar 'Filtra codice': vai alla voce precedente", 'MENU_filtra_codice'),
        ('Ctrl+Shift + Click', "Toolbar 'Filtra codice': filtra con salto/foglio alternativo", 'MENU_filtra_codice'),
        ('Ctrl + Click', "Toolbar 'Struttura Computo M': mostra Super Categoria", 'struttura_ComputoM'),
        ('Shift + Click', "Toolbar 'Struttura Computo M': mostra Categoria", 'struttura_ComputoM'),
        ('Ctrl+Shift + Click', "Toolbar 'Struttura Computo M': mostra Sotto Categoria", 'struttura_ComputoM'),
        ('Ctrl + Click', "Toolbar 'Struttura CONTAB': mostra Super Categoria", 'struttura_CONTAB'),
        ('Shift + Click', "Toolbar 'Struttura CONTAB': mostra Categoria", 'struttura_CONTAB'),
        ('Ctrl+Shift + Click', "Toolbar 'Struttura CONTAB': mostra Sotto Categoria", 'struttura_CONTAB'),
        ('Ctrl + Click', "Toolbar importazione XPWE: attiva importazione DCF speciale", 'MENU_XPWE_import'),
        ('Ctrl + Click', "Toolbar VDS: esegue MENU_costo_elementare_", 'MENU_prefisso_VDS_'),
        ('Ctrl + Click', "Toolbar 'Inserisci SuperCategoria': applica lo stile di livello alla riga corrente senza inserirne una nuova", 'MENU_Inser_SuperCapitolo'),
        ('Ctrl + Click', "Toolbar 'Inserisci Categoria': applica lo stile di livello alla riga corrente senza inserirne una nuova", 'MENU_Inser_Capitolo'),
        ('Ctrl + Click', "Toolbar 'Inserisci SottoCategoria': applica lo stile di livello alla riga corrente senza inserirne una nuova", 'MENU_Inser_SottoCapitolo'),
        ('Ctrl + Click', "Toolbar 'Trova voce in Elenco Prezzi o Analisi di Prezzo': cerca direttamente in Analisi di Prezzo", 'MENU_cerca_in_elenco'),
        ('Ctrl + Click', "Toolbar 'Vedi voce precedente': inserisce solo il riferimento, senza duplicare la riga corrente", 'MENU_vedi_voce'),
        ('Ctrl + Click', "Toolbar 'Riepilogo quantitativo': cancella il riepilogo invece di inserirlo", 'riepilogo_quantita'),
        ('Ctrl + Click', "Toolbar 'Detrai Partita Provvisoria': annulla le partite provvisorie sospese", 'MENU_partita_detrai'),
    ]

    # Build rows
    rows = sheet.findall('table:table-row', NS)[:6] # Keep header

    def add_sec(title, items):
        if not items: return
        # Section title
        r = ET.Element(f'{{{NS["table"]}}}table-row', {f'{{{NS["table"]}}}style-name': 'ro33'})
        r.append(ET.Element(f'{{{NS["table"]}}}table-cell'))
        c = ET.SubElement(r, f'{{{NS["table"]}}}table-cell', {f'{{{NS["table"]}}}style-name': 'ce594', f'{{{NS["office"]}}}value-type': 'string', f'{{{NS["table"]}}}number-columns-spanned': '3'})
        ET.SubElement(c, f'{{{NS["text"]}}}p').text = title
        r.append(ET.Element(f'{{{NS["table"]}}}covered-table-cell', {f'{{{NS["table"]}}}number-columns-repeated': '2'}))
        r.append(ET.Element(f'{{{NS["table"]}}}table-cell', {f'{{{NS["table"]}}}number-columns-repeated': '16380'}))
        rows.append(r)

        for short, d, m in sorted(items):
            row = ET.Element(f'{{{NS["table"]}}}table-row')
            row.append(ET.Element(f'{{{NS["table"]}}}table-cell'))
            c1 = ET.SubElement(row, f'{{{NS["table"]}}}table-cell', {f'{{{NS["office"]}}}value-type': 'string', f'{{{NS["table"]}}}style-name': 'ce594'})
            p1 = ET.SubElement(c1, f'{{{NS["text"]}}}p')
            ET.SubElement(p1, f'{{{NS["text"]}}}span', {f'{{{NS["text"]}}}style-name': 'T4'}).text = short

            c2 = ET.SubElement(row, f'{{{NS["table"]}}}table-cell', {f'{{{NS["office"]}}}value-type': 'string'})
            ET.SubElement(c2, f'{{{NS["text"]}}}p').text = d

            c3 = ET.SubElement(row, f'{{{NS["table"]}}}table-cell', {f'{{{NS["office"]}}}value-type': 'string'})
            p3 = ET.SubElement(c3, f'{{{NS["text"]}}}p')
            ET.SubElement(p3, f'{{{NS["text"]}}}span', {f'{{{NS["text"]}}}style-name': 'T5'}).text = m
            row.append(ET.Element(f'{{{NS["table"]}}}table-cell', {f'{{{NS["table"]}}}number-columns-repeated': '16380'}))
            rows.append(row)
        # Empty row
        rows.append(ET.Element(f'{{{NS["table"]}}}table-row'))

    add_sec("Combinazioni con CTRL", groups['CTRL'])
    add_sec("Combinazioni con SHIFT", groups['SHIFT'])
    add_sec("Combinazioni con CTRL+SHIFT", groups['CTRL+SHIFT'])
    add_sec("Combinazioni con ALT", groups['ALT'])
    add_sec("Combinazioni toolbar + tastiera", toolbar_combos)

    for r in list(sheet.findall('table:table-row', NS)): sheet.remove(r)
    for r in rows: sheet.append(r)

    tree.write(content_xml, encoding='utf-8', xml_declaration=True)

    # Restore original root tag to ensure namespaces like 'of:' are preserved
    if orig_root_tag:
        with open(content_xml, 'r', encoding='utf-8') as f:
            new_xml = f.read()
        new_xml = re.sub(r'<office:document-content[^>]*>', orig_root_tag, new_xml, count=1)
        with open(content_xml, 'w', encoding='utf-8') as f:
            f.write(new_xml)

    # Re-zip
    bak_file = TEMPLATE_FILE + ".bak"
    shutil.copy2(TEMPLATE_FILE, bak_file)
    with zipfile.ZipFile(TEMPLATE_FILE, 'w', zipfile.ZIP_DEFLATED) as zip_out:
        for root, dirs, files in os.walk(unzipped_path):
            for file in files:
                fp = os.path.join(root, file)
                zip_out.write(fp, os.path.relpath(fp, unzipped_path))

    shutil.rmtree(TEMP_DIR)
    print(f"Aggiornamento completato. Backup creato in {os.path.basename(bak_file)}")

if __name__ == "__main__":
    sync()
