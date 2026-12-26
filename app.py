from flask import Flask, render_template, request, send_file
import sqlite3
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape

app = Flask(__name__)
app.secret_key = "change_me_secret"
DB = "legaltech.db"

def init_db():
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS clients (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nom TEXT, email TEXT, date TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        client_id INTEGER, type_doc TEXT, contenu TEXT, date TEXT)""")
    conn.commit()
    conn.close()

init_db()

def generer_docx(contenu, filename):
    """Genere un .docx minimal sans dependance externe."""
    paragraphes = ""
    for line in contenu.split("\n"):
        paragraphes += '<w:p><w:r><w:t xml:space="preserve">' + escape(line) + '</w:t></w:r></w:p>'

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:body>' + paragraphes + '</w:body>'
        '</w:document>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )

    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(filename, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", document_xml)

MODELES = {
    "statuts_sarl": {
        "titre": "Statuts de SARL (OHADA)",
        "champs": [
            ("denomination", "Denomination sociale"),
            ("siege", "Siege social"),
            ("capital", "Capital social (FCFA)"),
            ("gerant", "Nom du gerant"),
            ("associes", "Liste des associes"),
        ],
        "template": """STATUTS DE SARL
================

Entre les soussignes :
{associes}

Il a été constitué une société à responsabilité limitée aux conditions suivantes :

ARTICLE 1 - DENOMINATION
La societe a pour denomination : {denomination}

ARTICLE 2 - SIEGE SOCIAL
Le siege social est fixe a : {siege}

ARTICLE 3 - CAPITAL SOCIAL
Le capital social est fixe a {capital} FCFA.

ARTICLE 4 - GERANCE
La societe est geree par : {gerant}

Fait a {lieu}, le {date}
"""
    },
    "contrat_prestation": {
        "titre": "Contrat de prestation de services",
        "champs": [
            ("prestataire", "Nom du prestataire"),
            ("client", "Nom du client"),
            ("objet", "Objet de la prestation"),
            ("prix", "Montant (FCFA)"),
            ("duree", "Duree"),
        ],
        "template": """CONTRAT DE PRESTATION DE SERVICES
==================================

ENTRE :
Le prestataire : {prestataire}
Le client : {client}

ARTICLE 1 - OBJET
{objet}

ARTICLE 2 - PRIX
Le prix est fixe a {prix} FCFA.

ARTICLE 3 - DUREE
{duree}

Fait a {lieu}, le {date}
"""
    }
}

@app.route("/")
def accueil():
    return render_template("index.html")

@app.route("/generateur")
def generateur():
    return render_template("generateur.html", modeles=MODELES)

@app.route("/generer", methods=["POST"])
def generer():
    type_doc = request.form.get("type_doc")
    modele = MODELES[type_doc]
    champs = {}
    for key, label in modele["champs"]:
        champs[key] = request.form.get(key, "").strip()
        if not champs[key]:
            return f"Le champ '{label}' est obligatoire.", 400
    champs["lieu"] = request.form.get("lieu", "").strip()
    champs["date"] = datetime.now().strftime("%d/%m/%Y")
    if not champs["lieu"]:
        return "Le champ 'Lieu de signature' est obligatoire.", 400
    contenu = modele["template"].format(**champs)
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("INSERT INTO clients (nom, email, date) VALUES (?,?,?)",
              (request.form.get("client_nom", ""), request.form.get("client_email", ""),
               datetime.now().isoformat()))
    cid = c.lastrowid
    c.execute("INSERT INTO documents (client_id, type_doc, contenu, date) VALUES (?,?,?,?)",
              (cid, type_doc, contenu, datetime.now().isoformat()))
    conn.commit()
    conn.close()
    filename = "doc_" + str(cid) + ".docx"
    generer_docx(contenu, filename)
    return send_file(filename, as_attachment=True)

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
