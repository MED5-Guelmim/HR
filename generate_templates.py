"""
Generate official document templates for Taalim HR Suite (v3).

Strategy: Clone template_attestation.docx and ONLY modify the text
content of existing paragraphs. Never delete or add paragraphs.
This preserves all images, headers, logos, margins, spacing, alignment,
and keeps everything on ONE page.

Original template structure (21 paragraphs):
  P0:  TITLE (CENTER, bold, 24pt)
  P1:  (empty)
  P2:  "Je soussigne, le Proviseur..." intro line
  P3:  "Le nomme : {{NAME}}"
  P4:  "D.O.T.I : {{PPR}}"
  P5:  "Numero C.I.N : {{CIN}}"
  P6:  "Cadre : {{GRADE}}"
  P7:  "Date de recrutement : {{RECRUIT_DATE}}"
  P8:  "Specialite : {{DISCIPLINE}}"
  P9:  "Etablissement : Lycee..."
  P10: Body statement
  P11: Closing statement
  P12: "Fait a Guelmim le : {{DATE}}"
  P13: (empty)
  P14: "P/O Du Directeur..."
  P15: "Le Proviseur Du Lycee"
  P16: "Signature et cachet :"
  P17-P20: (empty / trailing)
"""

import docx
from docx.shared import Pt
import os

TEMPLATE_SOURCE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    'templates', 'template_attestation.docx'
)
TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates')


def set_text(para, text):
    """
    Replace all text in a paragraph while preserving paragraph-level
    formatting (alignment, spacing, indentation) and run-level formatting
    (font size, bold, name). Only the text content changes.
    """
    if para.runs:
        para.runs[0].text = text
        for run in para.runs[1:]:
            run.text = ''
    else:
        run = para.add_run(text)
        run.font.size = Pt(14)


def set_multiline(para, lines):
    """
    Set paragraph text to multiple lines using soft breaks (Shift+Enter).
    All lines stay in the SAME paragraph, so spacing/alignment is preserved
    and no extra paragraph gap is added.
    """
    if not lines:
        return

    font_size = Pt(14)
    if para.runs and para.runs[0].font.size:
        font_size = para.runs[0].font.size

    # Set first line in existing first run
    if para.runs:
        para.runs[0].text = lines[0]
        for run in para.runs[1:]:
            run.text = ''
    else:
        r = para.add_run(lines[0])
        r.font.size = font_size

    # Add remaining lines with soft breaks
    for line_text in lines[1:]:
        para.runs[-1].add_break()
        new_run = para.add_run(line_text)
        new_run.font.size = font_size


# ═══════════════════════════════════════════════════════════
#  TEMPLATES — Each function modifies only the text content
# ═══════════════════════════════════════════════════════════


def create_attestation_salaire():
    """Attestation de Salaire — salary certificate."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    # Only change: title + body text
    set_text(p[0], "ATTESTATION DE SALAIRE")
    set_multiline(p[10], [
        "      Perçoit un salaire mensuel net de :\xa0............................................... Dirhams.",
        "      En lettres :\xa0...........................................................................................",
    ])
    # P11 closing stays the same ("La présente attestation est délivrée...")

    doc.save(os.path.join(TEMPLATES_DIR, 'attestation_salaire.docx'))
    print("  Created: attestation_salaire.docx")


def create_attestation_presence():
    """Attestation de Présence — presence/attendance certificate."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "ATTESTATION DE PR\u00c9SENCE")
    set_text(p[10],
        "      Est pr\u00e9sent(e) \u00e0 son poste de travail et exerce "
        "r\u00e9guli\u00e8rement ses fonctions au sein de "
        "l\u2019\u00e9tablissement mentionn\u00e9 ci-dessus.")

    doc.save(os.path.join(TEMPLATES_DIR, 'attestation_presence.docx'))
    print("  Created: attestation_presence.docx")


def create_autorisation_quitter_territoire():
    """Autorisation de Quitter le Territoire National."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "AUTORISATION DE QUITTER LE TERRITOIRE NATIONAL")
    set_text(p[2],
        "        Je soussign\u00e9, le Proviseur Du Lyc\u00e9e Mohamed V "
        "\u00e0 Guelmim autorise\xa0:")
    set_multiline(p[10], [
        "      \u00c0 quitter le territoire national pendant la p\u00e9riode "
        "des vacances scolaires.",
        "      Du :\xa0...........................    Au :\xa0...........................",
        "      Destination :\xa0.................................................................................",
    ])
    set_text(p[11],
        "      La pr\u00e9sente autorisation est d\u00e9livr\u00e9e \u00e0 "
        "l\u2019int\u00e9ress\u00e9(e), \u00e0 sa demande, pour servir et "
        "valoir ce que de droit.")

    doc.save(os.path.join(TEMPLATES_DIR, 'autorisation_quitter_territoire.docx'))
    print("  Created: autorisation_quitter_territoire.docx")


def create_ordre_mission():
    """Ordre de Mission — mission/travel order."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "ORDRE DE MISSION")
    set_text(p[2],
        "        Le Proviseur Du Lyc\u00e9e Mohamed V \u00e0 Guelmim "
        "ordonne \u00e0\xa0:")
    set_multiline(p[10], [
        "      De se rendre \u00e0 :\xa0................................................................................",
        "      Objet de la mission :\xa0.........................................................................",
        "      Du :\xa0...........................    Au :\xa0...........................",
        "      Moyen de transport :\xa0.........................................................................",
    ])
    set_text(p[11],
        "      L\u2019int\u00e9ress\u00e9(e) est tenu(e) de regagner son "
        "poste d\u00e8s l\u2019accomplissement de sa mission.")

    doc.save(os.path.join(TEMPLATES_DIR, 'ordre_mission.docx'))
    print("  Created: ordre_mission.docx")


def create_decision_conge():
    """Décision de Congé — leave approval."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "D\u00c9CISION DE CONG\u00c9")
    set_text(p[2],
        "        Le Proviseur Du Lyc\u00e9e Mohamed V \u00e0 Guelmim, "
        "vu la demande de cong\u00e9 pr\u00e9sent\u00e9e par "
        "l\u2019int\u00e9ress\u00e9(e) et vu les n\u00e9cessit\u00e9s de "
        "service, D\u00c9CIDE\xa0:")
    set_multiline(p[10], [
        "      B\u00e9n\u00e9ficie d\u2019un cong\u00e9 de :\xa0"
        "........................ jours.",
        "      Nature du cong\u00e9 :\xa0...............................................................................",
        "      Du :\xa0...........................    Au :\xa0...........................",
        "      Adresse pendant le cong\u00e9 :\xa0.................................................................",
    ])
    set_text(p[11],
        "      L\u2019int\u00e9ress\u00e9(e) est tenu(e) de reprendre ses "
        "fonctions \u00e0 l\u2019expiration du cong\u00e9.")

    doc.save(os.path.join(TEMPLATES_DIR, 'decision_conge.docx'))
    print("  Created: decision_conge.docx")


def create_note_service():
    """Note de Service — internal administrative note (no person fields)."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "NOTE DE SERVICE")
    set_text(p[2], "N\u00b0 :\xa0...................../{{DATE}}")
    set_text(p[3], "Objet :\xa0...............................................................................................")
    set_text(p[4], "")
    set_text(p[5],
        "        Le Proviseur Du Lyc\u00e9e Qualifiant Mohamed V "
        "\u00e0 Guelmim porte \u00e0 la connaissance de l\u2019ensemble "
        "du personnel enseignant et administratif que\xa0:")
    set_text(p[6], "")
    set_text(p[7], "      .................................................................................................................")
    set_text(p[8], "      .................................................................................................................")
    set_text(p[9], "      .................................................................................................................")
    set_text(p[10], "      ................................................................................................................")
    set_text(p[11],
        "      Tout le personnel est pri\u00e9 de se conformer aux "
        "dispositions de la pr\u00e9sente note.")

    doc.save(os.path.join(TEMPLATES_DIR, 'note_service.docx'))
    print("  Created: note_service.docx")


def create_pv_reunion():
    """Procès-Verbal de Réunion — meeting minutes (no person fields)."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "PROC\u00c8S-VERBAL DE R\u00c9UNION")
    set_text(p[2], "Date de la r\u00e9union :\xa0{{DATE}}")
    set_text(p[3], "Lieu :\xa0Lyc\u00e9e Qualifiant Mohamed V Guelmim")
    set_text(p[4], "Heure :\xa0de ................  \u00e0 ................")
    set_text(p[5], "")
    set_text(p[6], "Objet de la r\u00e9union :\xa0.....................................................................")
    set_text(p[7], "Pr\u00e9sents :\xa0........................................................................................")
    set_text(p[8], "Absents :\xa0.........................................................................................")
    set_multiline(p[9], [
        "Ordre du jour :",
        "      1. ...............................................................................................",
        "      2. ...............................................................................................",
        "      3. ...............................................................................................",
    ])
    set_multiline(p[10], [
        "D\u00e9cisions prises :",
        "      .................................................................................................................",
        "      .................................................................................................................",
    ])
    set_text(p[11], "")

    doc.save(os.path.join(TEMPLATES_DIR, 'pv_reunion.docx'))
    print("  Created: pv_reunion.docx")


def create_attestation_depart():
    """Attestation de Départ — departure/transfer certificate."""
    doc = docx.Document(TEMPLATE_SOURCE)
    p = doc.paragraphs

    set_text(p[0], "ATTESTATION DE D\u00c9PART")
    set_multiline(p[10], [
        "      A quitt\u00e9 ses fonctions au sein de "
        "l\u2019\u00e9tablissement \u00e0 compter du :\xa0"
        "..............................",
        "      Motif du d\u00e9part :\xa0...............................................................................",
        "      Destination :\xa0.................................................................................",
    ])

    doc.save(os.path.join(TEMPLATES_DIR, 'attestation_depart.docx'))
    print("  Created: attestation_depart.docx")


# ═══════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════

if __name__ == "__main__":
    print("=" * 55)
    print("  Taalim HR Suite - Template Generator (v3)")
    print("  Strategy: Clone + modify text in-place only")
    print("=" * 55)
    print()

    if not os.path.exists(TEMPLATE_SOURCE):
        print(f"  ERROR: Source template not found!")
        print(f"  Expected: {TEMPLATE_SOURCE}")
        exit(1)

    templates = [
        ("Attestation de Salaire",              create_attestation_salaire),
        ("Attestation de Presence",             create_attestation_presence),
        ("Autorisation Quitter Territoire",     create_autorisation_quitter_territoire),
        ("Ordre de Mission",                    create_ordre_mission),
        ("Decision de Conge",                   create_decision_conge),
        ("Note de Service",                     create_note_service),
        ("Proces-Verbal de Reunion",            create_pv_reunion),
        ("Attestation de Depart",               create_attestation_depart),
    ]

    for name, func in templates:
        print(f"  >> {name}")
        func()

    print()
    print(f"  Done! {len(templates)} templates generated in templates/")
    print("  All templates preserve the original design, logos, and fit on 1 page.")
    print()
