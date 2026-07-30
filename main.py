"""
Taalim HR Suite — Desktop Application Entry Point
Uses pywebview to wrap the web app in a native desktop window.
Templates are stored in %APPDATA%/TaalimHR/templates/ (hidden from user).
"""

import webview
import threading
import http.server
import socketserver
import os
import sys
import json
import base64
import socket
import shutil
import unicodedata

# ── OOXML namespaces ──────────────────────────────────────────────────────────
W_NS   = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
XML_SPACE = f'{{{XML_NS}}}space'


def wq(tag: str) -> str:
    """Qualify a tag name with the WordprocessingML namespace."""
    return f'{{{W_NS}}}{tag}'


def _is_content_part(filename: str) -> bool:
    """
    True for the DOCX parts that hold user-visible paragraph text.

    Headers and footers are included because official attestations put the
    school/ministry letterhead there, and placeholders assigned inside a header
    previously never got replaced.
    """
    if filename == 'word/document.xml':
        return True
    base = os.path.basename(filename)
    return (
        filename.startswith('word/')
        and filename.endswith('.xml')
        and (base.startswith('header') or base.startswith('footer'))
    )


# Invisible characters that must never take part in text matching.
# Word sprinkles bidi controls and tatweel through Arabic runs, and they are
# impossible for the user to reproduce when they select text in the preview.
_INVISIBLE_CPS = frozenset([
    0x200B,  # zero width space
    0x200C,  # zero width non-joiner
    0x200D,  # zero width joiner
    0x200E,  # left-to-right mark
    0x200F,  # right-to-left mark
    0x202A, 0x202B, 0x202C, 0x202D, 0x202E,  # bidi embedding/override
    0x2066, 0x2067, 0x2068, 0x2069,          # bidi isolates
    0x061C,  # arabic letter mark
    0xFEFF,  # BOM / zero width no-break space
    0x0640,  # tatweel (kashida) — purely decorative elongation
])


def normalize_for_match(text: str):
    """
    Build a match-friendly projection of `text` together with an index map back
    into the ORIGINAL string.

    Returns (normalized, index_map) where index_map[i] is the offset in `text`
    of the character that produced normalized[i]. The index map is what lets us
    slice the original XML text precisely even though we matched on a cleaned-up
    version of it.

    Normalization performed:
      * drop bidi control characters, joiners and tatweel
      * drop Arabic harakat / combining marks (Mn category)
      * collapse every run of whitespace to a single space
      * fold Arabic presentation forms to their canonical letters (NFKC)
      * casefold Latin so French matching is case-insensitive
    """
    out = []
    index_map = []
    prev_was_space = False

    for i, ch in enumerate(text):
        cp = ord(ch)

        if cp in _INVISIBLE_CPS:
            continue

        if ch.isspace() or cp == 0x00A0:
            if prev_was_space:
                continue
            out.append(' ')
            index_map.append(i)
            prev_was_space = True
            continue

        prev_was_space = False

        # Fold presentation forms (ﻻ, ﷲ, ligatures) to canonical letters.
        # Only accept 1:1 mappings so the index map stays exact.
        folded = unicodedata.normalize('NFKC', ch)
        if len(folded) == 1:
            ch = folded

        # Drop combining marks (harakat, shadda, sukun...)
        if unicodedata.category(ch) == 'Mn':
            continue

        lowered = ch.casefold()
        if len(lowered) == 1:
            ch = lowered

        out.append(ch)
        index_map.append(i)

    return ''.join(out), index_map


def normalize_query(text: str) -> str:
    """Normalize a search string with the same rules (no index map needed)."""
    normalized, _ = normalize_for_match(text)
    return normalized.strip()


# Selenium sync module (optional — gracefully degrades if selenium isn't installed)
try:
    import selenium_sync
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR     = os.path.dirname(os.path.abspath(__file__))
WEB_DIR      = os.path.join(BASE_DIR, 'web')
APP_DATA_DIR = os.path.join(os.environ.get('APPDATA', BASE_DIR), 'TaalimHR')
TMPL_DIR     = os.path.join(APP_DATA_DIR, 'templates')
DATA_FILE    = os.path.join(APP_DATA_DIR, 'app_data.json')

# Create hidden app directories on first run
os.makedirs(TMPL_DIR, exist_ok=True)


# ══════════════════════════════════════════════════════════════════════════════
#  Python API — exposed to JavaScript via window.pywebview.api.*
# ══════════════════════════════════════════════════════════════════════════════
class Api:
    """
    All methods here become callable from JavaScript as:
        window.pywebview.api.method_name(args)
    Returns must be JSON-serialisable.
    """

    # ── Template storage ──────────────────────────────────────────────────────

    def save_template(self, name: str, data_b64: str) -> dict:
        """Save a .docx template to the hidden app folder."""
        try:
            safe_name = os.path.basename(name)  # prevent path traversal
            if not safe_name.endswith('.docx'):
                safe_name += '.docx'
            path = os.path.join(TMPL_DIR, safe_name)
            raw  = base64.b64decode(data_b64)
            with open(path, 'wb') as f:
                f.write(raw)
            return {'ok': True, 'name': safe_name}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def load_template(self, name: str) -> dict:
        """Load a .docx template and return it as base64."""
        try:
            safe_name = os.path.basename(name)
            path = os.path.join(TMPL_DIR, safe_name)
            if not os.path.exists(path):
                return {'ok': False, 'error': f'Template not found: {safe_name}'}
            with open(path, 'rb') as f:
                data_b64 = base64.b64encode(f.read()).decode('utf-8')
            return {'ok': True, 'name': safe_name, 'data': data_b64}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def list_templates(self) -> dict:
        """Return a list of all saved template names."""
        try:
            names = [
                f for f in os.listdir(TMPL_DIR)
                if f.lower().endswith('.docx')
            ]
            names.sort()
            return {'ok': True, 'templates': names}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def get_template(self, name: str) -> dict:
        """Read a saved template and return it as base64."""
        try:
            safe_name = os.path.basename(name)
            path = os.path.join(TMPL_DIR, safe_name)
            if not os.path.exists(path):
                return {'ok': False, 'error': 'Template not found'}
            with open(path, 'rb') as f:
                data_b64 = base64.b64encode(f.read()).decode('utf-8')
            return {'ok': True, 'name': safe_name, 'b64': data_b64}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def delete_template(self, name: str) -> dict:
        """Delete a template from the hidden app folder."""
        try:
            safe_name = os.path.basename(name)
            path = os.path.join(TMPL_DIR, safe_name)
            if os.path.exists(path):
                os.remove(path)
            return {'ok': True}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def rename_template(self, old_name: str, new_name: str) -> dict:
        """Rename a template in the hidden app folder."""
        try:
            old = os.path.join(TMPL_DIR, os.path.basename(old_name))
            new_safe = os.path.basename(new_name)
            if not new_safe.endswith('.docx'):
                new_safe += '.docx'
            new = os.path.join(TMPL_DIR, new_safe)
            if not os.path.exists(old):
                return {'ok': False, 'error': 'Source not found'}
            os.rename(old, new)
            return {'ok': True, 'name': new_safe}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ── Generated document save dialog ────────────────────────────────────────

    def save_file(self, suggested_name: str, data_b64: str) -> dict:
        """
        Show a native Save As dialog and write the file to the chosen path.
        Returns {'ok': True, 'path': '...'} or {'ok': False, 'cancelled': True}.
        """
        try:
            # Default save location: user's Documents folder
            default_dir = os.path.join(os.path.expanduser('~'), 'Documents')
            os.makedirs(default_dir, exist_ok=True)

            if suggested_name.endswith('.zip'):
                file_types_list = ('ZIP Archive (*.zip)', 'All files (*.*)')
            elif suggested_name.endswith('.xlsx'):
                file_types_list = ('Excel Workbook (*.xlsx)', 'All files (*.*)')
            else:
                file_types_list = ('Word Document (*.docx)', 'All files (*.*)')
            result = window.create_file_dialog(
                webview.SAVE_DIALOG,
                directory=default_dir,
                save_filename=suggested_name,
                file_types=file_types_list
            )

            # pywebview may return a string or a tuple depending on version
            if not result:
                return {'ok': False, 'cancelled': True}
            save_path = result[0] if isinstance(result, (list, tuple)) else result

            raw = base64.b64decode(data_b64)
            with open(save_path, 'wb') as f:
                f.write(raw)
            return {'ok': True, 'path': save_path}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def choose_folder(self) -> dict:
        """Show a native folder picker dialog (for batch export output folder)."""
        try:
            result = window.create_file_dialog(webview.FOLDER_DIALOG)
            if not result:
                return {'ok': False, 'cancelled': True}
            folder = result[0] if isinstance(result, (list, tuple)) else result
            return {'ok': True, 'path': folder}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ── App data (personnel / settings) ───────────────────────────────────────

    def save_app_data(self, json_str: str) -> dict:
        """Persist app state (personnel, settings) to disk."""
        try:
            # Validate it's valid JSON
            json.loads(json_str)
            with open(DATA_FILE, 'w', encoding='utf-8') as f:
                f.write(json_str)
            return {'ok': True}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def load_app_data(self) -> dict:
        """Load previously saved app state."""
        try:
            if not os.path.exists(DATA_FILE):
                return {'ok': True, 'data': None}
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                return {'ok': True, 'data': f.read()}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ── PDF conversion ────────────────────────────────────────────────────────

    def docx_to_pdf(self, docx_b64: str) -> dict:
        """
        Convert a filled .docx (base64) to PDF using Word COM automation.
        Uses Microsoft Print to PDF virtual printer (no physical printer needed).
        Returns the PDF as base64 so JS can embed it directly in an <embed> tag.
        Works only on Windows with Microsoft Word installed.
        """
        import tempfile
        import shutil

        try:
            import win32com.client
            import pythoncom
        except ImportError:
            return {
                'ok': False,
                'error': (
                    'مكتبة pywin32 غير مثبتة.\n'
                    'شغّل الأمر التالي في موجه الأوامر:\n'
                    '    pip install pywin32'
                )
            }

        tmp_docx = None
        tmp_pdf  = None
        try:
            # Write the docx to a temp file
            raw_docx = base64.b64decode(docx_b64)
            with tempfile.NamedTemporaryFile(
                suffix='.docx', delete=False, dir=APP_DATA_DIR
            ) as f:
                f.write(raw_docx)
                tmp_docx = f.name

            # Output PDF path (same name, different extension)
            tmp_pdf = tmp_docx.replace('.docx', '.pdf')

            # Initialize COM for this thread
            pythoncom.CoInitialize()

            try:
                # Create Word application instance
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0  # wdAlertsNone = 0, suppress ALL dialogs
                word.ScreenUpdating = False  # Prevent screen refresh
                
                # Disable printer prompts by setting default printer to Microsoft Print to PDF
                try:
                    word.ActivePrinter = "Microsoft Print to PDF"
                except:
                    pass  # Ignore if printer not available

                # Open the document
                doc = word.Documents.Open(os.path.abspath(tmp_docx), ReadOnly=True)
                
                # Additional settings to prevent any UI
                doc.WebOptions.OptimizeForBrowser = True
                
                # Export as PDF using built-in method (no printer needed)
                doc.SaveAs(
                    os.path.abspath(tmp_pdf),
                    FileFormat=17  # wdFormatPDF = 17
                )

                doc.Close(False)
                word.Quit()

            finally:
                pythoncom.CoUninitialize()

            if not os.path.exists(tmp_pdf):
                return {'ok': False, 'error': 'فشل التحويل: لم يتم إنشاء ملف PDF'}

            with open(tmp_pdf, 'rb') as f:
                pdf_b64 = base64.b64encode(f.read()).decode('utf-8')

            return {'ok': True, 'pdf_b64': pdf_b64}

        except Exception as e:
            return {'ok': False, 'error': str(e)}

        finally:
            # Clean up temp files
            for path in (tmp_docx, tmp_pdf):
                if path and os.path.exists(path):
                    try:
                        os.remove(path)
                    except OSError:
                        pass

    # ── Template sanitization & secure save ─────────────────────────────────

    def sanitize_and_clean_docx(self, docx_b64: str) -> dict:
        """
        Clean a DOCX file by:
        1. Stripping metadata elements (proofErr, rsid tags)
        2. Merging consecutive runs with identical formatting
        3. Normalizing whitespace in text runs

        Returns cleaned DOCX as base64.
        """
        import tempfile
        import zipfile
        import shutil
        from lxml import etree

        NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

        def qn(tag):
            return f'{{{NS}}}{tag}'

        tmp_in = None
        tmp_out = None
        try:
            raw = base64.b64decode(docx_b64)

            # Write input to temp file
            with tempfile.NamedTemporaryFile(suffix='.docx', delete=False, dir=APP_DATA_DIR) as f:
                f.write(raw)
                tmp_in = f.name

            tmp_out = tmp_in + '.clean.docx'

            # Process the DOCX ZIP
            with zipfile.ZipFile(tmp_in, 'r') as zin:
                with zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)

                        if _is_content_part(item.filename):
                            # Clean the body plus every header/footer, so text in
                            # letterheads is normalized the same way.
                            tree = etree.fromstring(data)
                            self._clean_document_tree(tree)
                            data = etree.tostring(tree, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

                        zout.writestr(item, data)

            # Read cleaned DOCX and return as base64
            with open(tmp_out, 'rb') as f:
                cleaned_b64 = base64.b64encode(f.read()).decode('utf-8')

            return {'ok': True, 'cleaned_b64': cleaned_b64}

        except Exception as e:
            return {'ok': False, 'error': str(e)}

        finally:
            for path in (tmp_in, tmp_out):
                if path and os.path.exists(path):
                    try:
                        os.remove(path)
                    except OSError:
                        pass

    def _merge_paragraph_runs(self, para, qn=None):
        """
        Merge consecutive <w:r> elements within a paragraph that carry identical
        formatting, concatenating their text.

        This only reduces run count as an optimisation — correctness of
        replacement no longer depends on it, because _replace_in_paragraph()
        matches across run boundaries regardless.
        """
        i = 0
        while i < len(para) - 1:
            child = para[i]
            if child.tag != wq('r') or not self._is_plain_text_run(child):
                i += 1
                continue

            # Repeatedly absorb the following run while it is mergeable.
            while i + 1 < len(para):
                nxt = para[i + 1]
                if nxt.tag != wq('r') or not self._is_plain_text_run(nxt):
                    break
                if not self._rpr_equal(child.find(wq('rPr')), nxt.find(wq('rPr'))):
                    break

                t_i = child.find(wq('t'))
                t_j = nxt.find(wq('t'))
                if t_i is None or t_j is None:
                    break

                t_i.text = (t_i.text or '') + (t_j.text or '')
                # Concatenated text may now have meaningful leading/trailing
                # spaces, so preservation must be explicit.
                t_i.set(XML_SPACE, 'preserve')
                para.remove(nxt)

            i += 1

    def _is_plain_text_run(self, run) -> bool:
        """
        True if the run is a simple text run safe to merge: exactly one <w:t>
        and no fields, breaks, drawings, footnote refs or other payloads whose
        position matters.
        """
        seen_t = False
        for child in run:
            tag = child.tag
            if tag == wq('rPr'):
                continue
            if tag == wq('t'):
                if seen_t:
                    return False
                seen_t = True
                continue
            return False
        return seen_t

    def _rpr_equal(self, rPr_a, rPr_b) -> bool:
        """Check if two rPr elements describe identical formatting."""
        if rPr_a is None and rPr_b is None:
            return True
        if rPr_a is None or rPr_b is None:
            return False

        def key(elem):
            children = []
            for child in elem:
                tag = child.tag.split('}')[-1]
                children.append((tag, tuple(sorted(child.attrib.items()))))
            return tuple(sorted(children))

        return key(rPr_a) == key(rPr_b)

    # ── Document cleaning ─────────────────────────────────────────────────────

    def _clean_document_tree(self, tree) -> None:
        """
        Clean a parsed document/header/footer tree in place.

        1. Remove <w:proofErr> markers. These are the single biggest cause of run
           fragmentation in Arabic documents, because Word's spellchecker flags
           almost every Arabic word and wraps it in proofErr boundaries.
        2. Strip rsid revision-tracking attributes.
        3. Merge adjacent identically-formatted runs.

        Whitespace is deliberately NOT collapsed here. The previous
        implementation ran ' '.join(t.text.split()) on every <w:t>
        independently, which stripped the leading/trailing spaces that separate
        adjacent runs and glued neighbouring words together ("يشهد " + "السيد"
        became "يشهدالسيد"). Whitespace is now only normalized inside the
        transient matching projection, never in the saved document.
        """
        # 1. proofErr — note the parent is the proofErr's own parent, not the root.
        for proof in list(tree.iter(wq('proofErr'))):
            parent = proof.getparent()
            if parent is not None:
                parent.remove(proof)

        # Also drop soft-hyphen and optional-break hints that fragment runs.
        for tag in ('softHyphen', 'noBreakHyphen'):
            for el in list(tree.iter(wq(tag))):
                parent = el.getparent()
                if parent is not None and tag == 'softHyphen':
                    parent.remove(el)

        # 2. rsid attributes
        for elem in tree.iter():
            for attr in list(elem.attrib):
                if 'rsid' in attr.lower():
                    del elem.attrib[attr]

        # 3. merge runs in every paragraph
        for para in tree.iter(wq('p')):
            self._merge_paragraph_runs(para)

    # ── Cross-run text replacement ────────────────────────────────────────────

    def _collect_text_nodes(self, para):
        """
        Collect the paragraph's visible <w:t> nodes in document order, along
        with a flattened text buffer and the span each node occupies in it.

        Skips text that must not be treated as body content:
          * <w:instrText>  — field instruction codes
          * anything inside <w:del> — deleted tracked-change text
        Returns (full_text, spans) where spans is [(node, start, end), ...].
        """
        spans = []
        pieces = []
        cursor = 0

        for node in para.iter(wq('t')):
            # Reject nodes living inside deleted tracked changes.
            ancestor = node.getparent()
            skip = False
            while ancestor is not None and ancestor is not para:
                if ancestor.tag == wq('del'):
                    skip = True
                    break
                ancestor = ancestor.getparent()
            if skip:
                continue

            text = node.text or ''
            spans.append((node, cursor, cursor + len(text)))
            pieces.append(text)
            cursor += len(text)

        return ''.join(pieces), spans

    def _replace_in_paragraph(self, para, original: str, placeholder: str) -> int:
        """
        Replace every occurrence of `original` inside a paragraph with
        `placeholder`, matching ACROSS run boundaries.

        This is the heart of the fix. The old implementation tested
        `original in t.text` for each <w:t> in isolation, so any phrase that
        Word had split over several runs — which is the normal case for Arabic,
        and for every multi-word selection — was never found. The save then
        reported success while changing nothing.

        Strategy:
          1. Flatten the paragraph's text nodes into one buffer, remembering
             which node owns which character range.
          2. Match on a normalized projection of that buffer (bidi marks,
             tatweel, harakat and whitespace differences neutralised), then map
             the hit back to exact original offsets.
          3. Write the placeholder into the FIRST node the match touches and
             truncate/clear the rest. Keeping the placeholder in the first
             touched node means it inherits that run's formatting and stays at
             the correct position in the paragraph.

        Returns the number of replacements made.
        """
        needle = normalize_query(original)
        if not needle:
            return 0

        count = 0
        # Re-flatten after each replacement so offsets are always valid.
        # Bounded to avoid any chance of a pathological loop.
        for _ in range(200):
            full, spans = self._collect_text_nodes(para)
            if not full:
                return count

            norm, index_map = normalize_for_match(full)
            pos = norm.find(needle)
            if pos == -1:
                return count

            # Map the normalized hit back onto the original buffer.
            start = index_map[pos]
            end = index_map[pos + len(needle) - 1] + 1

            touched = [(n, s, e) for (n, s, e) in spans if s < end and e > start]
            if not touched:
                return count

            first_node, first_start, _first_end = touched[0]
            before = (first_node.text or '')[: start - first_start]

            last_node, last_start, _last_end = touched[-1]
            after = (last_node.text or '')[end - last_start:]

            if len(touched) == 1:
                first_node.text = before + placeholder + after
            else:
                first_node.text = before + placeholder
                for node, _s, _e in touched[1:-1]:
                    node.text = ''
                last_node.text = after

            for node, _s, _e in touched:
                node.set(XML_SPACE, 'preserve')

            count += 1

        return count

    def _apply_replacements(self, tree, replacements) -> dict:
        """
        Apply every replacement across all paragraphs of a tree.
        Returns {placeholder: hit_count}.
        """
        tallies = {}
        paragraphs = list(tree.iter(wq('p')))

        for rep in replacements:
            original = (rep.get('original') or '').strip()
            placeholder = (rep.get('placeholder') or '').strip()
            if not original or not placeholder:
                continue

            hits = 0
            for para in paragraphs:
                hits += self._replace_in_paragraph(para, original, placeholder)

            tallies[placeholder] = tallies.get(placeholder, 0) + hits

        return tallies

    def save_template_secure(self, name: str, docx_b64: str, replacements: list) -> dict:
        """
        Process template replacements on the backend for security and accuracy.
        1. Sanitize the DOCX (merge runs, strip metadata)
        2. Apply text replacements (handle run splitting)
        3. Save to template directory

        replacements: list of {original: str, placeholder: str}
        """
        import tempfile
        import zipfile
        from lxml import etree

        NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

        def qn(tag):
            return f'{{{NS}}}{tag}'

        tmp_docx = None
        tmp_clean = None
        tmp_result = None
        try:
            raw = base64.b64decode(docx_b64)

            # Write input to temp file
            with tempfile.NamedTemporaryFile(suffix='.docx', delete=False, dir=APP_DATA_DIR) as f:
                f.write(raw)
                tmp_docx = f.name

            tmp_clean = tmp_docx + '.clean.docx'
            tmp_result = tmp_docx + '.result.docx'

            # Step 1: Sanitize
            with zipfile.ZipFile(tmp_docx, 'r') as zin:
                with zipfile.ZipFile(tmp_clean, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)

                        if _is_content_part(item.filename):
                            tree = etree.fromstring(data)
                            self._clean_document_tree(tree)
                            data = etree.tostring(tree, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

                        zout.writestr(item, data)

            # Step 2: Apply replacements across body, headers and footers
            tallies = {}
            with zipfile.ZipFile(tmp_clean, 'r') as zin:
                with zipfile.ZipFile(tmp_result, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)

                        if _is_content_part(item.filename):
                            tree = etree.fromstring(data)
                            part_tallies = self._apply_replacements(tree, replacements)
                            for ph, n in part_tallies.items():
                                tallies[ph] = tallies.get(ph, 0) + n
                            data = etree.tostring(tree, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

                        zout.writestr(item, data)

            # Report which placeholders never matched so the UI can stop claiming
            # success when nothing was actually substituted.
            requested = [
                (r.get('placeholder') or '').strip()
                for r in replacements
                if (r.get('placeholder') or '').strip() and (r.get('original') or '').strip()
            ]
            unmatched = sorted({ph for ph in requested if tallies.get(ph, 0) == 0})

            # Step 3: Save to template directory
            safe_name = os.path.basename(name)
            if not safe_name.endswith('.docx'):
                safe_name += '.docx'
            save_path = os.path.join(TMPL_DIR, safe_name)

            shutil.copy2(tmp_result, save_path)

            return {
                'ok': True,
                'name': safe_name,
                'path': save_path,
                'applied': tallies,
                'unmatched': unmatched,
                'total_applied': sum(tallies.values()),
            }

        except Exception as e:
            return {'ok': False, 'error': str(e)}

        finally:
            for path in (tmp_docx, tmp_clean, tmp_result):
                if path and os.path.exists(path):
                    try:
                        os.remove(path)
                    except OSError:
                        pass

    # ── Selenium sync (automated data fetch) ─────────────────────────────────

    def get_credentials(self) -> dict:
        """
        Return saved sync credentials (username only — never the password).
        Returns {'ok': True, 'has_credentials': bool, 'username': str|None}.
        """
        if not SELENIUM_AVAILABLE:
            return {'ok': False, 'error': 'وحدة selenium غير مثبتة. نفّذ: pip install selenium'}
        try:
            creds = selenium_sync.get_credentials(APP_DATA_DIR)
            if creds:
                return {
                    'ok': True,
                    'has_credentials': True,
                    'username': creds.get('username', '')
                }
            return {'ok': True, 'has_credentials': False, 'username': None}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def save_credentials(self, username: str, password: str) -> dict:
        """
        Save sync credentials to disk (encrypted at rest by the OS file ACLs).
        Returns {'ok': True} or {'ok': False, 'error': '...'}.
        """
        if not SELENIUM_AVAILABLE:
            return {'ok': False, 'error': 'وحدة selenium غير مثبتة. نفّذ: pip install selenium'}
        try:
            if not username or not password:
                return {'ok': False, 'error': 'اسم المستخدم وكلمة المرور مطلوبان'}
            selenium_sync.save_credentials(APP_DATA_DIR, username, password)
            return {'ok': True}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def delete_credentials(self) -> dict:
        """Remove saved sync credentials."""
        if not SELENIUM_AVAILABLE:
            return {'ok': False, 'error': 'وحدة selenium غير مثبتة. نفّذ: pip install selenium'}
        try:
            selenium_sync.delete_credentials(APP_DATA_DIR)
            return {'ok': True}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def clear_all_data(self) -> dict:
        """
        Delete all application data files (app_data.json, sync_config.json, downloads).
        Used by the secret clear-data button in the UI.
        """
        try:
            import shutil
            deleted = []
            for fname in ['app_data.json', 'sync_config.json']:
                path = os.path.join(APP_DATA_DIR, fname)
                if os.path.exists(path):
                    os.remove(path)
                    deleted.append(fname)
            # Clear downloads folder
            downloads = os.path.join(APP_DATA_DIR, 'downloads')
            if os.path.exists(downloads):
                shutil.rmtree(downloads)
                deleted.append('downloads/')
            return {'ok': True, 'deleted': deleted}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def sync_data(self) -> dict:
        """
        Trigger automated data fetch via Selenium.
        Blocks until the sync completes (or fails) — JS calls this with `await`
        so the loading overlay keeps the UI responsive.

        Returns:
            {'ok': True, 'filepath': '...', 'filename': '...'} on success
            {'ok': False, 'error': '...', 'needs_credentials': bool}
        """
        if not SELENIUM_AVAILABLE:
            return {
                'ok': False,
                'error': 'وحدة selenium غير مثبتة. نفّذ: pip install selenium'
            }

        try:
            creds = selenium_sync.get_credentials(APP_DATA_DIR)
            if not creds:
                return {
                    'ok': False,
                    'needs_credentials': True,
                    'error': 'لم يتم حفظ بيانات الدخول. افتح نافذة الإعدادات أولاً.'
                }

            # Run the sync synchronously (blocks until done — JS awaits it)
            syncer = selenium_sync.TaalimSync(APP_DATA_DIR)
            result = syncer.run_sync(
                username=creds['username'],
                password=creds['password']
            )

            if result.ok:
                return {
                    'ok': True,
                    'filepath': result.filepath,
                    'filename': result.filename
                }
            return {'ok': False, 'error': result.error}

        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def process_downloaded_file(self, filepath: str) -> dict:
        """
        Read a downloaded XML file and return its content as text.
        JS then feeds this text into parseXML() + renderTable() + renderDashboard()
        (same pipeline as storageLoadDesktopData).

        Returns:
            {'ok': True, 'xml_text': '...', 'filename': '...'} on success
            {'ok': False, 'error': '...'} on failure
        """
        try:
            if not filepath or not os.path.exists(filepath):
                return {'ok': False, 'error': 'الملف غير موجود'}

            # Read as UTF-8 (XML files are typically UTF-8 encoded)
            with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
                xml_text = f.read()

            return {
                'ok': True,
                'xml_text': xml_text,
                'filename': os.path.basename(filepath)
            }
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ── Window controls ───────────────────────────────────────────────────────

    def minimize(self) -> None:
        window.minimize()

    def maximize(self) -> None:
        if window.maximized:
            window.restore()
        else:
            window.maximize()

    def close(self) -> None:
        window.destroy()

    def get_app_version(self) -> dict:
        return {'version': '1.0.0', 'platform': sys.platform}


# ══════════════════════════════════════════════════════════════════════════════
#  Local HTTP server — serves the web/ folder
# ═══════════════���══════════════════════════════════════════════════════════════
class SilentHandler(http.server.SimpleHTTPRequestHandler):
    """Serve files from web/ directory, suppress access logs."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=WEB_DIR, **kwargs)

    def log_message(self, format, *args):
        pass  # silence server logs


APP_PORT = 8090   # Fixed port — change here if 8090 is taken on your machine


def find_free_port(preferred: int = APP_PORT) -> int:
    """Use the preferred port if available, otherwise find the next free one."""
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(('127.0.0.1', port))
                return port
            except OSError:
                continue
    # Last resort: OS assigns a random free port
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(('', 0))
        return s.getsockname()[1]


def start_server(port: int) -> None:
    with socketserver.TCPServer(('127.0.0.1', port), SilentHandler) as httpd:
        httpd.serve_forever()


# ══════════════════════════════════════════════════════════════════════════════
#  Entry point
# ══════════════════════════════════════════════════════════════════════════════
if __name__ == '__main__':
    port = find_free_port()

    # Start HTTP server in background thread
    server_thread = threading.Thread(
        target=start_server, args=(port,), daemon=True
    )
    server_thread.start()

    api = Api()

    # Create the native window
    window = webview.create_window(
        title      = 'Taalim HR Suite',
        url        = f'http://127.0.0.1:{port}/',
        js_api     = api,
        width      = 1400,
        height     = 860,
        min_size   = (900, 600),
        resizable  = True,
        frameless  = False,   # set True for completely custom title bar
        easy_drag  = False,
    )

    # private_mode=True → fully isolated WebView2 instance.
    # This prevents conflicts with other pywebview apps that share
    # the same Edge/WebView2 user profile on the same machine.
    webview.start(debug=True, private_mode=True)
