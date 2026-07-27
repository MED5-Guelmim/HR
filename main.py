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

                        if item.filename == 'word/document.xml':
                            # Parse and clean the main document XML
                            tree = etree.fromstring(data)

                            # ── Step 1: Strip metadata elements ──────────────────
                            # Remove proofErr (spelling/grammar error markers)
                            for proof in tree.iter(qn('proofErr')):
                                parent = tree.getparent()
                                if parent is not None:
                                    parent.remove(proof)

                            # Remove rsid tracking markers (revision IDs)
                            for elem in tree.iter():
                                for attr in list(elem.attrib):
                                    if attr.endswith('}rsidP') or attr.endswith('}rsidR') or attr.endswith('}rsidRPr'):
                                        del elem.attrib[attr]

                            # Remove rsidR, rsidRPr, rsidP from rPr and pPr children
                            for tag in ('rPr', 'pPr'):
                                for parent in tree.iter(qn(tag)):
                                    for attr in list(parent.attrib):
                                        if 'rsid' in attr.lower():
                                            del parent.attrib[attr]

                            # ── Step 2: Merge adjacent runs with identical formatting ──
                            body = tree.find(qn('body'))
                            if body is not None:
                                for para in body.iter(qn('p')):
                                    self._merge_paragraph_runs(para, qn)

                            # ── Step 3: Normalize whitespace in text runs ──────────
                            for t in tree.iter(qn('t')):
                                if t.text:
                                    # Collapse multiple spaces, preserve single spaces
                                    t.text = ' '.join(t.text.split())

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

    def _merge_paragraph_runs(self, para, qn):
        """
        Merge consecutive <w:r> elements within a paragraph that have
        identical formatting (same rPr). Text content is concatenated.
        """
        children = list(para)
        i = 0
        while i < len(children):
            child = children[i]
            if child.tag != qn('r'):
                i += 1
                continue

            # Look ahead for adjacent runs with same formatting
            j = i + 1
            while j < len(children):
                next_child = children[j]
                if next_child.tag != qn('r'):
                    break

                # Compare rPr (formatting) of both runs
                rPr_i = child.find(qn('rPr'))
                rPr_j = next_child.find(qn('rPr'))

                # If both have no rPr, or both have identical rPr, merge them
                if self._rpr_equal(rPr_i, rPr_j, qn):
                    # Get text from both runs
                    t_i = child.find(qn('t'))
                    t_j = next_child.find(qn('t'))

                    if t_i is not None and t_j is not None:
                        # Preserve space attribute handling
                        space_i = t_i.get(f'{{{qn("")}}}space') if t_i is not None else None
                        space_j = t_j.get(f'{{{qn("")}}}space') if t_j is not None else None

                        # Append text
                        if t_i.text is None:
                            t_i.text = ''
                        if t_j.text is not None:
                            t_i.text += t_j.text

                    # Remove the next run
                    para.remove(next_child)
                    children.pop(j)
                else:
                    j += 1

            i += 1

    def _rpr_equal(self, rPr_a, rPr_b, qn):
        """Check if two rPr elements have identical formatting."""
        if rPr_a is None and rPr_b is None:
            return True
        if rPr_a is None or rPr_b is None:
            return False

        # Compare all child elements of rPr (formatting properties)
        def get_rpr_key(elem):
            if elem is None:
                return None
            children = []
            for child in elem:
                tag = child.tag.split('}')[1] if '}' in child.tag else child.tag
                # Include attribute values for precise comparison
                attrs = dict(child.attrib)
                children.append((tag, attrs))
            return tuple(sorted(children, key=lambda x: x[0]))

        return get_rpr_key(rPr_a) == get_rpr_key(rPr_b)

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

                        if item.filename == 'word/document.xml':
                            tree = etree.fromstring(data)

                            # Strip proofErr
                            for proof in tree.iter(qn('proofErr')):
                                parent = tree.getparent()
                                if parent is not None:
                                    parent.remove(proof)

                            # Strip rsid attributes
                            for elem in tree.iter():
                                for attr in list(elem.attrib):
                                    if 'rsid' in attr.lower():
                                        del elem.attrib[attr]

                            # Merge runs
                            body = tree.find(qn('body'))
                            if body is not None:
                                for para in body.iter(qn('p')):
                                    self._merge_paragraph_runs(para, qn)

                            # Normalize whitespace
                            for t in tree.iter(qn('t')):
                                if t.text:
                                    t.text = ' '.join(t.text.split())

                            data = etree.tostring(tree, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

                        zout.writestr(item, data)

            # Step 2: Apply replacements
            with zipfile.ZipFile(tmp_clean, 'r') as zin:
                with zipfile.ZipFile(tmp_result, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)

                        if item.filename == 'word/document.xml':
                            tree = etree.fromstring(data)

                            for rep in replacements:
                                original = rep.get('original', '')
                                placeholder = rep.get('placeholder', '')
                                if not original or not placeholder:
                                    continue

                                # Normalize for matching
                                norm_orig = ' '.join(original.split())

                                # Find and replace in text runs
                                for t in tree.iter(qn('t')):
                                    if t.text and norm_orig in t.text:
                                        # Split the run at the match and insert placeholder
                                        idx = t.text.index(norm_orig)
                                        before = t.text[:idx]
                                        after = t.text[idx + len(norm_orig):]

                                        # Get parent run and its formatting
                                        r = t.getparent()
                                        p = r.getparent()
                                        rPr = r.find(qn('rPr'))

                                        # Create replacement run with placeholder
                                        new_r = etree.SubElement(p, qn('r'))
                                        if rPr is not None:
                                            new_r.append(etree.fromstring(etree.tostring(rPr)))

                                        new_t = etree.SubElement(new_r, qn('t'))
                                        new_t.text = placeholder
                                        new_t.set(f'{{{NS}}}space', 'preserve')

                                        # If there's text after, create another run
                                        if after:
                                            after_r = etree.SubElement(p, qn('r'))
                                            if rPr is not None:
                                                after_r.append(etree.fromstring(etree.tostring(rPr)))
                                            after_t = etree.SubElement(after_r, qn('t'))
                                            after_t.text = after
                                            after_t.set(f'{{{NS}}}space', 'preserve')

                                        # Clear original text
                                        t.text = before if before else None

                            data = etree.tostring(tree, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

                        zout.writestr(item, data)

            # Step 3: Save to template directory
            safe_name = os.path.basename(name)
            if not safe_name.endswith('.docx'):
                safe_name += '.docx'
            save_path = os.path.join(TMPL_DIR, safe_name)

            shutil.copy2(tmp_result, save_path)

            return {'ok': True, 'name': safe_name, 'path': save_path}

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
# ══════════════════════════════════════════════════════════════════════════════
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
