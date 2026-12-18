"""
Flask Web Application - Markdown to Word Converter
Single integrated tool with beautiful UI and Python backend
"""

from flask import Flask, render_template, request, send_file, jsonify
import os
import re
import sys
import tempfile
import logging
from io import BytesIO
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from docx import Document
from docxcompose.composer import Composer
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Add parent directory to path to import converter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# Import converter
try:
    from converter import MarkdownConverter
except ImportError as e:
    print(f"Warning: Could not import converter.py: {e}")
    MarkdownConverter = None

# Setup
app = Flask(__name__, template_folder='templates', static_folder='static')
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max
app.config['TEMPLATES_AUTO_RELOAD'] = True
app.config['SEND_FILE_MAX_AGE_DEFAULT'] = 0
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Routes
@app.route('/')
def index():
    """Serve the main landing page"""
    return render_template('index.html')

@app.route('/converter')
def converter_page():
    """Serve the Word Converter standalone page"""
    return render_template('converter.html')

@app.route('/feature-merger')
def feature_merger_page():
    """Serve the Feature Page Merger standalone page"""
    return render_template('feature_merger.html')

@app.route('/report-generator')
def report_generator_page():
    """Serve the Report Generator standalone page"""
    return render_template('report_generator.html')

# ---- Xlab Bot download ----
# The installer lives in a GitHub release. The page links to /xlab-bot/download on
# this site, which redirects to the newest installer, so the GitHub address is not
# shown on hover or in the page source.
_XLAB_RELEASES_API = 'https://api.github.com/repos/M-Ahsan786/xlab-bot-releases/releases/latest'
_XLAB_RELEASES_PAGE = 'https://github.com/M-Ahsan786/xlab-bot-releases/releases/latest'
_xlab_cache = {'checked': 0.0, 'info': None}


def _xlab_latest():
    """Newest installer as {'version', 'name', 'size_mb', 'date', 'url'}, or None.
    Asked of GitHub at most every 10 minutes (every minute while it fails)."""
    import time
    now = time.time()
    wait = 600 if _xlab_cache['info'] else 60
    if now - _xlab_cache['checked'] < wait:
        return _xlab_cache['info']
    _xlab_cache['checked'] = now
    try:
        import requests
        resp = requests.get(_XLAB_RELEASES_API, timeout=8,
                            headers={'Accept': 'application/vnd.github+json', 'User-Agent': 'XtremeLabs-Tools'})
        resp.raise_for_status()
        rel = resp.json()
        exe = next((a for a in rel.get('assets', [])
                    if re.match(r'^XlabBot-Setup-.*\.exe$', a.get('name', ''), re.IGNORECASE)), None)
        if exe:
            _xlab_cache['info'] = {
                'version': (rel.get('tag_name') or '').lstrip('v'),
                'name': exe['name'],
                'size_mb': f"{exe.get('size', 0) / (1024 * 1024):.1f}",
                'date': (rel.get('published_at') or '')[:10],
                'url': exe['browser_download_url'],
            }
    except Exception as e:
        logger.warning(f"Xlab Bot release lookup failed: {e}")
    return _xlab_cache['info']


@app.route('/xlab-bot')
def xlab_bot_page():
    """Serve the Xlab Bot download page (installer is hosted on GitHub Releases)"""
    return render_template('xlab_bot.html', release=_xlab_latest())


@app.route('/xlab-bot/download')
def xlab_bot_download():
    """Send the visitor to the newest Xlab Bot installer."""
    from flask import redirect
    info = _xlab_latest()
    return redirect(info['url'] if info else _XLAB_RELEASES_PAGE, code=302)

@app.route('/api/convert', methods=['POST'])
def convert():
    """Convert markdown to Word document"""
    try:
        # Get form data
        markdown_content = request.form.get('markdown', '')
        include_images = request.form.get('includeImages', 'true').lower() == 'true'
        add_watermark = request.form.get('addWatermark', 'true').lower() == 'true'
        add_page_border = request.form.get('addPageBorder', 'true').lower() == 'true'
        add_page_numbers = request.form.get('addPageNumbers', 'true').lower() == 'true'
        add_logo = request.form.get('addLogo', 'false').lower() == 'true'
        add_helix = request.form.get('addHelix', 'false').lower() == 'true'
        helix_course = request.form.get('helixCourse', '').strip()
        filename = request.form.get('filename', 'document.md')

        if not markdown_content.strip():
            return jsonify({'error': 'Markdown content is empty'}), 400

        if MarkdownConverter is None:
            return jsonify({'error': 'Converter module not found'}), 500

        logger.info(f"Converting: {filename} (images: {include_images}, watermark: {add_watermark}, borders: {add_page_border}, page_nums: {add_page_numbers}, logo: {add_logo}, helix: {add_helix})")

        # Create temporary markdown file
        with tempfile.NamedTemporaryFile(mode='w', suffix='.md', delete=False, encoding='utf-8') as temp_md:
            temp_md.write(markdown_content)
            temp_md_path = temp_md.name

        # Create output path
        output_name = filename.replace('.md', '').replace('.markdown', '').replace('.txt', '') + '.docx'
        temp_output_path = tempfile.mktemp(suffix='.docx')

        try:
            # Convert using converter
            converter = MarkdownConverter(
                temp_md_path,
                temp_output_path,
                include_images=include_images,
                add_page_numbers=add_page_numbers,
                add_page_border=add_page_border,
                add_watermark=add_watermark,
                add_logo=add_logo,
                add_helix=add_helix,
                helix_title=filename,
                helix_course=helix_course
            )
            success = converter.convert()

            if not success:
                return jsonify({'error': 'Conversion failed'}), 500

            # Read the generated file
            with open(temp_output_path, 'rb') as f:
                file_data = f.read()

            # Clean up
            os.unlink(temp_md_path)
            os.unlink(temp_output_path)

            logger.info(f"✓ Conversion successful: {output_name} ({len(file_data)} bytes)")

            # Return file
            return send_file(
                BytesIO(file_data),
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                as_attachment=True,
                download_name=output_name
            )

        except Exception as e:
            if os.path.exists(temp_md_path):
                os.unlink(temp_md_path)
            if os.path.exists(temp_output_path):
                os.unlink(temp_output_path)
            logger.error(f"Conversion error: {str(e)}")
            return jsonify({'error': f'Conversion error: {str(e)}'}), 500

    except Exception as e:
        logger.error(f"Request error: {str(e)}")
        return jsonify({'error': f'Request error: {str(e)}'}), 400

@app.route('/api/preview', methods=['POST'])
def preview():
    """Generate HTML preview that matches final conversion output"""
    try:
        markdown_content = request.form.get('markdown', '')
        include_images = request.form.get('includeImages', 'true').lower() == 'true'

        if not markdown_content.strip():
            return jsonify({'error': 'Markdown content is empty'}), 400

        if MarkdownConverter is None:
            return jsonify({'error': 'Converter module not found'}), 500

        # Create a temporary markdown file for the converter
        with tempfile.NamedTemporaryFile(mode='w', suffix='.md', delete=False, encoding='utf-8') as temp_md:
            temp_md.write(markdown_content)
            temp_md_path = temp_md.name

        try:
            # Use converter to generate HTML preview
            converter = MarkdownConverter(temp_md_path, '', include_images=include_images)
            html_preview = converter.to_html()

            os.unlink(temp_md_path)

            logger.info("✓ Preview generated successfully")

            return jsonify({
                'html': html_preview,
                'status': 'success'
            })

        except Exception as e:
            import traceback
            if os.path.exists(temp_md_path):
                os.unlink(temp_md_path)
            error_trace = traceback.format_exc()
            logger.error(f"Preview error: {str(e)}\n{error_trace}")
            return jsonify({'error': f'Preview error: {str(e)}'}), 500

    except Exception as e:
        import traceback
        error_trace = traceback.format_exc()
        logger.error(f"Preview request error: {str(e)}\n{error_trace}")
        return jsonify({'error': f'Preview error: {str(e)}'}), 400

@app.route('/api/health', methods=['GET'])
def health():
    """Health check endpoint"""
    return jsonify({'status': 'ok', 'service': 'Markdown to Word Converter'})

@app.route('/api/merge_feature', methods=['POST'])
def merge_feature():
    """Merge a single 'feature' DOCX into multiple target DOCX files.
    Request should include:
      - featureFile: single .docx file
      - targetFiles: multiple .docx files (one or more)
      - reassignPageNumbers: 'true'/'false' (optional)
    Returns a zip file containing updated documents with '_updated' appended to filenames.
    """
    try:
        if 'featureFile' not in request.files:
            return jsonify({'error': 'featureFile missing'}), 400

        feature_file = request.files['featureFile']
        target_files = request.files.getlist('targetFiles')
        reassign = request.form.get('reassignPageNumbers', 'false').lower() == 'true'

        if not target_files:
            return jsonify({'error': 'No target files uploaded'}), 400

        # Save feature to temp file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as f_feat:
            feature_path = f_feat.name
            feature_file.save(feature_path)

        # Prepare in-memory zip
        mem_zip = BytesIO()
        z = zipfile.ZipFile(mem_zip, mode='w', compression=zipfile.ZIP_DEFLATED)

        temp_paths_to_clean = [feature_path]

        for uploaded in target_files:
            original_name = uploaded.filename or 'document.docx'
            # save uploaded target
            with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as f_t:
                target_path = f_t.name
                uploaded.save(target_path)
            temp_paths_to_clean.append(target_path)
            try:
                from docx.enum.section import WD_SECTION

                # Load target as the base matrix (so its formatting stays 100% native)
                target_as_base = Document(target_path)
                
                # Load feature and add a section break to isolate it
                feature = Document(feature_path)
                feature.add_section(WD_SECTION.NEW_PAGE)
                
                # Insert the feature page at top of the target document
                composer = Composer(target_as_base)
                # Setting remove_property_fields=False preserves drawing shapes 
                composer.insert(0, feature, remove_property_fields=False)
                merged_doc = composer.doc
                
                # Forcefully strip page borders from the feature page (Section 0)
                # so it doesn't inherit the main target document's borders
                if len(merged_doc.sections) > 0:
                    sectPr = merged_doc.sections[0]._sectPr
                    pgBorders = sectPr.find(qn('w:pgBorders'))
                    if pgBorders is not None:
                        sectPr.remove(pgBorders)

                # Optionally reassign page numbers (centered footer)
                if reassign:
                    for section in merged_doc.sections:
                        footer = section.footer
                        # ensure a footer paragraph exists
                        if footer.paragraphs:
                            footer_para = footer.paragraphs[0]
                        else:
                            footer_para = footer.add_paragraph()
                        footer_para.text = ''
                        footer_para.alignment = 1  # CENTER

                        run = footer_para.add_run()
                        fldChar1 = OxmlElement('w:fldChar')
                        fldChar1.set(qn('w:fldCharType'), 'begin')
                        instrText = OxmlElement('w:instrText')
                        instrText.set(qn('xml:space'), 'preserve')
                        instrText.text = 'PAGE'
                        fldChar2 = OxmlElement('w:fldChar')
                        fldChar2.set(qn('w:fldCharType'), 'end')
                        run._r.append(fldChar1)
                        run._r.append(instrText)
                        run._r.append(fldChar2)

                # Save merged doc to temp file
                merged_path = tempfile.mktemp(suffix='.docx')
                merged_doc.save(merged_path)
                temp_paths_to_clean.append(merged_path)

                # Prepare archive name (append _updated before extension)
                name_root, _ = os.path.splitext(original_name)
                arcname = f"{name_root}_updated.docx"
                z.write(merged_path, arcname=arcname)

            except Exception as e:
                import traceback
                error_msg = f"Failed to merge {original_name}:\n{str(e)}\n{traceback.format_exc()}"
                logger.error(error_msg)
                
                # Write error to a text file in the zip so user sees why it failed
                name_root, _ = os.path.splitext(original_name)
                z.writestr(f"ERROR_{name_root}.txt", error_msg)
                continue

        # If zip is completely empty (no merged files and no error files), add a generic error
        if not z.filelist:
            z.writestr("ERROR.txt", "No files could be merged. Please check your uploaded documents.")

        z.close()
        mem_zip.seek(0)

        # cleanup temp files
        for p in temp_paths_to_clean:
            try:
                if os.path.exists(p):
                    os.unlink(p)
            except Exception:
                pass

        return send_file(
            BytesIO(mem_zip.getvalue()),
            mimetype='application/zip',
            as_attachment=True,
            download_name='merged_files.zip'
        )

    except Exception as e:
        logger.error(f"Merge feature error: {e}")
        return jsonify({'error': f'Merge failed: {str(e)}'}), 500

def _stem_key(filename):
    """File name -> matching key, so 'Lab 8.2.2.md' pairs with 'Lab 8.2.2_updated.docx'."""
    root = os.path.splitext(os.path.basename(filename or ''))[0]
    root = re.sub(r'[_\s]+updated$', '', root, flags=re.I)
    return re.sub(r'[\s_\-]+', ' ', root).strip().lower()


@app.route('/api/helix_feature', methods=['POST'])
def helix_feature():
    """Add a Helix by XtremeLabs lab feature page in front of Word lab documents.
    Request:
      - targetFiles: one or more .docx lab documents (required)
      - mdFiles: the labs' .md files (optional; matched to a .docx by file name).
                 Without a matching .md, the details are read from the .docx itself.
      - courseName: optional course name; detected from the lab when empty
    Returns a zip with '<name>_updated.docx' for each document.
    """
    try:
        from helix_brand import (insert_helix_cover, lab_info_from_docx, lab_info_from_markdown, has_helix_cover,
                                 apply_helix_header_footer)

        target_files = request.files.getlist('targetFiles')
        if not target_files:
            return jsonify({'error': 'No Word documents uploaded'}), 400
        course = request.form.get('courseName', '').strip()

        md_by_key = {}
        for md in request.files.getlist('mdFiles'):
            try:
                md_by_key[_stem_key(md.filename)] = (md.filename, md.read().decode('utf-8-sig', errors='replace'))
            except Exception as e:
                logger.warning(f"Could not read {md.filename}: {e}")

        mem_zip = BytesIO()
        with zipfile.ZipFile(mem_zip, mode='w', compression=zipfile.ZIP_DEFLATED) as z:
            # pass 1: read every lab
            items = []
            for uploaded in target_files:
                original_name = uploaded.filename or 'document.docx'
                name_root, _ = os.path.splitext(os.path.basename(original_name))
                name_root = re.sub(r'_updated$', '', name_root, flags=re.I)  # no "_updated_updated"
                try:
                    doc = Document(BytesIO(uploaded.read()))
                    if has_helix_cover(doc):
                        z.writestr(f"NOTE_{name_root}.txt", "This document already has a Helix feature page; it was left unchanged.")
                        out = BytesIO()
                        doc.save(out)
                        z.writestr(f"{name_root}_updated.docx", out.getvalue())
                        continue
                    match = md_by_key.get(_stem_key(original_name))
                    if match:
                        info = lab_info_from_markdown(match[1], match[0], course)
                    else:
                        info = lab_info_from_docx(doc, original_name, course)
                    items.append((original_name, name_root, doc, info))
                except Exception as e:
                    import traceback
                    error_msg = f"Failed to read {original_name}:\n{e}\n{traceback.format_exc()}"
                    logger.error(error_msg)
                    z.writestr(f"ERROR_{name_root}.txt", error_msg)

            # labs of one course often name it in only one file: if the batch
            # names exactly one course, use it for the labs that do not
            if not course:
                found = {info['course'] for *_, info in items if info['course']}
                if len(found) == 1:
                    batch_course = found.pop()
                    for *_, info in items:
                        info['course'] = info['course'] or batch_course

            # pass 2: add the Helix page
            for original_name, name_root, doc, info in items:
                try:
                    logger.info(f"Helix page for {original_name}: {info}")
                    apply_helix_header_footer(doc, info)      # header/footer on the lab pages
                    merged = insert_helix_cover(doc, info)
                    out = BytesIO()
                    merged.save(out)
                    z.writestr(f"{name_root}_updated.docx", out.getvalue())
                except Exception as e:
                    import traceback
                    error_msg = f"Failed to add Helix page to {original_name}:\n{e}\n{traceback.format_exc()}"
                    logger.error(error_msg)
                    z.writestr(f"ERROR_{name_root}.txt", error_msg)

        mem_zip.seek(0)
        return send_file(mem_zip, mimetype='application/zip', as_attachment=True,
                         download_name='helix_feature_pages.zip')
    except Exception as e:
        logger.error(f"Helix feature error: {e}")
        return jsonify({'error': f'Helix feature page failed: {str(e)}'}), 500


def _convert_single_file(markdown_content, filename, include_images):
    """Helper function to convert a single file"""
    output_name = filename.replace('.md', '').replace('.markdown', '').replace('.txt', '') + '.docx'
    temp_output_path = tempfile.mktemp(suffix='.docx')

    with tempfile.NamedTemporaryFile(mode='w', suffix='.md', delete=False, encoding='utf-8') as temp_md:
        temp_md.write(markdown_content)
        temp_md_path = temp_md.name

    try:
        converter = MarkdownConverter(temp_md_path, temp_output_path, include_images=include_images)
        success = converter.convert()

        if not success:
            raise Exception("Conversion failed")

        with open(temp_output_path, 'rb') as f:
            file_data = f.read()

        return (output_name, file_data, None)
    except Exception as e:
        logger.error(f"Failed to convert {filename}: {str(e)}")
        return (output_name, None, str(e))
    finally:
        if os.path.exists(temp_md_path):
            os.unlink(temp_md_path)
        if os.path.exists(temp_output_path):
            os.unlink(temp_output_path)

@app.route('/api/batch-convert', methods=['POST'])
def batch_convert():
    """Convert multiple markdown files concurrently"""
    try:
        files_data = request.form.getlist('files')
        filenames = request.form.getlist('filenames')
        include_images = request.form.get('includeImages', 'true').lower() == 'true'

        if not files_data or len(files_data) == 0:
            return jsonify({'error': 'No files provided'}), 400

        if MarkdownConverter is None:
            return jsonify({'error': 'Converter module not found'}), 500

        logger.info(f"Batch converting {len(files_data)} files (include_images: {include_images})")

        # Process files concurrently
        results = []
        with ThreadPoolExecutor(max_workers=3) as executor:
            futures = []
            for content, filename in zip(files_data, filenames):
                future = executor.submit(_convert_single_file, content, filename, include_images)
                futures.append(future)

            for future in as_completed(futures):
                try:
                    output_name, file_data, error = future.result()
                    if error:
                        results.append({'name': output_name, 'error': error})
                    else:
                        results.append({'name': output_name, 'data': file_data})
                except Exception as e:
                    logger.error(f"Batch conversion error: {str(e)}")
                    results.append({'error': str(e)})

        # Create ZIP file with all converted documents
        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for result in results:
                if 'data' in result and result['data']:
                    zf.writestr(result['name'], result['data'])

        zip_buffer.seek(0)

        logger.info(f"✓ Batch conversion complete: {len(results)} files")

        return send_file(
            zip_buffer,
            mimetype='application/zip',
            as_attachment=True,
            download_name='converted_documents.zip'
        )

    except Exception as e:
        logger.error(f"Batch request error: {str(e)}")
        return jsonify({'error': f'Batch conversion error: {str(e)}'}), 500

@app.route('/api/generate_report', methods=['POST'])
def generate_report():
    """Generate comparison report from two Word documents"""
    try:
        if 'oldFile' not in request.files or 'newFile' not in request.files:
            return jsonify({'error': 'Both old and new files are required'}), 400

        old_file = request.files['oldFile']
        new_file = request.files['newFile']
        tester_name = request.form.get('testerName', '')

        if not old_file.filename or not new_file.filename:
            return jsonify({'error': 'Invalid files provided'}), 400

        from report_generator import ReportGenerator

        # Save uploaded files to temp
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as f_old:
            old_path = f_old.name
            old_file.save(old_path)
            
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as f_new:
            new_path = f_new.name
            new_file.save(new_path)

        output_path = tempfile.mktemp(suffix='.docx')

        try:
            generator = ReportGenerator(old_path, new_path, output_path, tester_name)
            success = generator.generate_report()

            if not success:
                return jsonify({'error': 'Report generation failed'}), 500

            with open(output_path, 'rb') as f:
                file_data = f.read()

            logger.info(f"✓ Report generated successfully ({len(file_data)} bytes)")

            return send_file(
                BytesIO(file_data),
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                as_attachment=True,
                download_name='Comparison_Report.docx'
            )
        finally:
            # Cleanup temp files
            for p in [old_path, new_path, output_path]:
                if os.path.exists(p):
                    try:
                        os.unlink(p)
                    except:
                        pass

    except Exception as e:
        logger.error(f"Report API error: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Report generation error: {str(e)}'}), 500

# Error handlers
@app.errorhandler(404)
def not_found(error):
    return jsonify({'error': 'Not found'}), 404

@app.errorhandler(500)
def server_error(error):
    return jsonify({'error': 'Server error'}), 500

if __name__ == '__main__':
    logger.info("=" * 60)
    logger.info("Starting Markdown to Word Converter Web Application")
    logger.info("=" * 60)
    logger.info("📂 Flask: Initialized successfully")
    logger.info("🎨 UI: Beautiful glass-morphism interface")
    logger.info("⚡ Backend: Python-based document conversion")
    logger.info("=" * 60)
    logger.info("🌐 Open your browser: http://localhost:5000")
    logger.info("=" * 60)

    try:
        # Use Werkzeug directly for more stable server
        from werkzeug.serving import run_simple
        run_simple('0.0.0.0', 5000, app, use_reloader=False, use_debugger=False, threaded=True)
    except KeyboardInterrupt:
        logger.info("Server stopped")
    except Exception as e:
        logger.error(f"Server error: {e}")
        import traceback
        traceback.print_exc()
