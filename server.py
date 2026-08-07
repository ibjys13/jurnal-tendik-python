import http.server
import socketserver
import json
import io
import os
import re
import urllib.parse
import docx
import copy

PORT = int(os.environ.get("PORT", 8000))
WORKSPACE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_FILE = os.path.join(WORKSPACE_DIR, "Template kosong.docx")
OUTPUT_DIR = os.path.join(WORKSPACE_DIR, "output")

# Ensure output directory exists
os.makedirs(OUTPUT_DIR, exist_ok=True)

def format_run(run, text, font_name='Times New Roman', font_size_pt=12, bold=None, italic=None, underline=None):
    run.text = text
    run.font.name = font_name
    run.font.size = docx.shared.Pt(font_size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if underline is not None:
        run.underline = underline

def modify_existing_paragraph(p, replacements, pejabat_nama=None):
    orig_text = p.text
    text = orig_text
    for placeholder, val in replacements.items():
        if placeholder in text:
            text = text.replace(placeholder, val)
            
    is_title = "Jurnal Kerja" in text or "Universitas Mahasarswati" in text
    is_pejabat = ("Anak Agung Dwi Sinthayani,SH.,MH" in orig_text) or bool(pejabat_nama and pejabat_nama in text)
    
    is_bold = is_title or is_pejabat
    is_underline = is_pejabat
    
    p.text = "" # Clears runs
    if p.runs:
        run = p.runs[0]
    else:
        run = p.add_run()
    format_run(run, text, font_name='Times New Roman', font_size_pt=12, bold=is_bold, underline=is_underline)

def append_paragraph_from_template(src_p, dest_doc, replacements=None, pejabat_nama=None):
    new_p = dest_doc.add_paragraph()
    if src_p._p.pPr is not None:
        new_p._p.append(copy.deepcopy(src_p._p.pPr))
        
    orig_text = src_p.text
    text = orig_text
    if replacements:
        for placeholder, val in replacements.items():
            if placeholder in text:
                text = text.replace(placeholder, val)
                
    is_title = "Jurnal Kerja" in text or "Universitas Mahasarswati" in text
    is_pejabat = ("Anak Agung Dwi Sinthayani,SH.,MH" in orig_text) or bool(pejabat_nama and pejabat_nama in text)
    
    is_bold = is_title or is_pejabat
    is_underline = is_pejabat
    
    run = new_p.add_run()
    format_run(run, text, font_name='Times New Roman', font_size_pt=12, bold=is_bold, underline=is_underline)
    return new_p

def format_activity_list(activities):
    formatted = []
    for idx, act in enumerate(activities):
        act_text = act.strip()
        if not act_text:
            continue
        if not re.match(r'^\d+[\.\)]\s*', act_text):
            act_text = f"{idx + 1}. {act_text}"
        formatted.append(act_text)
    return formatted

def modify_existing_table(t, day_data):
    for cell in t.rows[0].cells:
        cell_text = cell.text.strip()
        while len(cell.paragraphs) > 0:
            p_el = cell.paragraphs[0]._p
            p_el.getparent().remove(p_el)
        p = cell.add_paragraph()
        run = p.add_run()
        format_run(run, cell_text, font_name='Times New Roman', font_size_pt=12, bold=True)
        p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        
    for c_idx, cell in enumerate(t.rows[1].cells):
        while len(cell.paragraphs) > 0:
            p_el = cell.paragraphs[0]._p
            p_el.getparent().remove(p_el)
            
        if c_idx == 0:
            p = cell.add_paragraph()
            run = p.add_run()
            format_run(run, "1", font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 1:
            date_str = f"{day_data['hari']}/ {day_data['tanggal']}"
            p = cell.add_paragraph()
            run = p.add_run()
            format_run(run, date_str, font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 2:
            p = cell.add_paragraph()
            run = p.add_run()
            format_run(run, day_data['jam'], font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 3:
            activities = format_activity_list(day_data.get('kegiatan', []))
            if not activities:
                p = cell.add_paragraph()
                run = p.add_run()
                format_run(run, "-", font_name='Times New Roman', font_size_pt=12)
            else:
                for act in activities:
                    p = cell.add_paragraph()
                    run = p.add_run()
                    format_run(run, act, font_name='Times New Roman', font_size_pt=12)
        elif c_idx == 4:
            p = cell.add_paragraph()
            run = p.add_run()
            format_run(run, day_data.get('keterangan', ''), font_name='Times New Roman', font_size_pt=12)

def append_table_from_template(src_table, dest_doc, day_data):
    new_table = dest_doc.add_table(rows=len(src_table.rows), cols=len(src_table.columns))
    
    if src_table._tbl.tblPr is not None:
        old_tblPr = new_table._tbl.tblPr
        if old_tblPr is not None:
            new_table._tbl.remove(old_tblPr)
        new_table._tbl.insert(0, copy.deepcopy(src_table._tbl.tblPr))
        
    for r_idx, row in enumerate(src_table.rows):
        trPr = row._tr.trPr
        dest_row = new_table.rows[r_idx]
        
        if trPr is not None:
            old_trPr = dest_row._tr.trPr
            if old_trPr is not None:
                dest_row._tr.remove(old_trPr)
            dest_row._tr.insert(0, copy.deepcopy(trPr))
            
        for c_idx, cell in enumerate(row.cells):
            new_cell = dest_row.cells[c_idx]
            tcPr = cell._tc.tcPr
            
            if tcPr is not None:
                old_tcPr = new_cell._tc.tcPr
                if old_tcPr is not None:
                    new_cell._tc.remove(old_tcPr)
                new_cell._tc.insert(0, copy.deepcopy(tcPr))
                
    for c_idx, cell in enumerate(src_table.rows[0].cells):
        new_cell = new_table.rows[0].cells[c_idx]
        cell_text = cell.text.strip()
        while len(new_cell.paragraphs) > 0:
            p_el = new_cell.paragraphs[0]._p
            p_el.getparent().remove(p_el)
        p = new_cell.add_paragraph()
        run = p.add_run()
        format_run(run, cell_text, font_name='Times New Roman', font_size_pt=12, bold=True)
        p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        
    for c_idx, cell in enumerate(src_table.rows[1].cells):
        new_cell = new_table.rows[1].cells[c_idx]
        while len(new_cell.paragraphs) > 0:
            p_el = new_cell.paragraphs[0]._p
            p_el.getparent().remove(p_el)
            
        if c_idx == 0:
            p = new_cell.add_paragraph()
            run = p.add_run()
            format_run(run, "1", font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 1:
            date_str = f"{day_data['hari']}/ {day_data['tanggal']}"
            p = new_cell.add_paragraph()
            run = p.add_run()
            format_run(run, date_str, font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 2:
            p = new_cell.add_paragraph()
            run = p.add_run()
            format_run(run, day_data['jam'], font_name='Times New Roman', font_size_pt=12)
            p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        elif c_idx == 3:
            activities = format_activity_list(day_data.get('kegiatan', []))
            if not activities:
                p = new_cell.add_paragraph()
                run = p.add_run()
                format_run(run, "-", font_name='Times New Roman', font_size_pt=12)
            else:
                for act in activities:
                    p = new_cell.add_paragraph()
                    run = p.add_run()
                    format_run(run, act, font_name='Times New Roman', font_size_pt=12)
        elif c_idx == 4:
            p = new_cell.add_paragraph()
            run = p.add_run()
            format_run(run, day_data.get('keterangan', ''), font_name='Times New Roman', font_size_pt=12)
            
    return new_table

def build_journal_docx(template_path, data):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file not found at {template_path}")
        
    doc_template = docx.Document(template_path)
    doc_out = docx.Document(template_path)
    
    profile = data.get('profile', {})
    pejabat_nama = profile.get('mengetahui_nama', 'Anak Agung Dwi Sinthayani,SH.,MH').strip()
    profile_replacements = {
        "<NAMA>": profile.get('nama', ''),
        "<DEPARTEMEN>": profile.get('bidang_kerja', ''),
        "Anak Agung Dwi Sinthayani,SH.,MH": profile.get('mengetahui_nama', 'Anak Agung Dwi Sinthayani,SH.,MH'),
        "NPK. 828719608": f"NPK. {profile.get('mengetahui_npk', '828719608')}"
    }
    
    active_entries = [e for e in data.get('entries', []) if e.get('enabled', True)]
    
    for idx, entry in enumerate(active_entries):
        day_replacements = profile_replacements.copy()
        day_replacements["<ddMMYYYY>"] = entry['tanggal']
        
        entry_copy = entry.copy()
        entry_copy['no'] = 1
        
        if idx == 0:
            for p_idx in range(6):
                modify_existing_paragraph(doc_out.paragraphs[p_idx], day_replacements, pejabat_nama)
            modify_existing_table(doc_out.tables[0], entry_copy)
            for p_idx in range(6, len(doc_out.paragraphs)):
                modify_existing_paragraph(doc_out.paragraphs[p_idx], day_replacements, pejabat_nama)
        else:
            doc_out.add_page_break()
            for p in doc_template.paragraphs[:6]:
                append_paragraph_from_template(p, doc_out, day_replacements, pejabat_nama)
            append_table_from_template(doc_template.tables[0], doc_out, entry_copy)
            for p in doc_template.paragraphs[6:]:
                append_paragraph_from_template(p, doc_out, day_replacements, pejabat_nama)
            
    return doc_out

class JournalRequestHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        print(f"[SERVER] {format % args}")

    def _set_cors_headers(self):
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, Authorization')
        # Allow embedding in Google Sites iframe
        self.send_header('Content-Security-Policy', 'frame-ancestors *;')

    def do_OPTIONS(self):
        self.send_response(204)
        self._set_cors_headers()
        self.end_headers()

    def do_GET(self):
        clean_path = urllib.parse.urlparse(self.path).path
        
        if clean_path in ('/', '/index.html'):
            html_path = os.path.join(WORKSPACE_DIR, "templates", "index.html")
            if os.path.exists(html_path):
                self.send_response(200)
                self.send_header('Content-Type', 'text/html; charset=utf-8')
                self._set_cors_headers()
                self.end_headers()
                with open(html_path, 'rb') as f:
                    self.wfile.write(f.read())
            else:
                self.send_error(404, f"templates/index.html not found at {html_path}")
                
        elif clean_path == '/api/presets':
            presets_path = os.path.join(WORKSPACE_DIR, "kegiatan.json")
            if not os.path.exists(presets_path):
                default_presets = {
                    "Surat Menyurat": [
                        "Mencatat surat masuk FK, mendistribusikan, dan mengarsipkannya.",
                        "Membuat, mencatat surat keluar FK dan mengarsipkannya.",
                        "Membuat surat tugas mahasiswa untuk delegasi kegiatan luar kampus.",
                        "Membuat surat undangan rapat koordinasi pimpinan.",
                        "Mendistribusikan berkas disposisi dekan ke masing-masing bagian.",
                        "Membuat draf surat keputusan (SK) dekan terkait penugasan staf.",
                        "Menyortir dan merapikan arsip surat masuk dan keluar tahun berjalan."
                    ],
                    "Kemahasiswaan": [
                        "Membuat surat keterangan aktif mahasiswa tingkat Fakultas.",
                        "Membuat surat keterangan jadwal kuliah dan beban SKS mahasiswa.",
                        "Memproses permohonan surat izin penelitian mahasiswa.",
                        "Melayani administrasi mahasiswa yang mengajukan cuti akademik.",
                        "Menyiapkan berkas mahasiswa untuk pengajuan beasiswa.",
                        "Memverifikasi berkas pendaftaran yudisium mahasiswa."
                    ],
                    "Akademik & Dosen": [
                        "Membuat Surat Keputusan (SK) penguji skripsi dan pembimbing mahasiswa.",
                        "Membuat surat tugas mengajar dosen untuk semester ganjil/genap.",
                        "Melengkapi dan menscan berkas2 pengajuan NUPTK/NIDN dosen baru.",
                        "Mencetak formulir penilaian ujian skripsi dan mengarsipkannya.",
                        "Membantu persiapan dokumen untuk kebutuhan akreditasi fakultas.",
                        "Menyusun jadwal ujian akhir semester tingkat program studi."
                    ],
                    "Administrasi Umum": [
                        "Mengecek email Fakultas Kedokteran dan membalas surat masuk elektronik.",
                        "Merapikan berkas arsip dan dokumen fisik di lemari arsip.",
                        "Mengikuti rapat staf berkala fakultas kedokteran.",
                        "Menginput data kehadiran mahasiswa dalam sistem informasi akademik.",
                        "Melakukan rekapitulasi data inventaris ruangan kantor.",
                        "Membuat draf notulensi rapat koordinasi staf."
                    ]
                }
                try:
                    with open(presets_path, 'w', encoding='utf-8') as pf:
                        json.dump(default_presets, pf, indent=2)
                except Exception as ex:
                    print(f"[SERVER] Error writing default presets: {ex}")
            
            try:
                with open(presets_path, 'rb') as f:
                    self.send_response(200)
                    self.send_header('Content-Type', 'application/json; charset=utf-8')
                    self._set_cors_headers()
                    self.end_headers()
                    self.wfile.write(f.read())
            except Exception as e:
                self.send_response(500)
                self.send_header('Content-Type', 'application/json')
                self._set_cors_headers()
                self.end_headers()
                self.wfile.write(json.dumps({"status": "error", "message": str(e)}).encode('utf-8'))
                
        elif clean_path == '/api/default-tasks':
            default_tasks_path = os.path.join(WORKSPACE_DIR, "default_kegiatan.json")
            if not os.path.exists(default_tasks_path):
                default_list = ["Presensi kehadiran.", "Presensi pulang."]
                try:
                    with open(default_tasks_path, 'w', encoding='utf-8') as dtf:
                        json.dump(default_list, dtf, indent=2)
                except Exception as ex:
                    print(f"[SERVER] Error writing default tasks file: {ex}")
            try:
                with open(default_tasks_path, 'r', encoding='utf-8') as f:
                    content = f.read()
                    tasks = json.loads(content)
                    response_bytes = json.dumps(tasks, ensure_ascii=False).encode('utf-8')
                    self.send_response(200)
                    self.send_header('Content-Type', 'application/json; charset=utf-8')
                    self._set_cors_headers()
                    self.end_headers()
                    self.wfile.write(response_bytes)
            except Exception as e:
                print(f"[SERVER] Warning: Error parsing default_kegiatan.json: {e}")
                self.send_response(200)
                self.send_header('Content-Type', 'application/json; charset=utf-8')
                self._set_cors_headers()
                self.end_headers()
                self.wfile.write(b"[]")
        else:
            self.send_error(404, "Page not found")
            
    def do_POST(self):
        if self.path == '/api/generate':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            
            try:
                data = json.loads(post_data.decode('utf-8'))
                
                print(f"[API] Generating journal for {data.get('profile', {}).get('nama', 'Unknown')}")
                
                doc_out = build_journal_docx(TEMPLATE_FILE, data)
                
                name_clean = re.sub(r'[^\w\s\-,.]', '', data.get('profile', {}).get('nama', 'Staff')).strip()
                month_clean = re.sub(r'[^\w\s]', '', data.get('monthName', 'Journal')).strip()
                filename = f"Jurnal Kerja - {name_clean} - {month_clean}.docx"
                file_path = os.path.join(OUTPUT_DIR, filename)
                try:
                    doc_out.save(file_path)
                    print(f"[API] Local copy saved to {file_path}")
                except Exception as save_err:
                    print(f"[API] Warning: Could not save local copy (non-fatal): {save_err}")
                
                buffer = io.BytesIO()
                doc_out.save(buffer)
                buffer.seek(0)
                docx_bytes = buffer.getvalue()
                
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
                filename_encoded = urllib.parse.quote(filename)
                self.send_header('Content-Disposition', f"attachment; filename*=UTF-8''{filename_encoded}")
                self.send_header('Content-Length', str(len(docx_bytes)))
                self._set_cors_headers()
                self.end_headers()
                
                self.wfile.write(docx_bytes)
                print("[API] Document generated and sent to client.")
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_response(500)
                self.send_header('Content-Type', 'application/json')
                self._set_cors_headers()
                self.end_headers()
                err_response = {"status": "error", "message": str(e)}
                self.wfile.write(json.dumps(err_response).encode('utf-8'))
        else:
            self.send_error(404, "API not found")

def start_server():
    if hasattr(http.server, 'ThreadingHTTPServer'):
        server_class = http.server.ThreadingHTTPServer
    else:
        server_class = http.server.HTTPServer
        
    try:
        with server_class(("", PORT), JournalRequestHandler) as httpd:
            print(f"==================================================")
            print(f"   JOURNAL GENERATOR APP CLOUD SERVER RUNNING    ")
            print(f"==================================================")
            print(f" Listening on Port: {PORT}                        ")
            print(f"==================================================")
            httpd.serve_forever()
    except Exception as e:
        print(f"Failed to start server: {e}")

if __name__ == '__main__':
    start_server()
