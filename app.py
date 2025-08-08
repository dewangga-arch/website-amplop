from flask import Flask, render_template, request, send_file, redirect, url_for, flash, session
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
import configparser
import logging
import uuid
from contextlib import closing

# Setup Flask app
app = Flask(__name__)
app.secret_key = "supersecretkey"  # Ganti dengan kunci rahasia yang lebih aman di produksi
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'

# Pastikan direktori upload dan output ada
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Setup config untuk menyimpan folder output terakhir
config = configparser.ConfigParser()
CONFIG_FILE = 'app_config.ini'

# Load atau inisialisasi config
if os.path.exists(CONFIG_FILE):
    config.read(CONFIG_FILE)
if 'Settings' not in config:
    config['Settings'] = {'last_output_folder': app.config['OUTPUT_FOLDER']}
    with open(CONFIG_FILE, 'w') as configfile:
        config.write(configfile)

# Format tanggal Indonesia
def get_today_indonesia():
    bulan_indo = {
        "01": "JANUARI", "02": "FEBRUARI", "03": "MARET", "04": "APRIL",
        "05": "MEI", "06": "JUNI", "07": "JULI", "08": "AGUSTUS",
        "09": "SEPTEMBER", "10": "OKTOBER", "11": "NOVEMBER", "12": "DESEMBER"
    }
    now = datetime.now()
    tanggal = now.strftime('%d')
    bulan = bulan_indo[now.strftime('%m')]
    tahun = now.strftime('%Y')
    tanggal_file = now.strftime('%d-%m-%Y')
    return f"{tanggal} {bulan} {tahun}", tanggal_file

# Fungsi untuk cetak amplop
def generate_envelopes(df_ktp, df_kia, operator):
    today_str, today_filename = get_today_indonesia()
    output_dir = config['Settings']['last_output_folder']
    
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)

    def create_envelope(doc_text, name, address, kecamatan, no_hp, is_last=False):
        if len(doc.sections) > 0 and not is_first_entry():
            section = doc.add_section(WD_SECTION.NEW_PAGE)
        else:
            section = doc.sections[0]

        section.page_width = Cm(15)
        section.page_height = Cm(9)
        section.left_margin = Cm(1)
        section.right_margin = Cm(1)
        section.top_margin = Cm(1)
        section.bottom_margin = Cm(1)
        section.header_distance = Cm(1.25)
        section.footer_distance = Cm(1.25)

        header = doc.add_paragraph()
        header_run = header.add_run("DESA PERMATA ONLINE")
        header_run.font.size = Pt(14)
        header_run.font.bold = True
        header_run.font.name = 'Calibri'
        header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        header.paragraph_format.space_after = Pt(0)

        spacer = doc.add_paragraph()
        spacer.add_run("\n" * 2)
        spacer.runs[0].font.size = Pt(10)
        spacer.paragraph_format.space_after = Pt(0)

        content = doc.add_paragraph()
        kepada_run = content.add_run("KEPADA YTH:\n")
        kepada_run.font.size = Pt(10)
        kepada_run.font.name = 'Calibri'
        name_run = content.add_run(f"{name.upper()}\n")
        name_run.font.size = Pt(10)
        name_run.font.bold = True
        name_run.font.name = 'Calibri'
        content.add_run(f"{address.upper()}\n").font.size = Pt(10)
        content.add_run(f"KECAMATAN {kecamatan.upper()}\n").font.size = Pt(10)
        no_hp_run = content.add_run(f"NO HP: {str(no_hp).upper()}")
        no_hp_run.font.size = Pt(10)
        no_hp_run.font.bold = True
        no_hp_run.font.name = 'Calibri'
        content.add_run("\n")
        
        font_size = 10
        total_length = len(doc_text.replace('\n', ''))
        if total_length > 60:
            font_size = 7
        elif total_length > 40:
            font_size = 8

        lines = doc_text.split('\n')
        formatted_lines = []
        for line in lines:
            formatted_lines.append(line)

        doc_paragraph = doc.add_paragraph()
        for i, line in enumerate(formatted_lines):
            prefix = "DOKUMEN: - KTP " if "KTP" in line else "DOKUMEN: - KIA "
            names = line.replace("DOKUMEN: - KTP ", "").replace("DOKUMEN: - KIA ", "")
            spaces = " " * (len("DOKUMEN: - KIA ") - len(prefix)) if "KTP" in line else ""
            doc_run = doc_paragraph.add_run(f"{prefix}{spaces}{names.upper()}")
            doc_run.font.size = Pt(font_size)
            doc_run.font.name = 'Calibri'
            if i < len(lines) - 1:
                doc_paragraph.add_run('\n')
        
        doc_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        doc_paragraph.paragraph_format.space_after = Pt(0)
        for run in doc_paragraph.runs:
            if not run.font.name:
                run.font.name = 'Calibri'

    def is_first_entry():
        return len(doc.sections) == 1 and not doc.paragraphs

    df_ktp = df_ktp.copy().reset_index(drop=True)
    df_kia = df_kia.copy().reset_index(drop=True)
    df_ktp["key"] = df_ktp["ALAMAT"] + "|" + df_ktp["KECAMATAN"]
    df_kia["key"] = df_kia["ALAMAT"] + "|" + df_kia["KECAMATAN"]
    duplicate_keys = set(df_ktp["key"]).intersection(set(df_kia["key"]))

    df_ktp_unique = df_ktp[~df_ktp["key"].isin(duplicate_keys)].reset_index(drop=True)
    ktp_entries = []
    i = 0
    while i < len(df_ktp_unique):
        current_row = df_ktp_unique.iloc[i]
        current_alamat = current_row["ALAMAT"]
        nama_penerima = current_row["NAMA PENERIMA"]
        no_hp = current_row["NO HP"]
        kecamatan = current_row["KECAMATAN"]
        nama_list = [nama_penerima]
        j = i + 1
        while j < len(df_ktp_unique) and df_ktp_unique.iloc[j]["ALAMAT"] == current_alamat:
            nama_list.append(df_ktp_unique.iloc[j]["NAMA PENERIMA"])
            j += 1
        doc_text = f"DOKUMEN: - KTP {', '.join(nama_list)}"
        ktp_entries.append({
            "NAMA PENERIMA": nama_penerima,
            "ALAMAT": current_alamat,
            "KECAMATAN": kecamatan,
            "NO HP": no_hp,
            "DOC_TEXT": doc_text
        })
        i = j
    ktp_entries = sorted(ktp_entries, key=lambda x: x["KECAMATAN"])

    kia_entries = []
    for (nama, alamat, kecamatan), group in df_kia[~df_kia["key"].isin(duplicate_keys)].groupby(["NAMA PENERIMA", "ALAMAT", "KECAMATAN"]):
        anak_names = list(group["NAMA ANAK"].dropna())
        doc_text = f"DOKUMEN: - KIA {', '.join(anak_names)}"
        first_row = group.iloc[0]
        kia_entries.append({
            "NAMA PENERIMA": nama,
            "ALAMAT": alamat,
            "KECAMATAN": kecamatan,
            "NO HP": first_row["NO HP"],
            "DOC_TEXT": doc_text
        })

    for key in duplicate_keys:
        alamat, kecamatan = key.split("|")
        ktp_group = df_ktp[df_ktp["key"] == key].reset_index(drop=True)
        kia_group = df_kia[df_kia["key"] == key]
        ktp_names = list(ktp_group["NAMA PENERIMA"])
        anak_names = list(kia_group["NAMA ANAK"].dropna())
        nama_penerima = ktp_group.iloc[0]["NAMA PENERIMA"] if not ktp_group.empty else kia_group.iloc[0]["NAMA PENERIMA"]
        doc_parts = []
        if ktp_names:
            doc_parts.append(f"DOKUMEN: - KTP {', '.join(ktp_names)}")
        if anak_names:
            doc_parts.append(f"DOKUMEN: - KIA {', '.join(anak_names)}")
        doc_text = '\n'.join(doc_parts)
        first_kia_row = kia_group.iloc[0]
        kia_entries.append({
            "NAMA PENERIMA": nama_penerima,
            "ALAMAT": alamat,
            "KECAMATAN": kecamatan,
            "NO HP": first_kia_row["NO HP"],
            "DOC_TEXT": doc_text
        })
    kia_entries = sorted(kia_entries, key=lambda x: x["KECAMATAN"])

    total_entries = len(ktp_entries) + len(kia_entries)
    current_entry = 0

    for row in ktp_entries:
        current_entry += 1
        create_envelope(row["DOC_TEXT"], row["NAMA PENERIMA"], row["ALAMAT"], row["KECAMATAN"], row["NO HP"], is_last=(current_entry == total_entries))

    for row in kia_entries:
        current_entry += 1
        create_envelope(row["DOC_TEXT"], row["NAMA PENERIMA"], row["ALAMAT"], row["KECAMATAN"], row["NO HP"], is_last=(current_entry == total_entries))

    filename = os.path.join(output_dir, f"Amplop_{operator}_{today_filename}.docx")
    doc.save(filename)
    logger.info(f"Amplop disimpan: {filename}")
    return filename

# Ekspor ke Excel
def export_output(df_ktp, df_kia, operator):
    today_str, today_filename = get_today_indonesia()
    output_dir = config['Settings']['last_output_folder']

    wb = Workbook()
    ws = wb.active
    ws.title = "BA"

    kecamatan_set = set(df_ktp['KECAMATAN'].unique()).union(set(df_kia['KECAMATAN'].unique()))
    nama_kecamatan = ' - '.join(sorted(kecamatan_set))
    title = f"BA DESA PERMATA ONLINE KECAMATAN {nama_kecamatan.upper()} {today_str}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    cell_title = ws.cell(row=1, column=1, value=title)
    cell_title.font = Font(size=12, bold=True)
    cell_title.alignment = Alignment(horizontal="center", vertical="center")

    bold_font = Font(bold=True, size=9)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                        top=Side(style='thin'), bottom=Side(style='thin'))
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=False)

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True

    def write_section(start_row, header, data, doc_type):
        ws.row_dimensions[start_row].height = 20
        for col_num, col_name in enumerate(header, 1):
            cell = ws.cell(row=start_row, column=col_num, value=col_name)
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border

        max_lengths = [0] * len(header)
        text_columns = ["NIK", "NO HP", "NIK ANAK"]
        row_num = start_row
        for row_data in data.itertuples(index=False):
            for col_num, value in enumerate(row_data, 0):
                if pd.notna(value):
                    cell_str = str(value).replace('\n', ' ')
                    max_lengths[col_num] = max(max_lengths[col_num], len(cell_str))

        data_font_size = 8
        if any(length > 60 for length in max_lengths):
            data_font_size = 6
        elif any(length > 40 for length in max_lengths):
            data_font_size = 7
        data_font = Font(size=data_font_size)

        for row_num, row_data in enumerate(data.itertuples(index=False), start=start_row + 1):
            ws.row_dimensions[row_num].height = 15
            cell = ws.cell(row=row_num, column=1, value=row_num - start_row)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align
            cell = ws.cell(row=row_num, column=2, value=doc_type)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align
            for col_num, value in enumerate(row_data, 3):
                cell = ws.cell(row=row_num, column=col_num)
                cell.font = data_font
                if header[col_num - 1] in text_columns:
                    cell.number_format = '@'
                    cell.value = str(value).strip().replace('.0', '') if pd.notna(value) else ""
                else:
                    cell.value = value
                cell.border = thin_border
                cell.alignment = left_align if header[col_num - 1] in ["NAMA PENERIMA", "ALAMAT", "NAMA ANAK"] else center_align

        return row_num + 1 if data.shape[0] > 0 else start_row + 1, max_lengths

    df_ktp = df_ktp.copy()
    df_kia = df_kia.copy()
    df_ktp['original_index'] = df_ktp.index
    df_kia['original_index'] = df_kia.index
    df_ktp = df_ktp.sort_values(by=['KECAMATAN', 'original_index'])
    df_kia = df_kia.sort_values(by=['KECAMATAN', 'original_index'])
    df_ktp = df_ktp.drop(columns=['original_index'])
    df_kia = df_kia.drop(columns=['original_index'])

    row = 3
    ktp_header = ["NO", "ITEM", "NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]
    next_row, ktp_max_lengths = write_section(row, ktp_header, df_ktp, "KTP")

    row = next_row + 1
    kia_header = ["NO", "ITEM", "NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]
    next_row, kia_max_lengths = write_section(row, kia_header, df_kia, "KIA")

    column_widths = {
        'A': 3,
        'B': 5,
        'D': 15,
        'F': 15,
        'G': 10,
        'H': 12
    }
    autofit_columns = ["NAMA PENERIMA", "ALAMAT", "NAMA ANAK"]
    for col_num, col_name in enumerate(kia_header, 1):
        col_letter = get_column_letter(col_num)
        if col_name in autofit_columns:
            max_length = max(ktp_max_lengths[col_num-3] if col_num-3 < len(ktp_max_lengths) else 0,
                           kia_max_lengths[col_num-3] if col_num-3 < len(kia_max_lengths) else 0)
            ws.column_dimensions[col_letter].width = min(max_length * 1.1, 30)
        elif col_letter in column_widths:
            ws.column_dimensions[col_letter].width = column_widths[col_letter]

    filename = os.path.join(output_dir, f"BA_{operator}_{today_filename}.xlsx")
    wb.save(filename)
    logger.info(f"File BA disimpan: {filename}")
    return filename

# Proses file
def process_file(file_path, operator_selected):
    with closing(pd.ExcelFile(file_path)) as xls:
        df_ktp = xls.parse("KTP")
        df_kia = xls.parse("KIA") if "KIA" in xls.sheet_names else pd.DataFrame()
        df_ktp = df_ktp[df_ktp["OPERATOR"] == operator_selected]
        df_kia = df_kia[df_kia["OPERATOR"] == operator_selected]

        df_ktp["NIK"] = df_ktp["NIK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
        df_ktp["NO HP"] = df_ktp["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
        if not df_kia.empty:
            df_kia["NIK ANAK"] = df_kia["NIK ANAK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
            df_kia["NO HP"] = df_kia["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")

        df_ktp_out = df_ktp[["NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]]
        df_kia_out = df_kia[["NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]]
        output_file = export_output(df_ktp_out, df_kia_out, operator_selected)
    return output_file, df_ktp_out, df_kia_out

# Routes
@app.route('/', methods=['GET', 'POST'])
def index():
    operators = session.get('operators', [])
    file_path = session.get('file_path', None)

    if request.method == 'POST' and 'file' in request.files:
        # Hapus file lama dan bersihkan sesi jika ada
        if file_path and os.path.exists(file_path):
            try:
                os.remove(file_path)
                logger.info(f"File lama dihapus: {file_path}")
            except PermissionError:
                logger.warning(f"Gagal menghapus file lama {file_path}: sedang digunakan oleh proses lain")
        session.pop('file_path', None)
        session.pop('operators', None)

        file = request.files['file']
        if file and file.filename.endswith(('.xlsx', '.xlsm')):
            unique_filename = f"{uuid.uuid4()}_{file.filename}"
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
            file.save(file_path)
            try:
                with closing(pd.ExcelFile(file_path)) as xls:
                    if "KTP" in xls.sheet_names and "OPERATOR" in xls.parse("KTP").columns:
                        df_ktp = xls.parse("KTP")
                        operators = sorted(df_ktp["OPERATOR"].dropna().unique())
                        session['operators'] = operators
                        session['file_path'] = file_path
                        flash(f"File berhasil dimuat: {file.filename}", "success")
                        logger.info(f"File Excel dimuat: {file_path}")
                    else:
                        flash("Error: File Excel harus memiliki sheet 'KTP' dan kolom 'OPERATOR'.", "danger")
                        logger.error("File Excel tidak valid: tidak ada sheet KTP atau kolom OPERATOR")
                        try:
                            os.remove(file_path)
                        except PermissionError:
                            logger.warning(f"Gagal menghapus file {file_path}: sedang digunakan oleh proses lain")
                        file_path = None
                        operators = []
            except Exception as e:
                flash(f"Error saat memuat file: {e}", "danger")
                logger.error(f"Error saat memuat file: {e}")
                if os.path.exists(file_path):
                    try:
                        os.remove(file_path)
                    except PermissionError:
                        logger.warning(f"Gagal menghapus file {file_path}: sedang digunakan oleh proses lain")
                file_path = None
                operators = []
        else:
            flash("Error: Harap unggah file Excel (.xlsx atau .xlsm).", "danger")
            file_path = None
            operators = []

    return render_template('index.html', operators=operators, file_path=file_path, app_config=config)

@app.route('/set_output_folder', methods=['POST'])
def set_output_folder():
    output_folder = request.form.get('output_folder')
    if output_folder:
        try:
            os.makedirs(output_folder, exist_ok=True)  # Pastikan folder output valid
            config['Settings']['last_output_folder'] = output_folder
            with open(CONFIG_FILE, 'w') as configfile:
                config.write(configfile)
            flash(f"Folder output diatur: {output_folder}", "success")
            logger.info(f"Folder output diatur: {output_folder}")
        except Exception as e:
            flash(f"Error saat mengatur folder output: {e}", "danger")
            logger.error(f"Error saat mengatur folder output: {e}")
    else:
        flash("Tidak ada folder output yang dipilih", "danger")
    return redirect(url_for('index'))

@app.route('/generate_ba', methods=['POST'])
def generate_ba():
    file_path = session.get('file_path')
    operator = request.form.get('operator')
    if file_path and operator and os.path.exists(file_path):
        try:
            output_file, _, _ = process_file(file_path, operator)
            if output_file:
                flash(f"File BA disimpan: {output_file}", "success")
                return send_file(output_file, as_attachment=True)
            else:
                flash("Pembuatan file BA dibatalkan: Tidak ada folder output", "danger")
        except Exception as e:
            flash(f"Error saat membuat file BA: {e}", "danger")
            logger.error(f"Error saat membuat file BA: {e}")
    else:
        flash("Pilih file dan operator terlebih dahulu atau file tidak ditemukan", "danger")
    return redirect(url_for('index'))

@app.route('/generate_envelope', methods=['POST'])
def generate_envelope():
    file_path = session.get('file_path')
    operator = request.form.get('operator')
    if file_path and operator and os.path.exists(file_path):
        try:
            _, df_ktp, df_kia = process_file(file_path, operator)
            output_file = generate_envelopes(df_ktp, df_kia, operator)
            if output_file:
                flash(f"Amplop disimpan: {output_file}", "success")
                return send_file(output_file, as_attachment=True)
            else:
                flash("Pembuatan amplop dibatalkan: Tidak ada folder output", "danger")
        except Exception as e:
            flash(f"Error saat membuat amplop: {e}", "danger")
            logger.error(f"Error saat membuat amplop: {e}")
    else:
        flash("Pilih file dan operator terlebih dahulu atau file tidak ditemukan", "danger")
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(debug=True)