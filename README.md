# SMARTPassport3
SMART Learning Passport
from artifact_tool import Workbook, SpreadsheetFile
from datetime import datetime, timedelta

wb = Workbook.create()

# ---------- Theme ----------
navy = "#17365D"
blue = "#2F75B5"
light_blue = "#D9EAF7"
teal = "#0F6B78"
green = "#70AD47"
light_green = "#E2F0D9"
orange = "#ED7D31"
light_orange = "#FCE4D6"
red = "#C00000"
light_red = "#F4CCCC"
gold = "#FFC000"
grey = "#E7E6E6"
dark_grey = "#595959"
white = "#FFFFFF"

# ---------- Sheets ----------
dashboard = wb.worksheets.add("Dashboard")
tasks = wb.worksheets.add("Kerja Rumah")
feedback = wb.worksheets.add("Maklum Balas Ibu Bapa")
students = wb.worksheets.add("Senarai Murid")
settings = wb.worksheets.add("Tetapan")
guide = wb.worksheets.add("Panduan Penggunaan")

# ---------- Settings ----------
settings.get_range("A1:B1").values = [["KATEGORI", "PILIHAN"]]
settings.get_range("A2:A8").values = [
    ["Status Tugasan"], ["Status Tugasan"], ["Status Tugasan"],
    ["Tahap Kesukaran"], ["Tahap Kesukaran"], ["Tahap Kesukaran"],
    ["Bantuan Ibu Bapa"]
]
settings.get_range("B2:B8").values = [
    ["Belum Mula"], ["Sedang Dibuat"], ["Selesai"],
    ["Mudah"], ["Sederhana"], ["Sukar"],
    ["Tidak Dibantu"]
]
settings.get_range("A9:A12").values = [["Bantuan Ibu Bapa"]]*4
settings.get_range("B9:B12").values = [
    ["Dibantu Sedikit"], ["Dibantu Banyak"], ["Dibuat Bersama"], ["Tidak Dapat Membantu"]
]
settings.get_range("D1:D9").values = [
    ["Mata Pelajaran"], ["Bahasa Melayu"], ["Bahasa Inggeris"], ["Matematik"],
    ["Sains"], ["Sejarah"], ["Pendidikan Islam/Moral"], ["RBT"], ["Lain-lain"]
]
settings.get_range("F1:F7").values = [
    ["Sebab Kesukaran"], ["Tidak faham arahan"], ["Topik sukar"], ["Tiada internet"],
    ["Tiada peranti"], ["Kekangan masa"], ["Lain-lain"]
]
settings.get_range("A1:F12").format.wrap_text = True
settings.get_range("A1:F1").format = {
    "fill": navy, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
settings.get_range("A1:F12").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}
settings.get_range("A:F").format.column_width = 22

# ---------- Student list ----------
students.merge_cells("A1:F1")
students.get_range("A1").values = [["SENARAI MURID – SMART HOME LEARNING"]]
students.get_range("A1:F1").format = {
    "fill": navy, "font": {"bold": True, "color": white, "size": 16},
    "horizontal_alignment": "center", "vertical_alignment": "center"
}
students.get_range("A2:F2").values = [[
    "ID Murid", "Nama Murid", "Kelas", "Nama Ibu/Bapa/Penjaga", "No. Telefon", "Kod QR/ID Akses"
]]
student_rows = []
for i in range(1, 39):
    student_rows.append([f"M{i:03d}", f"Murid {i:02d}", "Tahun ___", "", "", f"SMART-M{i:03d}"])
students.get_range("A3:F40").values = student_rows
students.get_range("A2:F2").format = {
    "fill": blue, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center", "vertical_alignment": "center"
}
students.get_range("A2:F40").format.borders = {
    "top": {"style": "continuous", "color": "#D9D9D9"},
    "bottom": {"style": "continuous", "color": "#D9D9D9"},
    "left": {"style": "continuous", "color": "#D9D9D9"},
    "right": {"style": "continuous", "color": "#D9D9D9"},
}
students.get_range("A3:F40").format.wrap_text = True
students.get_range("A:A").format.column_width = 12
students.get_range("B:B").format.column_width = 24
students.get_range("C:C").format.column_width = 14
students.get_range("D:D").format.column_width = 28
students.get_range("E:E").format.column_width = 16
students.get_range("F:F").format.column_width = 18
students.freeze_panes.freeze_rows(2)
students.tables.add("A2:F40", True, "StudentTable")

# ---------- Homework sheet ----------
tasks.merge_cells("A1:N1")
tasks.get_range("A1").values = [["REKOD KERJA RUMAH MURID"]]
tasks.get_range("A1:N1").format = {
    "fill": navy, "font": {"bold": True, "color": white, "size": 16},
    "horizontal_alignment": "center"
}
task_headers = [[
    "ID Tugasan", "Tarikh Diberi", "Tarikh Akhir", "ID Murid", "Nama Murid", "Kelas",
    "Mata Pelajaran", "Tajuk/Arahan Tugasan", "Pautan Bahan/Video",
    "Tahap Kesukaran", "Status Tugasan", "Tarikh Hantar", "Markah (%)", "Catatan Guru"
]]
tasks.get_range("A2:N2").values = task_headers

# Sample data
base = datetime(2026, 7, 10)
sample_tasks = [
    ["T001", base, base+timedelta(days=2), "M001", "Murid 01", "Tahun 4", "Matematik",
     "Latihan pecahan muka surat 15.", "", "Sederhana", "Selesai", base+timedelta(days=1), 85, "Baik"],
    ["T002", base, base+timedelta(days=2), "M002", "Murid 02", "Tahun 4", "Matematik",
     "Latihan pecahan muka surat 15.", "", "Sukar", "Sedang Dibuat", None, None, "Perlu bimbingan"],
    ["T003", base, base+timedelta(days=3), "M003", "Murid 03", "Tahun 5", "Bahasa Melayu",
     "Tulis satu perenggan tentang keluarga.", "", "Mudah", "Selesai", base+timedelta(days=2), 90, "Sangat baik"],
    ["T004", base+timedelta(days=1), base+timedelta(days=4), "M004", "Murid 04", "Tahun 5", "Sains",
     "Ambil gambar satu contoh perubahan bahan di rumah.", "", "Sederhana", "Belum Mula", None, None, ""],
    ["T005", base+timedelta(days=1), base+timedelta(days=4), "M005", "Murid 05", "Tahun 6", "Bahasa Inggeris",
     "Record a 1-minute video introducing yourself.", "", "Sukar", "Selesai", base+timedelta(days=3), 75, "Cuba lagi sebutan"],
]
tasks.get_range("A3:N7").values = sample_tasks
# Reserve data-entry rows
tasks.get_range("A8:N202").values = [[""]*14 for _ in range(195)]

tasks.get_range("A2:N2").format = {
    "fill": blue, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center", "vertical_alignment": "center",
    "wrap_text": True
}
tasks.get_range("A2:N202").format.borders = {
    "top": {"style": "continuous", "color": "#D9D9D9"},
    "bottom": {"style": "continuous", "color": "#D9D9D9"},
    "left": {"style": "continuous", "color": "#D9D9D9"},
    "right": {"style": "continuous", "color": "#D9D9D9"},
}
tasks.get_range("B3:C202").format.number_format = "dd/mm/yyyy"
tasks.get_range("L3:L202").format.number_format = "dd/mm/yyyy"
tasks.get_range("M3:M202").format.number_format = "0"
tasks.get_range("A3:N202").format.wrap_text = True
tasks.get_range("G3:G202").data_validation = {"rule": {"type": "list", "formula1": "Tetapan!$D$2:$D$9"}}
tasks.get_range("J3:J202").data_validation = {"rule": {"type": "list", "formula1": "Tetapan!$B$5:$B$7"}}
tasks.get_range("K3:K202").data_validation = {"rule": {"type": "list", "formula1": "Tetapan!$B$2:$B$4"}}
tasks.get_range("K3:K202").conditional_formats.add_custom('=K3="Selesai"', {"fill": light_green, "font": {"color": "#375623"}})
tasks.get_range("K3:K202").conditional_formats.add_custom('=K3="Belum Mula"', {"fill": light_red, "font": {"color": red}})
tasks.get_range("K3:K202").conditional_formats.add_custom('=K3="Sedang Dibuat"', {"fill": light_orange, "font": {"color": "#9C5700"}})
tasks.get_range("M3:M202").conditional_formats.add_data_bar({"color": blue, "gradient": True})
tasks.freeze_panes.freeze_rows(2)
tasks.tables.add("A2:N202", True, "HomeworkTable")
widths = [12, 13, 13, 11, 20, 12, 18, 38, 24, 15, 16, 13, 11, 26]
for idx, w in enumerate(widths):
    col = chr(65+idx) if idx < 26 else None
    tasks.get_range(f"{col}:{col}").format.column_width = w

# ---------- Feedback sheet ----------
feedback.merge_cells("A1:N1")
feedback.get_range("A1").values = [["BORANG MAKLUM BALAS IBU BAPA / PENJAGA"]]
feedback.get_range("A1:N1").format = {
    "fill": teal, "font": {"bold": True, "color": white, "size": 16},
    "horizontal_alignment": "center"
}
feedback_headers = [[
    "ID Maklum Balas", "Tarikh", "ID Tugasan", "ID Murid", "Nama Murid", "Nama Ibu/Bapa",
    "Tugasan Disiapkan?", "Tahap Bantuan", "Masa Diambil (minit)", "Tahap Kefahaman (1-5)",
    "Sebab Kesukaran", "Perasaan Anak", "Komen/Cadangan Ibu Bapa", "Tindakan Susulan Guru"
]]
feedback.get_range("A2:N2").values = feedback_headers
sample_feedback = [
    ["MB001", base+timedelta(days=1), "T001", "M001", "Murid 01", "Penjaga 01", "Ya",
     "Dibantu Sedikit", 35, 4, "", "Seronok", "Anak memahami pecahan dengan bantuan contoh.", "Teruskan latihan"],
    ["MB002", base+timedelta(days=1), "T002", "M002", "Murid 02", "Penjaga 02", "Belum",
     "Dibantu Banyak", 60, 2, "Topik sukar", "Keliru", "Mohon guru beri video penerangan ringkas.", "Bimbingan individu"],
    ["MB003", base+timedelta(days=3), "T003", "M003", "Murid 03", "Penjaga 03", "Ya",
     "Tidak Dibantu", 25, 5, "", "Sangat seronok", "Anak dapat menulis sendiri.", "Beri pengayaan"],
]
feedback.get_range("A3:N5").values = sample_feedback
feedback.get_range("A6:N202").values = [[""]*14 for _ in range(197)]
feedback.get_range("A2:N2").format = {
    "fill": blue, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center", "vertical_alignment": "center",
    "wrap_text": True
}
feedback.get_range("A2:N202").format.borders = {
    "top": {"style": "continuous", "color": "#D9D9D9"},
    "bottom": {"style": "continuous", "color": "#D9D9D9"},
    "left": {"style": "continuous", "color": "#D9D9D9"},
    "right": {"style": "continuous", "color": "#D9D9D9"},
}
feedback.get_range("B3:B202").format.number_format = "dd/mm/yyyy"
feedback.get_range("A3:N202").format.wrap_text = True
feedback.get_range("G3:G202").data_validation = {"rule": {"type": "list", "values": ["Ya", "Belum", "Tidak"]}}
feedback.get_range("H3:H202").data_validation = {"rule": {"type": "list", "formula1": "Tetapan!$B$8:$B$12"}}
feedback.get_range("J3:J202").data_validation = {"rule": {"type": "list", "values": ["1", "2", "3", "4", "5"]}}
feedback.get_range("K3:K202").data_validation = {"rule": {"type": "list", "formula1": "Tetapan!$F$2:$F$7"}}
feedback.get_range("G3:G202").conditional_formats.add_custom('=G3="Ya"', {"fill": light_green})
feedback.get_range("G3:G202").conditional_formats.add_custom('=G3="Belum"', {"fill": light_orange})
feedback.get_range("G3:G202").conditional_formats.add_custom('=G3="Tidak"', {"fill": light_red})
feedback.freeze_panes.freeze_rows(2)
feedback.tables.add("A2:N202", True, "ParentFeedbackTable")
fb_widths = [14, 12, 12, 11, 20, 22, 17, 20, 18, 20, 20, 18, 38, 28]
for idx, w in enumerate(fb_widths):
    col = chr(65+idx)
    feedback.get_range(f"{col}:{col}").format.column_width = w

# ---------- Dashboard ----------
dashboard.merge_cells("A1:L2")
dashboard.get_range("A1").values = [["SMART HOME LEARNING DASHBOARD"]]
dashboard.get_range("A1:L2").format = {
    "fill": navy, "font": {"bold": True, "color": white, "size": 22},
    "horizontal_alignment": "center", "vertical_alignment": "center"
}
dashboard.merge_cells("A3:L3")
dashboard.get_range("A3").values = [["Belajar di Sekolah • Diperkukuh di Rumah • Dipantau Secara Digital"]]
dashboard.get_range("A3:L3").format = {
    "fill": light_blue, "font": {"italic": True, "color": navy, "size": 11},
    "horizontal_alignment": "center"
}

# KPI cards
kpi_titles = ["Jumlah Tugasan", "Tugasan Selesai", "% Selesai", "Maklum Balas Ibu Bapa", "Purata Kefahaman"]
kpi_cells = ["A5:B5", "C5:D5", "E5:F5", "G5:H5", "I5:J5"]
value_cells = ["A6:B7", "C6:D7", "E6:F7", "G6:H7", "I6:J7"]
for title, tcell, vcell in zip(kpi_titles, kpi_cells, value_cells):
    dashboard.merge_cells(tcell)
    dashboard.get_range(tcell.split(":")[0]).values = [[title]]
    dashboard.get_range(tcell).format = {
        "fill": blue, "font": {"bold": True, "color": white},
        "horizontal_alignment": "center", "vertical_alignment": "center"
    }
    dashboard.merge_cells(vcell)
    dashboard.get_range(vcell).format = {
        "fill": white, "font": {"bold": True, "color": navy, "size": 20},
        "horizontal_alignment": "center", "vertical_alignment": "center",
        "borders": {
            "top": {"style": "continuous", "color": blue},
            "bottom": {"style": "continuous", "color": blue},
            "left": {"style": "continuous", "color": blue},
            "right": {"style": "continuous", "color": blue},
        }
    }

dashboard.get_range("A6").formulas = [['=COUNTIF(\'Kerja Rumah\'!A3:A202,"<>")']]
dashboard.get_range("C6").formulas = [['=COUNTIF(\'Kerja Rumah\'!K3:K202,"Selesai")']]
dashboard.get_range("E6").formulas = [['=IFERROR(C6/A6,0)']]
dashboard.get_range("E6").format.number_format = "0%"
dashboard.get_range("G6").formulas = [['=COUNTIF(\'Maklum Balas Ibu Bapa\'!A3:A202,"<>")']]
dashboard.get_range("I6").formulas = [['=IFERROR(AVERAGE(\'Maklum Balas Ibu Bapa\'!J3:J202),0)']]
dashboard.get_range("I6").format.number_format = "0.0"

# Status summary
dashboard.merge_cells("A9:F9")
dashboard.get_range("A9").values = [["STATUS PENGHANTARAN KERJA RUMAH"]]
dashboard.get_range("A9:F9").format = {
    "fill": teal, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
dashboard.get_range("A10:B13").values = [
    ["Status", "Bilangan"],
    ["Selesai", None],
    ["Sedang Dibuat", None],
    ["Belum Mula", None]
]
dashboard.get_range("B11").formulas = [['=COUNTIF(\'Kerja Rumah\'!K3:K202,A11)']]
dashboard.get_range("B12").formulas = [['=COUNTIF(\'Kerja Rumah\'!K3:K202,A12)']]
dashboard.get_range("B13").formulas = [['=COUNTIF(\'Kerja Rumah\'!K3:K202,A13)']]
dashboard.get_range("A10:B10").format = {"fill": grey, "font": {"bold": True}, "horizontal_alignment": "center"}
dashboard.get_range("A10:B13").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}

# Subject summary
dashboard.merge_cells("A16:F16")
dashboard.get_range("A16").values = [["ANALISIS MENGIKUT MATA PELAJARAN"]]
dashboard.get_range("A16:F16").format = {
    "fill": teal, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
subjects = ["Bahasa Melayu", "Bahasa Inggeris", "Matematik", "Sains", "Sejarah", "RBT"]
dashboard.get_range("A17:C23").values = [["Mata Pelajaran", "Jumlah Tugasan", "Selesai"]] + [[s, None, None] for s in subjects]
for row in range(18, 24):
    dashboard.get_range(f"B{row}").formulas = [[f'=COUNTIF(\'Kerja Rumah\'!G3:G202,A{row})']]
    dashboard.get_range(f"C{row}").formulas = [[f'=COUNTIFS(\'Kerja Rumah\'!G3:G202,A{row},\'Kerja Rumah\'!K3:K202,"Selesai")']]
dashboard.get_range("A17:C17").format = {"fill": grey, "font": {"bold": True}, "horizontal_alignment": "center"}
dashboard.get_range("A17:C23").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}

# Parent issues
dashboard.merge_cells("A26:F26")
dashboard.get_range("A26").values = [["ISU UTAMA DARIPADA MAKLUM BALAS IBU BAPA"]]
dashboard.get_range("A26:F26").format = {
    "fill": teal, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
issues = ["Tidak faham arahan", "Topik sukar", "Tiada internet", "Tiada peranti", "Kekangan masa", "Lain-lain"]
dashboard.get_range("A27:B33").values = [["Sebab Kesukaran", "Bilangan"]] + [[i, None] for i in issues]
for row in range(28, 34):
    dashboard.get_range(f"B{row}").formulas = [[f'=COUNTIF(\'Maklum Balas Ibu Bapa\'!K3:K202,A{row})']]
dashboard.get_range("A27:B27").format = {"fill": grey, "font": {"bold": True}, "horizontal_alignment": "center"}
dashboard.get_range("A27:B33").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}

# Intervention alert
dashboard.merge_cells("H10:L10")
dashboard.get_range("H10").values = [["MURID MEMERLUKAN PERHATIAN"]]
dashboard.get_range("H10:L10").format = {
    "fill": orange, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
dashboard.get_range("H11:L15").values = [
    ["Petunjuk", "Tindakan Dicadangkan", "", "", ""],
    ["Kefahaman 1–2", "Bimbingan individu / video penerangan", "", "", ""],
    ["Tidak siap", "Hubungi ibu bapa dan semak kekangan", "", "", ""],
    ["Masa >60 minit", "Ringkaskan tugasan atau pecahkan langkah", "", "", ""],
    ["Tiada internet/peranti", "Sediakan bahan bercetak / mod luar talian", "", "", ""],
]
dashboard.get_range("H11:L11").format = {"fill": grey, "font": {"bold": True}, "horizontal_alignment": "center"}
dashboard.get_range("H11:L15").format.wrap_text = True
dashboard.get_range("H11:L15").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}

# Charts
status_chart = dashboard.charts.add("column", dashboard.get_range("A10:B13"))
status_chart.title_text = "Status Tugasan"
status_chart.has_legend = False
status_chart.set_position("D10", "L24")

issue_chart = dashboard.charts.add("bar", dashboard.get_range("A27:B33"))
issue_chart.title_text = "Punca Kesukaran Murid"
issue_chart.has_legend = False
issue_chart.set_position("D26", "L40")

dashboard.get_range("A:L").format.column_width = 13
dashboard.get_range("A:A").format.column_width = 21
dashboard.get_range("H:L").format.column_width = 17
dashboard.freeze_panes.freeze_rows(3)

# ---------- Guide ----------
guide.merge_cells("A1:H2")
guide.get_range("A1").values = [["PANDUAN PENGGUNAAN SMART HOME LEARNING"]]
guide.get_range("A1:H2").format = {
    "fill": navy, "font": {"bold": True, "color": white, "size": 18},
    "horizontal_alignment": "center", "vertical_alignment": "center"
}
guide.get_range("A4:H4").values = [["LANGKAH", "PENGGUNA", "TINDAKAN", "", "", "", "", ""]]
guide.get_range("A5:H10").values = [
    ["1", "Guru/Pentadbir", "Kemaskini nama murid dan penjaga dalam helaian Senarai Murid.", "", "", "", "", ""],
    ["2", "Guru", "Masukkan tugasan baharu dalam helaian Kerja Rumah. Gunakan senarai pilihan bagi subjek, tahap kesukaran dan status.", "", "", "", "", ""],
    ["3", "Murid", "Siapkan tugasan dan maklumkan kepada guru/ibu bapa.", "", "", "", "", ""],
    ["4", "Ibu Bapa", "Isi satu baris dalam helaian Maklum Balas Ibu Bapa bagi setiap tugasan.", "", "", "", "", ""],
    ["5", "Guru", "Semak komen ibu bapa dan isi ruangan Tindakan Susulan Guru.", "", "", "", "", ""],
    ["6", "Pentadbir", "Buka helaian Dashboard untuk melihat status, isu utama dan tindakan intervensi.", "", "", "", "", ""],
]
guide.get_range("A4:H4").format = {
    "fill": blue, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
guide.get_range("A4:H10").format.wrap_text = True
guide.get_range("A4:H10").format.borders = {
    "top": {"style": "continuous", "color": "#BFBFBF"},
    "bottom": {"style": "continuous", "color": "#BFBFBF"},
    "left": {"style": "continuous", "color": "#BFBFBF"},
    "right": {"style": "continuous", "color": "#BFBFBF"},
}
guide.merge_cells("A12:H12")
guide.get_range("A12").values = [["CARA GUNA SECARA DALAM TALIAN"]]
guide.get_range("A12:H12").format = {
    "fill": teal, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
guide.merge_cells("A13:H17")
guide.get_range("A13").values = [[
    "1. Muat naik fail ini ke OneDrive atau Microsoft Teams.\n"
    "2. Pilih Share dan tetapkan kebenaran Edit kepada guru yang berkaitan.\n"
    "3. Untuk ibu bapa, lebih selamat gunakan Microsoft Forms/Google Forms dan sambungkan respons kepada Excel/Sheets.\n"
    "4. Jangan kongsikan helaian penuh yang mengandungi data semua murid kepada ibu bapa. Sediakan pautan borang sahaja.\n"
    "5. Gunakan ID Murid, bukan maklumat sensitif, apabila berkongsi pautan atau kod akses."
]]
guide.get_range("A13:H17").format = {
    "fill": light_blue, "font": {"color": navy, "size": 11},
    "wrap_text": True, "vertical_alignment": "top",
    "borders": {
        "top": {"style": "continuous", "color": blue},
        "bottom": {"style": "continuous", "color": blue},
        "left": {"style": "continuous", "color": blue},
        "right": {"style": "continuous", "color": blue},
    }
}
guide.merge_cells("A19:H19")
guide.get_range("A19").values = [["CADANGAN SETERUSNYA: MICROSOFT FORMS + EXCEL ONLINE"]]
guide.get_range("A19:H19").format = {
    "fill": orange, "font": {"bold": True, "color": white},
    "horizontal_alignment": "center"
}
guide.merge_cells("A20:H24")
guide.get_range("A20").values = [[
    "Cipta satu Microsoft Form menggunakan tajuk dan medan yang sama seperti helaian Maklum Balas Ibu Bapa. "
    "Respons ibu bapa akan direkodkan secara automatik dalam Excel Online. Dashboard ini kemudian boleh "
    "dihubungkan dengan jadual respons tersebut. Struktur medan telah disediakan untuk memudahkan proses itu."
]]
guide.get_range("A20:H24").format = {
    "fill": light_orange, "wrap_text": True, "vertical_alignment": "top",
    "borders": {
        "top": {"style": "continuous", "color": orange},
        "bottom": {"style": "continuous", "color": orange},
        "left": {"style": "continuous", "color": orange},
        "right": {"style": "continuous", "color": orange},
    }
}
guide.get_range("A:A").format.column_width = 10
guide.get_range("B:B").format.column_width = 18
guide.get_range("C:H").format.column_width = 16

# Export
out_path = "/mnt/data/SMART_HOME_Learning_Dashboard_SK_Long_Anap.xlsx"
SpreadsheetFile.export_xlsx(wb).save(out_path)

# Compact verification
print(wb.inspect({
    "kind": "table",
    "range": "Dashboard!A1:L20",
    "include": "values,formulas",
    "table_max_rows": 20,
    "table_max_cols": 12
}).ndjson)

print(wb.inspect({
    "kind": "match",
    "search_term": "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    "options": {"use_regex": True, "max_results": 100},
    "summary": "formula error scan"
}).ndjson)

print(out_path)
