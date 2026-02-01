# IMPORTANT NOTES
# Please See Line 29 (password server), 149 (material index), 189 (saving directory) sebelum jalankan kode


from plxscripting.easy import *
import pandas as pd
import numpy as np
import os
import re
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import ScatterChart, Series, Reference
from openpyxl.chart.marker import DataPoint
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# Fill merah untuk highlight
red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

# Font
from openpyxl.styles import Font
# buat font bold
bold_font = Font(bold=True)
bold_font_larger = Font(bold=True, size=14)

# ======================
# 1. Connect ke Plaxis
# ======================
s_i, g_i = new_server('localhost', 10000, password='elgaarsiaikramramdani') # Pastikan sama dengan yang di Plaxis

# Dictionary untuk simpan DataFrame tiap phase
phase_results = {}

# ======================
# 2. Loop phases
# ======================



first_index = int(input("Masukkan first phase index: "))
last_index = int(input("Masukkan last phase index: "))+1

# Pilih Data Apa yang Mau Diambil

print("Pilih material:")
print("1 = Slab")
print("2 = Retaining Wall")
print("3 = Tunnel")
choice = input("Masukkan pilihan (1/2/3): ")



# Pile Segment Array
pile_segment_array = []


model_type = 0
pile_length = 0
bagi_rata = 0
pile_segment = 1

if choice == "1":
    material_choice = "slab"

elif choice == "2":
    material_choice = "retainingwall"
    print("Pilih Model Pile")
    print("1 = Embedded Beam")
    print("2 = Plate")
    model_type = int(input("Model Type: "))

    # Bending Moment Segmentation for Rebar Optimization & Segmentasi Hasil
    print("Jumlah Segmentasi Pile")
    pile_segment = int(input("N Pile Segment : "))
    bagi_rata = input("Bagi rata panjang segmen? (y/n) :")
    if bagi_rata == "n":
        print("Input panjang tiap segmen dari top dalam meter")
        pile_segment_array.append(0)
        for i in range(pile_segment):
            pile_segment_n = float(input(f"Segmen {i+1} :"))
            pile_segment_array.append(pile_segment_n)
            # Hasilnya masih dalam bentuk [0,6,12], perlu dikonversi berdasarkan elevasi di bawahnya
            
    

elif choice == "3":
    material_choice = "tunnel"
    print("Pilih sembarang X coordinate diantara kedua tunnel")
    x_at_center = int(input("x ="))
        #print("Tunnel Kiri / Kanan:")
        #print("1 = Kiri")
        #print("2 = Kanan")
        #print("3 = Both")
        #choice_2 = input("Masukkan pilihan (1/2/3): ")


file_title = "Plaxis Result Summary_" + input("Input your excel file title here: ") + ".xlsx"



# Mulai interasi tiap fase untuk mencari max & min
for phase_index, phase in enumerate(g_i.Phases[first_index:last_index]):

    if model_type == 1:
        # Ambil hasil node
        material_id = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.MaterialIndex, "node")
        element_id = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.ElementID, "node")
        localnumber_id = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.LocalNumber, "node")

        x_coor = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.X, "node")
        y_coor = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.Y, "node")

        bending_moments = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.M2D, "node")
        shear_forces = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.Q2D, "node")  
        axial_forces = g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.Nx2D, "node")

        disp_x = np.array(g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.Ux, "node")) * 1000
        disp_y = np.array(g_i.getresults(phase, g_i.ResultTypes.EmbeddedBeam.Uy, "node")) * 1000

    else:
        # Ambil hasil node
        material_id = g_i.getresults(phase, g_i.ResultTypes.Plate.MaterialIndex, "node")
        element_id = g_i.getresults(phase, g_i.ResultTypes.Plate.ElementID, "node")
        localnumber_id = g_i.getresults(phase, g_i.ResultTypes.Plate.LocalNumber, "node")

        x_coor = g_i.getresults(phase, g_i.ResultTypes.Plate.X, "node")
        y_coor = g_i.getresults(phase, g_i.ResultTypes.Plate.Y, "node")

        bending_moments = g_i.getresults(phase, g_i.ResultTypes.Plate.M2D, "node")
        shear_forces = g_i.getresults(phase, g_i.ResultTypes.Plate.Q2D, "node")  
        axial_forces = g_i.getresults(phase, g_i.ResultTypes.Plate.Nx2D, "node")

        disp_x = np.array(g_i.getresults(phase, g_i.ResultTypes.Plate.Ux, "node")) * 1000
        disp_y = np.array(g_i.getresults(phase, g_i.ResultTypes.Plate.Uy, "node")) * 1000


    # Buat DataFrame
    df = pd.DataFrame({
        "Material ID": material_id,
        "Element ID": element_id,
        "Local Number": localnumber_id,
        "X": x_coor,
        "Y": y_coor,
        "ux (mm)": disp_x,
        "uy (mm)": disp_y,
        "M (kNm)": bending_moments,
        "V (kN)": shear_forces,
        "P (kN)": axial_forces,
    })

    # Pilih material
    if material_choice == "slab":
        selected_materials = [36] # Edit Material Here, pastikan indeks material sesuai
    elif material_choice == "retainingwall": # Cara tahu index materials, di input plaxis ketik echo materials
        selected_materials = [36]
    elif material_choice == "tunnel":
        selected_materials = [21]
    else:
        selected_materials = None

    # Filter df based on selected material
    df = df[df["Material ID"].isin(selected_materials)]

    phase_results[str(phase.Identification)] = df


# Setelah didapat Y coordinate dari pile, pile segment array bisa diadjust
pile_segment_array_2 = pile_segment_array # [0,6,12]
pile_length = df["Y"].min()-df["Y"].max() # Contoh hasil : -15 m
if bagi_rata == "n": # pile segment array diadjust berdasarkan elevasi
    for i in range(pile_segment+1):
        pile_segment_array_2[i] = -pile_segment_array_2[i] + df["Y"].max()
else:
    pile_segment_array_2 = []
    pile_segment_array = []
    for i in range(pile_segment+1):
        pile_segment_array_2.append(i/pile_segment*pile_length)
        pile_segment_array.append(-pile_segment_array_2[i])
# Kedua hasil if dan else di atas harusnya sama


# Pembuatan Segment Title Array
segment_title_array = []
for i in range(pile_segment):
    segment_title_array.append(f"Segment {i+1} ({round(pile_segment_array[i],2)} m - {round(pile_segment_array[i+1],2)} m)")


# ======================
# 3. Simpan Excel dengan Summary
# ======================
save_dir = r"C:\Working File\My Works\Plaxis Analysis\250829_ENT 6 Analysis CBP Box Culvert Crossing Part 2\Excel Summary" # Masukkan Saving Directory Here

excel_path = os.path.join(save_dir, file_title)
print("File Excel akan disimpan di:", excel_path)

def clean_sheet_name(name):
    name = re.sub(r'[:\\/?*\[\]]', '', name)
    return name[:31]

rekap_data = [] # Ini fungsinya merekap data max dan min dari tiap fase, tiap wall kanan kiri dan tiap segmen kemudian jadi dictionary

with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:

    for idx, (phase_name, df) in enumerate(phase_results.items(), start=1):

        # Iterasi berdasarkan jumlah pile segment yang ingin dioptimasi disini
        for j in range(pile_segment):
            

            # Naming Tiap Fase
            safe_name = clean_sheet_name(str(phase_name))
            safe_name_with_index = f"{idx}. {safe_name}"
            df.to_excel(writer, sheet_name=safe_name_with_index[:31], index=False)

            # ======================
            # 4. Buat Summary Horizontal per Wall
            # ======================
            wb = writer.book
            ws = wb[safe_name_with_index[:31]]

            start_col = df.shape[1] + 2  # start setelah data Plaxis + 1 kolom kosong
            start_row = 2  # sejajar header Plaxis
            start_row_table = 7

            # Cek Mau Berapa Jumlah Retaining Wall, 1  aja atau 2 Kiri Kanan
            unique_x = df["X"].unique()
            max_x = 0
            min_x = 0

            if len(unique_x) == 1:
                walls = ["Retaining Wall"]
                wall_groups = {"Retaining Wall": df}
                walls_x_coordinate = unique_x
                material_id_unique = df[df["X"] == unique_x ]["Material ID"].unique()
                
                walls_material_id = material_id_unique

            else:
                if choice == "2": # User memilih retaining wall, berarti nilai x selalu sama dalam 1 tunnel
                    max_x = df["X"].max()
                    min_x = df["X"].min()
                    walls = ["Left Wall", "Right Wall"]
                elif choice == "3":  # User memilih tunnel, berarti nilai x berbeda-beda dalam 1 tunnel, perlu menentukan titik tengah sebagai acuan
                    max_x = x_at_center
                    min_x = max_x
                    walls = ["Left Tunnel", "Right Tunnel"]


                wall_groups = {
                    walls[0]: df[df["X"] < max_x], # Contoh: Data yang punya x = -4.2 m pasti < dari 4.2 m
                    walls[1]: df[df["X"] > min_x]
                }
                # Wall group ini fungsinya untuk grouping nilai-nilai dari wall kanan dan wall kiri
                
                walls_x_coordinate = [min_x, max_x]
                
                # Material ID pada X = max_x
                if choice == "2":
                    mat_at_max = df[df["X"] == max_x]["Material ID"].unique()
                elif choice == "3":
                    mat_at_max = df[df["X"] > max_x]["Material ID"].unique()

                # Material ID pada X = min_x
                if choice == "2":
                    mat_at_min = df[df["X"] == min_x]["Material ID"].unique()
                elif choice == "3":
                    mat_at_min = df[df["X"] < min_x]["Material ID"].unique()
                walls_material_id = [mat_at_min, mat_at_max]


                walls_material_id = [int(a[0]) for a in walls_material_id]

                # Misal walls_material_id = [17, 8]
                wall_names = [str(g_i.Materials[mat_id].Name) for mat_id in walls_material_id]

            # Tulis header summary
            col = start_col

            i = 0
            spacing_2 = 20

            # Penamaan Segment Title
            for wall in walls:
                # Penulisan Header-Header buat Value Max / Min Disini
                segment_title = segment_title_array[j]
                if pile_segment != 1:
                    if wall != "Right Wall":
                        ws.cell(row=start_row-1 + j*spacing_2, column=col, value= segment_title).font = bold_font_larger
                ws.cell(row=start_row + j*spacing_2, column=col, value=wall).font = bold_font
                ws.cell(row=start_row+1 + j*spacing_2, column=col, value="Material")
                ws.cell(row=start_row+1 + j*spacing_2, column=col+1, value=wall_names[i])
                ws.cell(row=start_row+2 + j*spacing_2, column=col, value="X Coordinate")
                ws.cell(row=start_row+3 + j*spacing_2, column=col, value="Y Coordinate Top")
                ws.cell(row=start_row+4 + j*spacing_2, column=col, value="Y Coordinate Bot")

                ws.cell(row=start_row+2 + j*spacing_2, column=col+1, value=walls_x_coordinate[i])
                ws.cell(row=start_row+3 + j*spacing_2, column=col+1, value=pile_segment_array_2[j])
                ws.cell(row=start_row+4 + j*spacing_2, column=col+1, value=pile_segment_array_2[j+1])
                ws.cell(row=start_row+start_row_table + j*spacing_2, column=col, value="Parameter").font = bold_font
                ws.cell(row=start_row+start_row_table + j*spacing_2, column=col+1, value="Max").font = bold_font
                ws.cell(row=start_row+start_row_table + j*spacing_2, column=col+2, value="Min").font = bold_font
                col += 4
                i += 1


            # Tulis data summary per parameter
            parameters = ["ux (mm)", "uy (mm)", "M (kNm)", "V (kN)", "P (kN)"] # Ini kalau strut diutak atik lagi parameternya
            lp = len(parameters)
            for i, param in enumerate(parameters):
                row = start_row + start_row_table + 1 + i + j*spacing_2
                col = start_col

                # Bagian ini ngisi value max tiap-tiap segmen dari data
                for wall in walls: # Walls itu isinya semacam ["Right Wall", "Left Wall"]
                    wall_df = wall_groups[wall] # Wall df ini data frame ya, bukan dictionary

                    ws.cell(row=row, column=col, value=param).font = bold_font

                    # Tepatnya di bagian ini

                    # Ini filter dulu berdasarkan panjang segmen
                    if pile_segment != 1:
                        seg_start = pile_segment_array_2[j]
                        seg_end = pile_segment_array_2[j + 1]

                        # filter df sesuai range
                        wall_df = wall_df[(wall_df["Y"] < seg_start) & (wall_df["Y"] >= seg_end)]

                    # Ini cari nilai min & max
                    value_max = wall_df[param].max()
                    value_min = wall_df[param].min()


                    ws.cell(row=row, column=col+1, value=value_max)
                    ws.cell(row=row, column=col+2, value=value_min)
                    col += 4

                    # Tambah ke rekap_data

                    rekap_data.append({
                        "Phase": safe_name_with_index,
                        "Wall": wall,
                        "Segment" : j+1,
                        "Parameter": param,
                        "Max": value_max,
                        "Min": value_min
                    })
                    # Semua data max dan min dari tiap fase, wall dan segmen direkap disini
        

#-------------------------------------------------------------------------------
# INI LOOP NYA BEDA LAGI

# Buat sheet baru
# Buat sheet baru
ws = wb.create_sheet("Rekap_MaxMin")

# ======================
# 2. Buat DataFrame dari list rekap_data
# ======================


df_rekap = pd.DataFrame(rekap_data) # Ini dibuat df_rekap tujuannya buat mempermudah pengolahan data

phase_at_max_array = []
# ======================
# 4. Buat tabel per wall
# ======================
walls = df_rekap["Wall"].unique()
#------------------------------------


start_col_2 = 2  # kolom awal untuk tabel
counting = 0
phase_at_max_array_total = []
phase_at_min_array_total = []

for j in range(pile_segment):

    # Seleksi dari pile segmen dulu
    pile_segment_df = df_rekap[df_rekap["Segment"]==j+1]

    phase_at_max_array = []
    phase_at_min_array = []
    
    # Seleksi dari wall (kanan atau kiri)
    for wall in walls: # Iterasi nilai dari rekap data untuk wall tertentu
        wall_df_2 = pile_segment_df[pile_segment_df["Wall"]==wall] # Dikasih nama 2 biar ga rancu sama variabel wall_df code di atasnya
        
        # 1. Bikin Summary Max / Min tiap Fase
        # Kolom header untuk parameter
        parameters = wall_df_2["Parameter"].unique()
        param_names = []  # nama tanpa unit
        param_units = []  # unit
        for param in parameters:
            if "(" in param and ")" in param:
                name = param.split("(")[0].strip()  # ambil nama sebelum (
                unit = param.split("(")[1].replace(")", "").strip()  # ambil unit di dalam ()
            else:
                name = param
                unit = ""
            param_names.append(name)
            param_units.append(unit)
        
        # Buat header Max/Min
        header = []
        units = []
        for name, unit in zip(param_names, param_units):
            header.append(f"{name} Max")
            header.append(f"{name} Min")
            units.append(unit)
            units.append(unit)
        
        # Tulis header wall
        spacing = 20 + last_index - first_index # Ini spacing row berdasarkan jumlah segmen
        if pile_segment != 1:
            if wall != "Right Wall":
                ws.cell(row=1+j*spacing, column=start_col_2-1, value= segment_title_array[j]).font = bold_font_larger
        
        ws.cell(row=2+j*spacing, column=start_col_2-1, value=wall).font = bold_font
        
        # Baris 3 = nama parameter + Max/Min
        for i, col_name in enumerate(header, start=start_col_2):
            ws.cell(row=3+j*spacing, column=i, value=col_name).font = bold_font
        
        # Baris 4 = unit
        for i, unit_name in enumerate(units, start=start_col_2):
            ws.cell(row=4+j*spacing, column=i, value=unit_name).font = bold_font
        
        # Tulis data fase mulai dari baris 5
        phases = wall_df_2["Phase"].unique()
        for r_idx, phase in enumerate(phases, start=5):
            # Ini isi title tiap phase
            ws.cell(row=r_idx+j*spacing, column=start_col_2-1, value=phase).font = bold_font

            # Ini seleksi lagi dengan phase spesifik
            row_phase_df = wall_df_2[wall_df_2["Phase"]==phase]

            col_idx = start_col_2
            for param in parameters:

                val_max = row_phase_df[row_phase_df["Parameter"]==param]["Max"].values[0]
                val_min = row_phase_df[row_phase_df["Parameter"]==param]["Min"].values[0]
                ws.cell(row=r_idx+j*spacing, column=col_idx, value=val_max)
                ws.cell(row=r_idx+j*spacing, column=col_idx+1, value=val_min)
                col_idx += 2
        
        # 2. Cari Nilai Max & Min untuk Semua Fase
        wall_start_col = start_col_2  # simpan posisi awal wall

        # ... tulis header, unit, data fase ...
        # Setelah selesai tulis data fase:
        last_data_row = 4 + len(phases)  # baris terakhir data fase

        # Judul
        ws.cell(row=last_data_row+1+j*spacing, column=wall_start_col-1, value="Max / Min Value").font = bold_font



        # Hitung Max/Min Value (Ini untuk munculin hasil rekap summary total)
        for col_offset in range(10):
            index_parameter = 0
            if col_offset % 2 == 0:  # kalau genap
                index_parameter = col_offset // 2
            else:  # kalau ganjil
                index_parameter = (col_offset - 1) // 2

            col_idx = wall_start_col + col_offset  # pakai posisi wall awal

            # Ini cari nilai max dan min nya purely dari data yang sudah di print out di excel aja (dari first row to last row)
            
            vals = [ws.cell(row=r, column=col_idx).value for r in range(5+j*spacing, last_data_row+1+j*spacing)]

            if "Max" in header[col_offset]:
                max_val = max(vals)
                ws.cell(row=last_data_row+1+j*spacing, column=col_idx, value=max_val)

                # Mencari pada fase apa ketika max
                max_idx = vals.index(max_val)
                phase_at_max = phases[max_idx]
                phase_at_max_array.append({
                                            "Phase": phase_at_max,
                                            "Parameter" : parameters[index_parameter],
                                            "Max": float(max_val),
                                            "Wall": wall
                                        })
                # Phase at max array ini fungsinya buat compile nilai-nilai max dan min dan fase yang berkaitan

            elif "Min" in header[col_offset]:
                min_val = min(vals)
                ws.cell(row=last_data_row+1+j*spacing, column=col_idx, value=min_val)

                # Mencari pada fase apa ketika min
                min_idx = vals.index(min_val)
                phase_at_min = phases[min_idx]
                phase_at_min_array.append({
                                            "Phase": phase_at_min,
                                            "Min": float(min_val),
                                            "Parameter" : parameters[index_parameter],
                                            "Wall": wall
                                        })


        df_phase_at_max_segment = pd.DataFrame(phase_at_max_array)
        df_phase_at_min_segment = pd.DataFrame(phase_at_min_array)

        # Ini untuk bikin largest absolute value column
        for col_offset in range(lp): # Angka 5 ini nanti kalau di bagian strut perlu diganti nilainya karena jumlah parameternya bukan 5
            col_idx = wall_start_col + col_offset*2  # pakai posisi wall awal

            # Ambil nilai Max dan Min dari row Max/Min Value
            val_max = ws.cell(row=last_data_row+1+j*spacing, column=col_idx).value
            val_min = ws.cell(row=last_data_row+1+j*spacing, column=col_idx+1).value
            
            # Ambil absolute dari kedua nilai
            largest_abs = max(abs(val_max), abs(val_min))
            
            # Judul
            ws.cell(row=last_data_row+2+j*spacing, column=wall_start_col-1, value="Largest Absolute Value").font = bold_font
            
            # Tulis di row bawahnya
            ws.cell(row=last_data_row+2+j*spacing, column=col_idx, value=largest_abs)




        # 3. Bikin Rekap Max Min untuk All Fase

        col_idx_2 = 1
        row_idx_2 = last_data_row + j*spacing + 5
        
        # Judul

        ws.cell(row=row_idx_2, column=1, value="Rekap Data").font = bold_font_larger # "Tulisan Rekap"
        # Tulis header wall / Tunnel (Right Wall / Left Wall)
        ws.cell(row=row_idx_2+1, column=wall_start_col-1-counting*5, value=wall).font = bold_font
        # Tulis Max, Phase Max, Min, Phase Min
        ws.cell(row=row_idx_2+2, column=wall_start_col-1-counting*5+1, value="Max").font = bold_font
        ws.cell(row=row_idx_2+2, column=wall_start_col-1-counting*5+2, value="Phase at Max").font = bold_font
        ws.cell(row=row_idx_2+2, column=wall_start_col-1-counting*5+3, value="Min").font = bold_font
        ws.cell(row=row_idx_2+2, column=wall_start_col-1-counting*5+4, value="Phase at Min").font = bold_font
        
        # Tulis Nama Parameter & Hasil
        for i in range(lp):
            ws.cell(row=row_idx_2+3+i, column=wall_start_col-1-counting*5, value=parameters[i]).font = bold_font
            id_rekap = i

            max_val_at_phase = df_phase_at_max_segment[(df_phase_at_max_segment["Parameter"] == parameters[i]) & (df_phase_at_max_segment["Wall"] == wall)]["Max"].max()
            min_val_at_phase = df_phase_at_min_segment[(df_phase_at_min_segment["Parameter"] == parameters[i]) & (df_phase_at_min_segment["Wall"] == wall)]["Min"].min()
            
            # Ini kode buat dapetin phase at max
            # ambil baris yang sesuai parameter & wall
            subset_2 = df_phase_at_max_segment[
                (df_phase_at_max_segment["Parameter"] == parameters[i]) & 
                (df_phase_at_max_segment["Wall"] == wall)
            ]
            # cari baris yang nilai "Max" sama dengan value_max
            row = subset_2.loc[subset_2["Max"].idxmax()]
            # ambil Phase yang sesuai
            phase_at_max_segment = row["Phase"]

            # Ini kode buat dapetin phase at min
            # ambil baris yang sesuai parameter & wall
            subset_2 = df_phase_at_min_segment[
                (df_phase_at_min_segment["Parameter"] == parameters[i]) & 
                (df_phase_at_min_segment["Wall"] == wall)
            ]
            # cari baris yang nilai "Min" sama dengan value_min
            row = subset_2.loc[subset_2["Min"].idxmin()]
            # ambil Phase yang sesuai
            phase_at_min_segment = row["Phase"]
            
            
            ws.cell(row=row_idx_2+3+i, column=wall_start_col-1-counting*5+1, value=max_val_at_phase) # Nilai max
            ws.cell(row=row_idx_2+3+i, column=wall_start_col-1-counting*5+2, value=phase_at_max_segment) # Fase saat max
            ws.cell(row=row_idx_2+3+i, column=wall_start_col-1-counting*5+3, value=min_val_at_phase) # Nilai min
            ws.cell(row=row_idx_2+3+i, column=wall_start_col-1-counting*5+4, value=phase_at_min_segment) # Fase saat min

        # Geser start_col untuk wall berikutnya +2 kolom kosong
        start_col_2 += 10 + 2 # Lokasi Kolom untuk Judul-Judul minus 1 dari ini
        counting += 1

    start_col_2 = 2 # Dibalikin ke awal biar ga kesamping lagi si segmen selanjutnya
    counting = 0 # Dibalikin ke awal biar ga kesamping lagi si segmen selanjutnya
    phase_at_max_array_total.extend(phase_at_max_array) # Ini buat rekap final
    phase_at_min_array_total.extend(phase_at_min_array) # Ini buat rekap final


wb.save(excel_path)


# ======================
# 3. REKAP DATA FINAL
# ======================

if pile_segment != 1:
    start_row_2 = (20 + last_index - first_index)*pile_segment
    start_col_3 = 2

    # Convert Dict Phase at max & min to df
    df_phase_at_max = pd.DataFrame(phase_at_max_array_total)
    df_phase_at_min = pd.DataFrame(phase_at_min_array_total)

    # Judul
    counting = 0
    for wall in walls:
        ws.cell(row=start_row_2, column=1, value="Rekap Data Final").font = bold_font_larger # "Tulisan Rekap"
        # Tulis header wall / Tunnel (Right Wall / Left Wall)
        ws.cell(row=start_row_2+1, column=start_col_3-1-counting*5, value=wall).font = bold_font
        # Tulis Max, Phase Max, Min, Phase Min
        ws.cell(row=start_row_2+2, column=start_col_3-counting*5, value="Max").font = bold_font
        ws.cell(row=start_row_2+2, column=start_col_3-counting*5+1, value="Phase at Max").font = bold_font
        ws.cell(row=start_row_2+2, column=start_col_3-counting*5+2, value="Min").font = bold_font
        ws.cell(row=start_row_2+2, column=start_col_3-counting*5+3, value="Phase at Min").font = bold_font

        # Tulis Nama Parameter & Hasil
        for i in range(lp):
            ws.cell(row=start_row_2+3+i, column=start_col_3-1-counting*5, value=parameters[i]).font = bold_font
            id_rekap = counting*10 + i*2

            value_max = df_phase_at_max[(df_phase_at_max["Parameter"] == parameters[i]) & (df_phase_at_max["Wall"] == wall)]["Max"].max()
            
            # Ini kode buat dapetin phase at max
            # ambil baris yang sesuai parameter & wall
            subset = df_phase_at_max[
                (df_phase_at_max["Parameter"] == parameters[i]) & 
                (df_phase_at_max["Wall"] == wall)
            ]
            
            # cari baris yang nilai "Max" sama dengan value_max
            row = subset.loc[subset["Max"].idxmax()]
            # ambil Phase yang sesuai
            phase_at_max = row["Phase"]

            value_min = df_phase_at_min[(df_phase_at_min["Parameter"] == parameters[i]) & (df_phase_at_min["Wall"] == wall)]["Min"].min()
            
            # Ini kode buat dapetin phase at min
            # ambil baris yang sesuai parameter & wall
            subset = df_phase_at_min[
                (df_phase_at_min["Parameter"] == parameters[i]) & 
                (df_phase_at_min["Wall"] == wall)
            ]
            # cari baris yang nilai "Min" sama dengan value_min
            row = subset.loc[subset["Min"].idxmin()]
            # ambil Phase yang sesuai
            phase_at_min = row["Phase"]

            ws.cell(row=start_row_2+3+i, column=start_col_3-counting*5, value=value_max)
            ws.cell(row=start_row_2+3+i, column=start_col_3-counting*5+1, value=phase_at_max)
            ws.cell(row=start_row_2+3+i, column=start_col_3-counting*5+2, value=value_min)
            ws.cell(row=start_row_2+3+i, column=start_col_3-counting*5+3, value=phase_at_min)


        # Geser start_col untuk wall berikutnya +2 kolom kosong
        start_col_3 += 10 + 2 # Lokasi Kolom untuk Judul-Judul minus 1 dari ini
        counting += 1

# ======================
# 6. Simpan workbook
# ======================
wb.save(excel_path)

# Buka file otomatis
os.startfile(excel_path)
print("Excel selesai dibuat:", excel_path)


