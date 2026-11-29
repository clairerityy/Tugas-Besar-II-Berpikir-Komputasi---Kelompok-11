#Program Mencari ISPU
#Mencari nilai ISPU berdasarkan 7 parameter pencemar udara

#KAMUS
#daftar_parameter: array string
#tabel_ispu: array dari array dari array bil. bulat dan riil
#nilai_ispu_mingguan: array bil. bulat
#waktu: array bil. bulat
#parameter_dihitung: array string
#konsentrasi_parameter: array bil. riil
#nilai_ispu_parameter: array bil. bulat
#desktop_path, lokasi_grafik: string
#opsi, input_parameter, kategori: string
#konsentrasi: bil. riil
#nilai_ispu, nilai_ispu_resmi, jumlah_ispu: int
#avg: bil. riil
#day, i, x: int

#INISIALISASI
import openpyxl
import os
import matplotlib.pyplot as plt

#Format tabel = [Xb, Xa, Ib, Ia]
tabel_ispu = [[[0, 50, 0, 50], [51, 150, 51, 100], [151, 350, 101, 200], [351, 420, 201, 300], [421, 500, 301, 500]], #kolom PM10
               
               [[0, 15.5, 0, 50], [15.6, 55.4, 51, 100], [55.5, 150.4, 101, 200], [150.5, 250.4, 201, 300], [250.5, 500, 301, 500]], #kolom PM2.5
               
               [[0, 52, 0, 50], [53, 180, 51, 100], [181, 400, 101, 200], [401, 800, 201, 300], [801, 1200, 301,500]], #kolom SO2
               
               [[0, 4000, 0, 50], [4001,8000, 51, 100], [8001, 15000, 101, 200], [15001, 30000, 201, 300], [30001, 45000, 301, 500]], #kolom CO
               
               [[0, 120, 0, 50], [121, 235, 51, 100], [236, 400, 101, 200], [401, 800, 201, 300], [801, 1000, 301, 500]], #kolom O3
               
               [[0, 80, 0, 50], [81, 200, 51, 100], [201, 1130, 101, 200], [1131, 2260, 201, 300], [2261, 3000, 301, 500]], #kolom NO2
               
               [[0, 45, 0, 50], [46, 100, 51, 100], [101, 215, 101, 200], [216, 432, 201, 300], [433, 648, 301, 500]] #kolom HC
               ]
daftar_parameter = ['PM10', 'PM2.5', 'SO2', 'CO', 'O3', 'NO2', 'HC']

nilai_ispu_mingguan = []
waktu = []
jumlah_ispu = 0
hasil_per_hari = []

desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop', 'Daftar Nilai ISPU.xlsx')

if os.path.exists(desktop_path):
    file_excel = openpyxl.load_workbook(desktop_path)
    if 'Nilai ISPU' in file_excel.sheetnames:
        sheet = file_excel['Nilai ISPU']
    else:
        sheet = file_excel.create_sheet('Nilai ISPU')
else:
    file_excel = openpyxl.Workbook()
    sheet = file_excel.active
    sheet.title = 'Nilai ISPU'

#header hanya dibuat satu kali di file excel
if sheet['A1'].value != 'Hari':
    sheet['A1'] = 'Hari'
    sheet['B1'] = 'ISPU'
    sheet['C1'] = 'Pencemar Kritis'
    sheet['D1'] = 'Kategori'

#SUBPROGRAM
def parameter_belum_dihitung (parameter_dihitung, daftar_parameter):
        print('\nPARAMETER YANG BELUM DIHITUNG:')
        indeks = 0
        #parameter yang belum dihitung
        while indeks < 7:
            if daftar_parameter[indeks] not in parameter_dihitung:
                print(daftar_parameter[indeks])
            indeks = indeks + 1

def indeks_parameter(input_parameter, daftar_parameter):
        indeks = 0 #mencari indeks parameter dari daftar_parameter
        while indeks < 7 and daftar_parameter[indeks] != input_parameter:
            indeks = indeks + 1
        return indeks

#menghitung nilai ISPU berdasarkan konsentrasi
def hitung_ispu(tabel_ispu, konsentrasi, parameter_indeks):
    indeks_batas = 0
    batas_ditemukan = False
    #mencari rentang konsentrasi yang sesuai berdasarkan input parameter
    while indeks_batas < 5 and batas_ditemukan == False:
        batas = tabel_ispu[parameter_indeks][indeks_batas]

        if batas[0] <= konsentrasi and konsentrasi <= batas[1]:
            #rumus matematis mencari ispu
            nilai_ispu = ((batas[3] - batas[2]) / (batas[1] - batas[0])) * (konsentrasi - batas[0]) + batas[2]
            nilai_ispu = int(nilai_ispu + 0.5) #pembulatan nilai ispu
            batas_ditemukan = True
        else:
            indeks_batas = indeks_batas + 1

    if batas_ditemukan == True:
        return nilai_ispu
    else:
        return -999 #angka untuk kondisi yang false

#mencari parameter pencemar kritis
def parameter_pencemar_kritis(nilai_ispu_parameter):
    indeks_dominan = 0
    indeks = 1
    while indeks < 7:
        if nilai_ispu_parameter[indeks] > nilai_ispu_parameter[indeks_dominan]:
            indeks_dominan = indeks
        indeks = indeks + 1
    return indeks_dominan

#penentuan kategori kualitas udara
def kategori_ispu(nilai_ispu_resmi):
    if nilai_ispu_resmi <= 50:
        kategori = 'Baik'
    elif nilai_ispu_resmi <= 100:
        kategori = 'Sedang'
    elif nilai_ispu_resmi <= 200:
        kategori = 'Tidak Sehat'
    elif nilai_ispu_resmi <= 300:
        kategori = 'Sangat Tidak Sehat'
    else:
        kategori = 'Berbahaya'
    return kategori

#ALGORITMA
#pilihan untuk input data dahulu atau olah data
opsi = input('Apakah anda ingin menginput atau mengolah data (input/olah)? ').upper()

#pilihan input
if opsi == 'INPUT':
    #perhitungan ispu setiap parameter
    day = int(input('Perhitungan untuk berapa hari? '))
    for i in range(day):
        print(f'\n-HARI KE-{i+1}-')

        #Penyimpanan sementara hasil setiap parameter yang diukur
        parameter_dihitung = [] #7 pararameter
        konsentrasi_parameter = [] #nilai konsentrasi parameter pencemar
        nilai_ispu_parameter = [] #ispu setiap parameterN

        while len(parameter_dihitung) < 7:
            #penginputan parameter
            parameter_belum_dihitung(parameter_dihitung, daftar_parameter)
            input_parameter = input('\nMasukkan parameter yang ingin diukur: ').upper()

            parameter_indeks = indeks_parameter(input_parameter, daftar_parameter) #untuk mempersingkat

            #cek apakah parameter di dalam daftar_parameter
            if parameter_indeks == 7:
                print('\n!! PARAMETER TIDAK DIKENAL !!\n'
                    'Silakan ulangi penginputan parameter.\n')
        
            #cek apabila input parameter dimasukkan 2x
            elif input_parameter in parameter_dihitung:
                print('\n!! PARAMETER SUDAH DIHITUNG !!\n' \
                'Silakan ulangi penginputan parameter.\n')
            else:
                #mencari input sesuai
                konsentrasi_true = False
                while konsentrasi_true == False:
                    try:
                        konsentrasi = float(input(f'Masukkan konsentrasi {input_parameter} (μ/m3 ): '))
                        if konsentrasi < 0:
                            print('\nKonsentrasi tidak boleh negatif.')#nilai konsentrasi tidak sama dengan nol
                        else:
                            konsentrasi = float(konsentrasi) #konversi bentuk data menjadi float
                            #penyimpanan hasil rentang pada array sebelumnya
                            nilai_ispu = hitung_ispu(tabel_ispu, konsentrasi, parameter_indeks)

                            if nilai_ispu != -999:
                                parameter_dihitung.append(input_parameter)
                                konsentrasi_parameter.append(konsentrasi)
                                nilai_ispu_parameter.append(nilai_ispu)
                                konsentrasi_true = True
                            else:
                                print('\nKonsentrasi di luar rentang nilai')
                    except ValueError or NameError:
                        print('\nKonsentrasi harus dalam angka') #kosentrasi tidak boleh berupa string     

        #mencari parameter pencemar kritis
        pencemar_kritis = parameter_pencemar_kritis(nilai_ispu_parameter)
        nilai_ispu_resmi = nilai_ispu_parameter[pencemar_kritis]
        
        #menyimpn waktu dan nilai ispu
        waktu.append(sheet.max_row+1)
        nilai_ispu_mingguan.append(nilai_ispu_resmi)

        #hasil akhir per hari
        print('\n\nHasil Perhitungan ISPU\n')
        print(f'ISPU: {nilai_ispu_resmi}')
        print(f'Parameter pencemar kritis: {parameter_dihitung[pencemar_kritis]}')
        print(f'Kategori kualitas udara: {kategori_ispu(nilai_ispu_resmi)}')

        #menyimpan hasil perhitungan per hari untuk file txt
        hasil_per_hari.append([i+1, nilai_ispu_resmi, parameter_dihitung[pencemar_kritis], kategori_ispu(nilai_ispu_resmi)])

        #sheet.append(["ISPU", "Pencemar Kritis", "Kategori"])
        sheet.append([sheet.max_row, nilai_ispu_resmi, parameter_dihitung[pencemar_kritis], kategori_ispu(nilai_ispu_resmi)])

        #save dan buka file excel
        file_excel.save(desktop_path)
    os.startfile(desktop_path)

#pilihan olah
elif opsi == 'OLAH':
    #mengambil data ISPU dari excel
    for baris in sheet.iter_rows(min_row=2, values_only=True):
        if baris[0] != None and baris[1] != None:
            waktu.append(baris[0])
            nilai_ispu_mingguan.append(baris[1])
    if len(nilai_ispu_mingguan) > 0:
        #grafik ISPU
        plt.plot(waktu, nilai_ispu_mingguan, marker='o', label='Nilai ISPU')
        plt.title('Grafik ISPU terhadap Waktu')
        plt.xlabel('Waktu (Hari)')
        plt.ylabel('Nilai ISPU')
        plt.legend()
        plt.grid()
        lokasi_grafik = os.path.join(os.path.expanduser('~'), 'Desktop', 'Grafik ISPU.png')
        plt.savefig(lokasi_grafik)
        plt.show()
        print('\nGrafik berhasil disimpan di Desktop.')
    else:
        print('\nBelum terdapat data ISPU untuk diolah.')
    
#perintah selain input dan olah
else:
    print('Perintah tidak dikenal.')

#hitung nilai rata-rata
if len(nilai_ispu_mingguan) > 0: #data ispu harus ada sebelum menghitung
    for x in nilai_ispu_mingguan:
        jumlah_ispu = jumlah_ispu + x
    avg = jumlah_ispu / len(nilai_ispu_mingguan)
    
    #output untuk i hari
    print('\n\nRata-rata ISPU')
    print(f'Rata-rata: {avg}')
else:
    print('\nBelum ada data ISPU untuk dihitung')

#hasil disimpan juga di file txt
file_txt = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Hasil Perhitungan ISPU.txt')
file = open(file_txt, 'w')
for u in hasil_per_hari:
    file.write(f'HARI KE-{u[0]}\n')
    file.write('Hasil Perhitungan ISPU\n\n')
    file.write(f'ISPU: {u[1]}\n')
    file.write(f'Parameter pencemar kritis: {u[2]}\n')
    file.write(f'Kategori kualitas udara: {u[3]}\n')

file.write('\n\nRata-rata ISPU\n')
if len(nilai_ispu_mingguan) > 0: #data ispu harus ada sebelum menghitung
    file.write(f'Rata-rata: {avg}')
else:
    file.write('\nBelum ada data ISPU untuk dihitung')
file.close()