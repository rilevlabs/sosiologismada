/* ===========================================================
   JURNAL MENGAJAR GURU — SCRIPT UTAMA
   Tidak memerlukan backend. Data disimpan di Local Storage.
   =========================================================== */

/* ---------- KONSTANTA ---------- */
const STORAGE_KEY = 'jurnalGuruData_v1';
const HARI_ID = ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
const STATUS_LABEL = {H:'Hadir', S:'Sakit', I:'Izin', A:'Alpha', D:'Dispensasi'};
const STATUS_LIST = ['H','S','I','A','D'];

/* ====== KONFIGURASI GOOGLE APPS SCRIPT ======
   Ganti URL di bawah ini dengan URL Web App hasil deploy Apps Script Anda
   (lihat CARA_DEPLOY.md). Harus diakhiri dengan /exec */
const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbwowuWhwpZOoIZRw2qMA4PXXEw_wsu2gQSSYGHqdkxLeOzrlce_f1Ig6GAltbR83qnqmQ/exec';

/* Data awal siswa hasil import dari file Excel (Siswa_Smada_2627_.xlsx),
   hanya dipakai sekali saat data di server masih kosong */
const SEED_CLASSES = [{"id": "cls_x-1", "name": "X.1", "wali": "Nenik Yuniarti, S.Pd, M.Pd.", "students": [{"id": "st_x-1_1", "no": 1, "nis": "10792.26", "name": "ADHITYA HARDIYAN PUTRA", "gender": "L"}, {"id": "st_x-1_2", "no": 2, "nis": "10801.26", "name": "AHNAF NAGATA PUTRA", "gender": "L"}, {"id": "st_x-1_3", "no": 3, "nis": "10802.26", "name": "AINA BALQIS QAIYAMARISA", "gender": "P"}, {"id": "st_x-1_4", "no": 4, "nis": "10820.26", "name": "ANDIKA RIZQI PRATAMA", "gender": "L"}, {"id": "st_x-1_5", "no": 5, "nis": "10823.26", "name": "ANGGIETA PUTRI RAYTAMA", "gender": "P"}, {"id": "st_x-1_6", "no": 6, "nis": "10831.26", "name": "ATHALIA ZAHRA", "gender": "P"}, {"id": "st_x-1_7", "no": 7, "nis": "10841.26", "name": "BALQIES CHANTIKA", "gender": "P"}, {"id": "st_x-1_8", "no": 8, "nis": "10848.26", "name": "DANU PAMUNGKAS", "gender": "L"}, {"id": "st_x-1_9", "no": 9, "nis": "10852.26", "name": "DEWI SEKAR ARUM SARI", "gender": "P"}, {"id": "st_x-1_10", "no": 10, "nis": "10857.26", "name": "ELIS FITRIANI", "gender": "P"}, {"id": "st_x-1_11", "no": 11, "nis": "10858.26", "name": "ELMIRA DEVINA MAULIDAYANTI", "gender": "P"}, {"id": "st_x-1_12", "no": 12, "nis": "10863.26", "name": "FA'ANTAZIDA ILMANA", "gender": "P"}, {"id": "st_x-1_13", "no": 13, "nis": "10872.26", "name": "FATUR ROCHMAN KARYADINATA", "gender": "L"}, {"id": "st_x-1_14", "no": 14, "nis": "10878.26", "name": "FREYA AUFANEYSA NADYSTI", "gender": "P"}, {"id": "st_x-1_15", "no": 15, "nis": "10887.26", "name": "HAFIZA MUTIANA", "gender": "P"}, {"id": "st_x-1_16", "no": 16, "nis": "10889.26", "name": "HANDOYO ANDI ABDURROCHIM", "gender": "L"}, {"id": "st_x-1_17", "no": 17, "nis": "10892.26", "name": "HAWWA RAMADHANI", "gender": "P"}, {"id": "st_x-1_18", "no": 18, "nis": "10897.26", "name": "IMAM NASRUL HIDAYAT", "gender": "L"}, {"id": "st_x-1_19", "no": 19, "nis": "10899.26", "name": "IRA OKTAVIA DUWI KHARIMA", "gender": "P"}, {"id": "st_x-1_20", "no": 20, "nis": "10910.26", "name": "KIRANA AZALIA AFIYANI", "gender": "P"}, {"id": "st_x-1_21", "no": 21, "nis": "10921.26", "name": "LUTFIAH NUR SYARIFAH", "gender": "P"}, {"id": "st_x-1_22", "no": 22, "nis": "10933.26", "name": "MAULY MARSYA ALIAN", "gender": "P"}, {"id": "st_x-1_23", "no": 23, "nis": "10952.26", "name": "MUHAMMAD DELVINO AGASTARAMA", "gender": "L"}, {"id": "st_x-1_24", "no": 24, "nis": "10961.26", "name": "MUHAMMAD NAILU RIDHO", "gender": "L"}, {"id": "st_x-1_25", "no": 25, "nis": "10963.26", "name": "MUHAMMAD QOMARUZZAMAN", "gender": "L"}, {"id": "st_x-1_26", "no": 26, "nis": "10994.26", "name": "NOVA AMELLIA", "gender": "P"}, {"id": "st_x-1_27", "no": 27, "nis": "11002.26", "name": "ORNAN KADEPA    (PAPUA)", "gender": "P"}, {"id": "st_x-1_28", "no": 28, "nis": "11032.26", "name": "SABRINA NAILAL FIRDAUS", "gender": "P"}, {"id": "st_x-1_29", "no": 29, "nis": "11038.26", "name": "SAILI RIZQOH", "gender": "P"}, {"id": "st_x-1_30", "no": 30, "nis": "11039.26", "name": "SATURA JOE SATRIANI", "gender": "L"}, {"id": "st_x-1_31", "no": 31, "nis": "11040.26", "name": "SAVEIRO AL RASYID DJUSDIANTO", "gender": "L"}, {"id": "st_x-1_32", "no": 32, "nis": "11042.26", "name": "SEPTIA SUCI RAMADHANI", "gender": "P"}, {"id": "st_x-1_33", "no": 33, "nis": "11043.26", "name": "SETYO DZAT ROHIM", "gender": "L"}, {"id": "st_x-1_34", "no": 34, "nis": "11051.26", "name": "SYAFIQ AMJAD IKHWANUSHOFA", "gender": "L"}, {"id": "st_x-1_35", "no": 35, "nis": "11069.26", "name": "ZAFIA FEBIANA", "gender": "P"}, {"id": "st_x-1_36", "no": 36, "nis": "11072.26", "name": "ZHAFIRA RISQI RAHMAWATI", "gender": "P"}], "meetings": []}, {"id": "cls_x-2", "name": "X.2", "wali": "Ade Agung F, S.Kom., M.Pd.", "students": [{"id": "st_x-2_1", "no": 1, "nis": "10804.26", "name": "AISHA RAHMA DEVYANA", "gender": "P"}, {"id": "st_x-2_2", "no": 2, "nis": "10806.26", "name": "AJENG RINDU ANTIKA", "gender": "P"}, {"id": "st_x-2_3", "no": 3, "nis": "10808.26", "name": "ALANNA SYAKIRA YASMIN", "gender": "P"}, {"id": "st_x-2_4", "no": 4, "nis": "10816.26", "name": "ALYAA SALSABIIL", "gender": "P"}, {"id": "st_x-2_5", "no": 5, "nis": "10817.26", "name": "AMANDA ALISA SALSABILA", "gender": "P"}, {"id": "st_x-2_6", "no": 6, "nis": "10837.26", "name": "AZARINE NAEVA SAKHI", "gender": "P"}, {"id": "st_x-2_7", "no": 7, "nis": "10844.26", "name": "BUNGA NAURAH SARASWATI", "gender": "P"}, {"id": "st_x-2_8", "no": 8, "nis": "10856.26", "name": "EINAR AHMAD AL-ADL", "gender": "L"}, {"id": "st_x-2_9", "no": 9, "nis": "10860.26", "name": "ELYSIA KHANZA WIJIASTUTI", "gender": "P"}, {"id": "st_x-2_10", "no": 10, "nis": "10868.26", "name": "FANI DWI ARVIANI", "gender": "P"}, {"id": "st_x-2_11", "no": 11, "nis": "10882.26", "name": "GILANG SATRIA SEMBADA", "gender": "L"}, {"id": "st_x-2_12", "no": 12, "nis": "10891.26", "name": "HAURA FAIQA", "gender": "P"}, {"id": "st_x-2_13", "no": 13, "nis": "10927.26", "name": "M. NAUFAL AZRI ASSABIQI", "gender": "L"}, {"id": "st_x-2_14", "no": 14, "nis": "10938.26", "name": "MOCHAMAD LUTHFI FIRMANSYAH", "gender": "L"}, {"id": "st_x-2_15", "no": 15, "nis": "10939.26", "name": "MOCHAMMAD MAULANA AL HABSY", "gender": "L"}, {"id": "st_x-2_16", "no": 16, "nis": "10953.26", "name": "MUHAMMAD DINIL HAQ", "gender": "L"}, {"id": "st_x-2_17", "no": 17, "nis": "10957.26", "name": "MUHAMMAD IRFAN", "gender": "L"}, {"id": "st_x-2_18", "no": 18, "nis": "10958.26", "name": "MUHAMMAD KHOIRIL ANAM", "gender": "L"}, {"id": "st_x-2_19", "no": 19, "nis": "10965.26", "name": "MUHAMMAD RAIHAN", "gender": "L"}, {"id": "st_x-2_20", "no": 20, "nis": "10971.26", "name": "MUHAMMAD ZIMAM CHANIFUN NUSUQ", "gender": "L"}, {"id": "st_x-2_21", "no": 21, "nis": "10975.26", "name": "NABIL ANTSAFALAH", "gender": "L"}, {"id": "st_x-2_22", "no": 22, "nis": "10976.26", "name": "NABILA CORA CALLISTA", "gender": "P"}, {"id": "st_x-2_23", "no": 23, "nis": "10987.26", "name": "NAURA SHABRINA AZ ZAHRA", "gender": "P"}, {"id": "st_x-2_24", "no": 24, "nis": "10990.26", "name": "NEIZA SELVIANA", "gender": "P"}, {"id": "st_x-2_25", "no": 25, "nis": "11003.26", "name": "ORYZA SATIVA", "gender": "P"}, {"id": "st_x-2_26", "no": 26, "nis": "11005.26", "name": "PERSILA KOIBUR       (PAPUA)", "gender": "P"}, {"id": "st_x-2_27", "no": 27, "nis": "11012.26", "name": "PUTRI SALSA AWALIYA", "gender": "P"}, {"id": "st_x-2_28", "no": 28, "nis": "11015.26", "name": "QORY ALDINEVA AZZA", "gender": "P"}, {"id": "st_x-2_29", "no": 29, "nis": "11029.26", "name": "ROFIATUL MAR'AH", "gender": "P"}, {"id": "st_x-2_30", "no": 30, "nis": "11052.26", "name": "SYAHERA MANISAH SINTIA", "gender": "P"}, {"id": "st_x-2_31", "no": 31, "nis": "11054.26", "name": "SYANDANA RIZQI NATHANIA", "gender": "P"}, {"id": "st_x-2_32", "no": 32, "nis": "11057.26", "name": "VALENTINO FEBRIAN BUDIMAN", "gender": "L"}, {"id": "st_x-2_33", "no": 33, "nis": "11058.26", "name": "VANESYA AZZAHRA", "gender": "P"}, {"id": "st_x-2_34", "no": 34, "nis": "11059.26", "name": "VARHAN ERLI ALFINO", "gender": "L"}, {"id": "st_x-2_35", "no": 35, "nis": "11065.26", "name": "YASMIN ALIYA FAHIMA", "gender": "P"}], "meetings": []}, {"id": "cls_x-3", "name": "X.3", "wali": "Dina Hernawati, S.Pd", "students": [{"id": "st_x-3_1", "no": 1, "nis": "10814.26", "name": "AL-MALIKA ANINDYA FIRMANSYAH", "gender": "L"}, {"id": "st_x-3_2", "no": 2, "nis": "10830.26", "name": "ASRI TRIWANDIRA", "gender": "P"}, {"id": "st_x-3_3", "no": 3, "nis": "10838.26", "name": "AZZANIA AZIZAH", "gender": "P"}, {"id": "st_x-3_4", "no": 4, "nis": "10842.26", "name": "BINTANG ADELIA SHAKILA", "gender": "P"}, {"id": "st_x-3_5", "no": 5, "nis": "10849.26", "name": "DARMUJI", "gender": "L"}, {"id": "st_x-3_6", "no": 6, "nis": "10855.26", "name": "DIAN PUSPA RAMADHANI", "gender": "P"}, {"id": "st_x-3_7", "no": 7, "nis": "10870.26", "name": "FARA MAHARANI", "gender": "P"}, {"id": "st_x-3_8", "no": 8, "nis": "10874.26", "name": "FERY SETIYAWAN", "gender": "L"}, {"id": "st_x-3_9", "no": 9, "nis": "10876.26", "name": "FIRZAH HARI SYAHPUTRA", "gender": "L"}, {"id": "st_x-3_10", "no": 10, "nis": "10877.26", "name": "FIYA AZIZAH", "gender": "P"}, {"id": "st_x-3_11", "no": 11, "nis": "10879.26", "name": "FULVIAN RACHEL WALIUDIN", "gender": "L"}, {"id": "st_x-3_12", "no": 12, "nis": "10888.26", "name": "HAMZAH MAULANA", "gender": "L"}, {"id": "st_x-3_13", "no": 13, "nis": "10902.26", "name": "JOVITA KAFA FIDELYA", "gender": "P"}, {"id": "st_x-3_14", "no": 14, "nis": "10904.26", "name": "KANE WIRANTI", "gender": "P"}, {"id": "st_x-3_15", "no": 15, "nis": "10918.26", "name": "LAUZA NURIN SABRINA", "gender": "P"}, {"id": "st_x-3_16", "no": 16, "nis": "10924.26", "name": "M. ARKANUDIN FAHI MURIDHO", "gender": "L"}, {"id": "st_x-3_17", "no": 17, "nis": "10925.26", "name": "M. GHIFARI RAFASYA", "gender": "L"}, {"id": "st_x-3_18", "no": 18, "nis": "10931.26", "name": "MARITZA MARVA RAMADHANIA", "gender": "P"}, {"id": "st_x-3_19", "no": 19, "nis": "10941.26", "name": "MOHAMMAD KHOIRUN NIZAM", "gender": "L"}, {"id": "st_x-3_20", "no": 20, "nis": "10943.26", "name": "MUCHAMAD RADIFAL BAZAR", "gender": "L"}, {"id": "st_x-3_21", "no": 21, "nis": "10944.26", "name": "MUCHAMMAD HAFIDZ ANNABIL", "gender": "L"}, {"id": "st_x-3_22", "no": 22, "nis": "10947.26", "name": "MUHAMAD ARIF KURNIAWAN", "gender": "L"}, {"id": "st_x-3_23", "no": 23, "nis": "10949.26", "name": "MUHAMMAD AZZAM PUTRA SETIAWAN", "gender": "L"}, {"id": "st_x-3_24", "no": 24, "nis": "10968.26", "name": "MUHAMMAD ULUL AZMI", "gender": "L"}, {"id": "st_x-3_25", "no": 25, "nis": "10981.26", "name": "NAHLA DINA RAMADHANI", "gender": "P"}, {"id": "st_x-3_26", "no": 26, "nis": "10982.26", "name": "NAJMA SOLEKHATUNNISA", "gender": "P"}, {"id": "st_x-3_27", "no": 27, "nis": "10983.26", "name": "NAJWA MILLATINA", "gender": "P"}, {"id": "st_x-3_28", "no": 28, "nis": "10995.26", "name": "NOVAL AGDI RIYANSAH", "gender": "L"}, {"id": "st_x-3_29", "no": 29, "nis": "11000.26", "name": "OKTAVIA DWI ZAHIRA", "gender": "P"}, {"id": "st_x-3_30", "no": 30, "nis": "11001.26", "name": "OQI PINKAN BERLIANA", "gender": "P"}, {"id": "st_x-3_31", "no": 31, "nis": "11018.26", "name": "REGINA ZAHIRA RAMADHANI", "gender": "P"}, {"id": "st_x-3_32", "no": 32, "nis": "11023.26", "name": "RIFA SIDQI ALDIANSYAH", "gender": "L"}, {"id": "st_x-3_33", "no": 33, "nis": "11027.26", "name": "RIZKI ANUGERAH RAMADHAN", "gender": "L"}, {"id": "st_x-3_34", "no": 34, "nis": "11031.26", "name": "SABILA ANJANI", "gender": "P"}, {"id": "st_x-3_35", "no": 35, "nis": "11056.26", "name": "TALENTA JULIANA SIHOMBING", "gender": "P"}, {"id": "st_x-3_36", "no": 36, "nis": "11074.26", "name": "ZULFA GAEDAH PRATIWI", "gender": "P"}], "meetings": []}, {"id": "cls_x-4", "name": "X.4", "wali": "Apri Yuliana,S.Pd", "students": [{"id": "st_x-4_1", "no": 1, "nis": "10818.26", "name": "AMANDA ARSAFIANNE ADZILA", "gender": "P"}, {"id": "st_x-4_2", "no": 2, "nis": "10824.26", "name": "ANGGITA SYAFIRAH APRILIANI", "gender": "P"}, {"id": "st_x-4_3", "no": 3, "nis": "10826.26", "name": "ARINIYAL KHUSNA", "gender": "P"}, {"id": "st_x-4_4", "no": 4, "nis": "10832.26", "name": "ATHAYA RAIHAN AUSHAF", "gender": "L"}, {"id": "st_x-4_5", "no": 5, "nis": "10834.26", "name": "AULIA NOER SYAKILA", "gender": "P"}, {"id": "st_x-4_6", "no": 6, "nis": "10847.26", "name": "DANISH RAKHA MAULANA", "gender": "L"}, {"id": "st_x-4_7", "no": 7, "nis": "10851.26", "name": "DEDEN SAPUTRA UTOMO", "gender": "L"}, {"id": "st_x-4_8", "no": 8, "nis": "10854.26", "name": "DHIA SHARAFANAYA PURI YAZDANIAR", "gender": "P"}, {"id": "st_x-4_9", "no": 9, "nis": "10865.26", "name": "FADHIL MUHAMMAD", "gender": "L"}, {"id": "st_x-4_10", "no": 10, "nis": "10869.26", "name": "FANISA YUMNA", "gender": "P"}, {"id": "st_x-4_11", "no": 11, "nis": "10873.26", "name": "FENO FAJAR GUSTIAWAN", "gender": "L"}, {"id": "st_x-4_12", "no": 12, "nis": "10875.26", "name": "FIRA ANFIANI", "gender": "P"}, {"id": "st_x-4_13", "no": 13, "nis": "10884.26", "name": "GUSTI TIARA REYNATA", "gender": "P"}, {"id": "st_x-4_14", "no": 14, "nis": "10895.26", "name": "IBNU SIDIK", "gender": "L"}, {"id": "st_x-4_15", "no": 15, "nis": "10898.26", "name": "INKA DYANISA PRAMULYA", "gender": "P"}, {"id": "st_x-4_16", "no": 16, "nis": "10900.26", "name": "IVAN DWI KURNIAWAN", "gender": "L"}, {"id": "st_x-4_17", "no": 17, "nis": "10903.26", "name": "JULIA CAHYA KIRANI", "gender": "P"}, {"id": "st_x-4_18", "no": 18, "nis": "10905.26", "name": "KAYLA ALYA BAHARANI", "gender": "P"}, {"id": "st_x-4_19", "no": 19, "nis": "10909.26", "name": "KHALILA DWI SAFITRI", "gender": "P"}, {"id": "st_x-4_20", "no": 20, "nis": "10913.26", "name": "LABIBATUN NAZILAH", "gender": "P"}, {"id": "st_x-4_21", "no": 21, "nis": "10951.26", "name": "MUHAMMAD DAVA ANUGRAH", "gender": "L"}, {"id": "st_x-4_22", "no": 22, "nis": "10967.26", "name": "MUHAMMAD SABILUL ROSYAD", "gender": "L"}, {"id": "st_x-4_23", "no": 23, "nis": "10970.26", "name": "MUHAMMAD ZIDANE ZAKA AL FARIZI", "gender": "L"}, {"id": "st_x-4_24", "no": 24, "nis": "10973.26", "name": "MUKHTAR BUDI KUSUMA", "gender": "L"}, {"id": "st_x-4_25", "no": 25, "nis": "10997.26", "name": "NURIA MUKTI PRABOWO", "gender": "L"}, {"id": "st_x-4_26", "no": 26, "nis": "11004.26", "name": "PANCA NINGSIH", "gender": "P"}, {"id": "st_x-4_27", "no": 27, "nis": "11017.26", "name": "RAFFAEL ALVARO SUSENO", "gender": "L"}, {"id": "st_x-4_28", "no": 28, "nis": "11021.26", "name": "REVAN HILZA KURNIAWAN", "gender": "L"}, {"id": "st_x-4_29", "no": 29, "nis": "11026.26", "name": "RISA RAHMAWATI", "gender": "P"}, {"id": "st_x-4_30", "no": 30, "nis": "11030.26", "name": "SABARUDIN", "gender": "L"}, {"id": "st_x-4_31", "no": 31, "nis": "11033.26", "name": "SAFA AYU QUANEISHA", "gender": "P"}, {"id": "st_x-4_32", "no": 32, "nis": "11037.26", "name": "SAFNI DEWI MASYITOH", "gender": "P"}, {"id": "st_x-4_33", "no": 33, "nis": "11053.26", "name": "SYAKILA EKA PUTRI", "gender": "P"}, {"id": "st_x-4_34", "no": 34, "nis": "11060.26", "name": "WANDA AYU LARASATI", "gender": "P"}, {"id": "st_x-4_35", "no": 35, "nis": "11062.26", "name": "WULAN APRILIA", "gender": "P"}], "meetings": []}, {"id": "cls_x-5", "name": "X.5", "wali": "Nur Fadillah, S.Pd", "students": [{"id": "st_x-5_1", "no": 1, "nis": "10796.26", "name": "AFWAN MAULANA AZIDAN", "gender": "L"}, {"id": "st_x-5_2", "no": 2, "nis": "10819.26", "name": "AMILIA KHASANAH", "gender": "P"}, {"id": "st_x-5_3", "no": 3, "nis": "10821.26", "name": "ANDININGSIH", "gender": "P"}, {"id": "st_x-5_4", "no": 4, "nis": "10840.26", "name": "BAKTI RAHMAN PUTRA AJI", "gender": "L"}, {"id": "st_x-5_5", "no": 5, "nis": "10864.26", "name": "FACHRY RAMADHAN PUTRA", "gender": "L"}, {"id": "st_x-5_6", "no": 6, "nis": "10871.26", "name": "FATIH AQIL ASSHIDQY", "gender": "L"}, {"id": "st_x-5_7", "no": 7, "nis": "10881.26", "name": "GAMMA RINDA PERMANA", "gender": "L"}, {"id": "st_x-5_8", "no": 8, "nis": "10890.26", "name": "HANIF I'TISHOM", "gender": "L"}, {"id": "st_x-5_9", "no": 9, "nis": "10896.26", "name": "IDA AKFAITA", "gender": "P"}, {"id": "st_x-5_10", "no": 10, "nis": "10912.26", "name": "KLIENCY MAWINDA WILOUTA", "gender": "P"}, {"id": "st_x-5_11", "no": 11, "nis": "10914.26", "name": "LAILA FITRI", "gender": "P"}, {"id": "st_x-5_12", "no": 12, "nis": "10919.26", "name": "LIA ANA SAFITRI", "gender": "P"}, {"id": "st_x-5_13", "no": 13, "nis": "10923.26", "name": "M. ALBI KAUSAR", "gender": "L"}, {"id": "st_x-5_14", "no": 14, "nis": "10929.26", "name": "MARETA SAKURA PUTRI", "gender": "P"}, {"id": "st_x-5_15", "no": 15, "nis": "10935.26", "name": "MELISA EKA PRADANI", "gender": "P"}, {"id": "st_x-5_16", "no": 16, "nis": "10945.26", "name": "MUCHAMMAD RAAIF ARAAGHIB", "gender": "L"}, {"id": "st_x-5_17", "no": 17, "nis": "10946.26", "name": "MUH. LABIB ASSHOFI", "gender": "L"}, {"id": "st_x-5_18", "no": 18, "nis": "10950.26", "name": "MUHAMMAD DAFFA AL HAFIZH", "gender": "L"}, {"id": "st_x-5_19", "no": 19, "nis": "10960.26", "name": "MUHAMMAD NAFIS SOFYAN", "gender": "L"}, {"id": "st_x-5_20", "no": 20, "nis": "10966.26", "name": "MUHAMMAD RIZQI SYAFI'UL UMAM", "gender": "L"}, {"id": "st_x-5_21", "no": 21, "nis": "10969.26", "name": "MUHAMMAD ZAKY", "gender": "L"}, {"id": "st_x-5_22", "no": 22, "nis": "10974.26", "name": "MURNI AGUSTIN", "gender": "P"}, {"id": "st_x-5_23", "no": 23, "nis": "10977.26", "name": "NABILA OLIVIANA NASYWA", "gender": "P"}, {"id": "st_x-5_24", "no": 24, "nis": "10978.26", "name": "NABILA SAFNA", "gender": "P"}, {"id": "st_x-5_25", "no": 25, "nis": "10991.26", "name": "NEVA ANISSHOLEHA", "gender": "P"}, {"id": "st_x-5_26", "no": 26, "nis": "11009.26", "name": "PUTRI AYU SITI KHOLIFAH", "gender": "P"}, {"id": "st_x-5_27", "no": 27, "nis": "11014.26", "name": "QOIMAN MALANA", "gender": "L"}, {"id": "st_x-5_28", "no": 28, "nis": "11036.26", "name": "SAFIRA NAJA", "gender": "P"}, {"id": "st_x-5_29", "no": 29, "nis": "11041.26", "name": "SEKAR AYU MAHARANI", "gender": "P"}, {"id": "st_x-5_30", "no": 30, "nis": "11044.26", "name": "SHABILA SEKAR ARUM", "gender": "P"}, {"id": "st_x-5_31", "no": 31, "nis": "11045.26", "name": "SHAFIRA", "gender": "P"}, {"id": "st_x-5_32", "no": 32, "nis": "11048.26", "name": "SHINTA WAHYU", "gender": "P"}, {"id": "st_x-5_33", "no": 33, "nis": "11049.26", "name": "SYAFA DURRATUL HIKMAH", "gender": "P"}, {"id": "st_x-5_34", "no": 34, "nis": "11055.26", "name": "SYIFATU HAIFA", "gender": "P"}, {"id": "st_x-5_35", "no": 35, "nis": "11067.26", "name": "YOGA PRATAMA PUTRA", "gender": "L"}, {"id": "st_x-5_36", "no": 36, "nis": "11068.26", "name": "YOVICAYADI", "gender": "L"}], "meetings": []}, {"id": "cls_x-6", "name": "X.6", "wali": "Rin Hernawati, S.Pd", "students": [{"id": "st_x-6_1", "no": 1, "nis": "10793.26", "name": "ADI RISWANTO", "gender": "L"}, {"id": "st_x-6_2", "no": 2, "nis": "10795.26", "name": "AFFINI MAULA GHINA", "gender": "P"}, {"id": "st_x-6_3", "no": 3, "nis": "10799.26", "name": "AHMAD NAUFAL", "gender": "L"}, {"id": "st_x-6_4", "no": 4, "nis": "10803.26", "name": "AINI FEBRIANI", "gender": "P"}, {"id": "st_x-6_5", "no": 5, "nis": "10812.26", "name": "ALISA FERGIE BUNGA RAMADHANI", "gender": "P"}, {"id": "st_x-6_6", "no": 6, "nis": "10825.26", "name": "ANISA MAULIDA SYAFA'AH", "gender": "P"}, {"id": "st_x-6_7", "no": 7, "nis": "10829.26", "name": "ARYAN YUSUF SOPIAN", "gender": "L"}, {"id": "st_x-6_8", "no": 8, "nis": "10836.26", "name": "AUREL NISA ROJIKIN", "gender": "P"}, {"id": "st_x-6_9", "no": 9, "nis": "10850.26", "name": "DARYL SETIAWAN", "gender": "L"}, {"id": "st_x-6_10", "no": 10, "nis": "10853.26", "name": "DHANI FAILASUF ADLAN", "gender": "L"}, {"id": "st_x-6_11", "no": 11, "nis": "10859.26", "name": "ELO'TRI LESTARI", "gender": "P"}, {"id": "st_x-6_12", "no": 12, "nis": "10885.26", "name": "HADIJA RANA QUEENSHA EL PARADISIE", "gender": "P"}, {"id": "st_x-6_13", "no": 13, "nis": "10901.26", "name": "JIHAN NUR AINI", "gender": "P"}, {"id": "st_x-6_14", "no": 14, "nis": "10906.26", "name": "KENZI PUTRA SETIAWAN", "gender": "L"}, {"id": "st_x-6_15", "no": 15, "nis": "10911.26", "name": "KIRANA ZAYAN AGUNG", "gender": "P"}, {"id": "st_x-6_16", "no": 16, "nis": "10916.26", "name": "LAURA GRETA FELISHA", "gender": "P"}, {"id": "st_x-6_17", "no": 17, "nis": "10930.26", "name": "MARIA PUTRI RAHMAWATI TEFA", "gender": "P"}, {"id": "st_x-6_18", "no": 18, "nis": "10937.26", "name": "MOCH.SAIF ALVIANO", "gender": "L"}, {"id": "st_x-6_19", "no": 19, "nis": "10940.26", "name": "MOH. SOFIKRI RAIHAN", "gender": "L"}, {"id": "st_x-6_20", "no": 20, "nis": "10942.26", "name": "MUCHAMAD NURUL HUDA", "gender": "L"}, {"id": "st_x-6_21", "no": 21, "nis": "10972.26", "name": "MUKHAMMAD RIZQI KHAMDANI", "gender": "L"}, {"id": "st_x-6_22", "no": 22, "nis": "10979.26", "name": "NADIA KHAIRINA AISY", "gender": "L"}, {"id": "st_x-6_23", "no": 23, "nis": "10996.26", "name": "NOVITA EKA WIDYANINGRUM", "gender": "P"}, {"id": "st_x-6_24", "no": 24, "nis": "11006.26", "name": "POETRI CHAERUNISAH", "gender": "P"}, {"id": "st_x-6_25", "no": 25, "nis": "11007.26", "name": "PRATAMA PUTRA ARDIANSAH", "gender": "L"}, {"id": "st_x-6_26", "no": 26, "nis": "11008.26", "name": "PUTRA DWI MEILUDANI", "gender": "L"}, {"id": "st_x-6_27", "no": 27, "nis": "11010.26", "name": "PUTRI DWI SABRINA", "gender": "P"}, {"id": "st_x-6_28", "no": 28, "nis": "11019.26", "name": "RENDY PRATAMA", "gender": "L"}, {"id": "st_x-6_29", "no": 29, "nis": "11022.26", "name": "REZZA ARIF AROZIQ", "gender": "L"}, {"id": "st_x-6_30", "no": 30, "nis": "10999.26", "name": "NURUL KHIKMATUL ULFA", "gender": "P"}, {"id": "st_x-6_31", "no": 31, "nis": "11034.26", "name": "SAFFANA ALIFIA", "gender": "P"}, {"id": "st_x-6_32", "no": 32, "nis": "11046.26", "name": "SHAKIRA ANINDHITA RAMADHANI", "gender": "P"}, {"id": "st_x-6_33", "no": 33, "nis": "11061.26", "name": "WIDYA SINAR ADISTI", "gender": "P"}, {"id": "st_x-6_34", "no": 34, "nis": "11064.26", "name": "YASIRNI SYARIFA", "gender": "P"}, {"id": "st_x-6_35", "no": 35, "nis": "11066.26", "name": "YASMINE ARTHALIA LUBIS", "gender": "P"}, {"id": "st_x-6_36", "no": 36, "nis": "11073.26", "name": "ZHARIFAH NURIN LIYANA", "gender": "P"}], "meetings": []}, {"id": "cls_x-7", "name": "X.7", "wali": "Arina Yuliarti, S.Pd", "students": [{"id": "st_x-7_1", "no": 1, "nis": "10790.26", "name": "ADELIA JANITRA KAMAL", "gender": "P"}, {"id": "st_x-7_2", "no": 2, "nis": "10797.26", "name": "AGIL RAMADANI", "gender": "L"}, {"id": "st_x-7_3", "no": 3, "nis": "10798.26", "name": "AGUNG PRAYOGA", "gender": "L"}, {"id": "st_x-7_4", "no": 4, "nis": "10809.26", "name": "ALESHA ZAHRA SUMANTRI", "gender": "P"}, {"id": "st_x-7_5", "no": 5, "nis": "10810.26", "name": "ALEX PRABOWO", "gender": "L"}, {"id": "st_x-7_6", "no": 6, "nis": "10813.26", "name": "ALLEA RENATA IAQUEENZA", "gender": "P"}, {"id": "st_x-7_7", "no": 7, "nis": "10815.26", "name": "ALMASH FAJAR PRATAMA", "gender": "L"}, {"id": "st_x-7_8", "no": 8, "nis": "10843.26", "name": "BUNGA KIRANA FERNANDA", "gender": "P"}, {"id": "st_x-7_9", "no": 9, "nis": "10845.26", "name": "CHARLOTTA AUGUSTINE SAMUELA", "gender": "P"}, {"id": "st_x-7_10", "no": 10, "nis": "10866.26", "name": "FADHLIL ADZIM", "gender": "L"}, {"id": "st_x-7_11", "no": 11, "nis": "10867.26", "name": "FAIRUZA INDANA PUTRI", "gender": "P"}, {"id": "st_x-7_12", "no": 12, "nis": "10880.26", "name": "GALUH FEBRIYANTI", "gender": "P"}, {"id": "st_x-7_13", "no": 13, "nis": "10883.26", "name": "GITA PERMATA SARI", "gender": "P"}, {"id": "st_x-7_14", "no": 14, "nis": "10886.26", "name": "HAFID SAFI'UL HAQ", "gender": "L"}, {"id": "st_x-7_15", "no": 15, "nis": "10907.26", "name": "KEVINDRA AHMAD", "gender": "L"}, {"id": "st_x-7_16", "no": 16, "nis": "10920.26", "name": "LINTANG FUADY", "gender": "L"}, {"id": "st_x-7_17", "no": 17, "nis": "10932.26", "name": "MARTIN", "gender": "P"}, {"id": "st_x-7_18", "no": 18, "nis": "10936.26", "name": "MIFTAHUL FIRDA ABABIL", "gender": "L"}, {"id": "st_x-7_19", "no": 19, "nis": "10959.26", "name": "MUHAMMAD KIANU RIZQI RAMADHAN", "gender": "L"}, {"id": "st_x-7_20", "no": 20, "nis": "10962.26", "name": "MUHAMMAD NAUFAL ARZAQI", "gender": "L"}, {"id": "st_x-7_21", "no": 21, "nis": "10964.26", "name": "MUHAMMAD RAFID WAHYU PUTRA", "gender": "L"}, {"id": "st_x-7_22", "no": 22, "nis": "10984.26", "name": "NATASHA RENATA LARASATI", "gender": "P"}, {"id": "st_x-7_23", "no": 23, "nis": "10986.26", "name": "NAURA KANSA AQILA", "gender": "P"}, {"id": "st_x-7_24", "no": 24, "nis": "10992.26", "name": "NIKEN AYU", "gender": "P"}, {"id": "st_x-7_25", "no": 25, "nis": "10998.26", "name": "NURUL AINI", "gender": "P"}, {"id": "st_x-7_26", "no": 26, "nis": "11011.26", "name": "PUTRI RIZQYA NETRALISA", "gender": "P"}, {"id": "st_x-7_27", "no": 27, "nis": "11013.26", "name": "QINDYA CHAYYA TSAQIEVA", "gender": "P"}, {"id": "st_x-7_28", "no": 28, "nis": "11016.26", "name": "RADITYA JIHAD ALVARO", "gender": "L"}, {"id": "st_x-7_29", "no": 29, "nis": "11020.26", "name": "RESMINA KOGOYA    (PAPUA)", "gender": "P"}, {"id": "st_x-7_30", "no": 30, "nis": "11024.26", "name": "RIFKI MAULANA", "gender": "L"}, {"id": "st_x-7_31", "no": 31, "nis": "11025.26", "name": "RINDIANI SUKMAWATI", "gender": "P"}, {"id": "st_x-7_32", "no": 32, "nis": "11028.26", "name": "RIZKY SYA'BANI", "gender": "L"}, {"id": "st_x-7_33", "no": 33, "nis": "11035.26", "name": "SAFIINATUN NAJAH", "gender": "P"}, {"id": "st_x-7_34", "no": 34, "nis": "11047.26", "name": "SHERLY AIGA SALMA", "gender": "P"}, {"id": "st_x-7_35", "no": 35, "nis": "11071.26", "name": "ZAFIRA STEVANY KHAIRUNNISA", "gender": "P"}], "meetings": []}, {"id": "cls_x-8", "name": "X.8", "wali": "Enis Septiani, S.Pd", "students": [{"id": "st_x-8_1", "no": 1, "nis": "10791.26", "name": "ADELIA NOVITA OKTAVIA", "gender": "P"}, {"id": "st_x-8_2", "no": 2, "nis": "10794.26", "name": "ADIB ABDUS SYAKUR", "gender": "L"}, {"id": "st_x-8_3", "no": 3, "nis": "10800.26", "name": "AHMAD TAUFIQU ROHMAN", "gender": "L"}, {"id": "st_x-8_4", "no": 4, "nis": "10805.26", "name": "AISYAHRANI ARDYA SUBKHAN", "gender": "P"}, {"id": "st_x-8_5", "no": 5, "nis": "10807.26", "name": "AKHWA KHOIRUL ASHFIYA", "gender": "P"}, {"id": "st_x-8_6", "no": 6, "nis": "10811.26", "name": "ALIF MAULANA ARDANI", "gender": "L"}, {"id": "st_x-8_7", "no": 7, "nis": "10822.26", "name": "ANDRA LINTANG PRIBADI", "gender": "L"}, {"id": "st_x-8_8", "no": 8, "nis": "10827.26", "name": "ARKAAN HANIIF SIHWINDARTO", "gender": "L"}, {"id": "st_x-8_9", "no": 9, "nis": "10828.26", "name": "ARWAA MAKIYAH", "gender": "P"}, {"id": "st_x-8_10", "no": 10, "nis": "10833.26", "name": "AULIA CHAIRUNNISA", "gender": "P"}, {"id": "st_x-8_11", "no": 11, "nis": "10835.26", "name": "AULIA RACHMAN", "gender": "P"}, {"id": "st_x-8_12", "no": 12, "nis": "10839.26", "name": "BAGUS ARKAAN PRATAMA", "gender": "L"}, {"id": "st_x-8_13", "no": 13, "nis": "10846.26", "name": "CHIQUITA RAHMA ECANTIKA SUGIARTO", "gender": "P"}, {"id": "st_x-8_14", "no": 14, "nis": "10861.26", "name": "EVA AULIA", "gender": "P"}, {"id": "st_x-8_15", "no": 15, "nis": "10862.26", "name": "EVITA RISKIYANI", "gender": "P"}, {"id": "st_x-8_16", "no": 16, "nis": "10893.26", "name": "HENDRIK YIKWA  (PAPUA)", "gender": "L"}, {"id": "st_x-8_17", "no": 17, "nis": "10894.26", "name": "HIKMAH NIDAUL HUSNA", "gender": "P"}, {"id": "st_x-8_18", "no": 18, "nis": "10908.26", "name": "KEYLA ADILA", "gender": "P"}, {"id": "st_x-8_19", "no": 19, "nis": "10915.26", "name": "LAILATUL ISTIQOMAH", "gender": "P"}, {"id": "st_x-8_20", "no": 20, "nis": "10917.26", "name": "LAURA JULIARTI", "gender": "P"}, {"id": "st_x-8_21", "no": 21, "nis": "10922.26", "name": "M NABIH HISYAM MURTADHO", "gender": "L"}, {"id": "st_x-8_22", "no": 22, "nis": "10926.26", "name": "M. KHOIRUR REZA", "gender": "L"}, {"id": "st_x-8_23", "no": 23, "nis": "10928.26", "name": "MAHARIZA ARIA ANUGRAH", "gender": "L"}, {"id": "st_x-8_24", "no": 24, "nis": "10934.26", "name": "MAURIN KESYA ANANTA", "gender": "P"}, {"id": "st_x-8_25", "no": 25, "nis": "10948.26", "name": "MUHAMMAD AZKA AKVIAN", "gender": "L"}, {"id": "st_x-8_26", "no": 26, "nis": "10954.26", "name": "MUHAMMAD FADHIL RAHMAN", "gender": "L"}, {"id": "st_x-8_27", "no": 27, "nis": "10955.26", "name": "MUHAMMAD HAKIM AL-HUSEN", "gender": "L"}, {"id": "st_x-8_28", "no": 28, "nis": "10956.26", "name": "MUHAMMAD IKSAN TAHIR", "gender": "L"}, {"id": "st_x-8_29", "no": 29, "nis": "10980.26", "name": "NADIYA AYU ASILA", "gender": "P"}, {"id": "st_x-8_30", "no": 30, "nis": "10985.26", "name": "NATASYA NAVISYATUL HIMAWATI", "gender": "P"}, {"id": "st_x-8_31", "no": 31, "nis": "10988.26", "name": "NAURA SOFI AZKIYA", "gender": "P"}, {"id": "st_x-8_32", "no": 32, "nis": "10989.26", "name": "NAYAKA ZAFIRAH QAIREEN IRFANO", "gender": "P"}, {"id": "st_x-8_33", "no": 33, "nis": "10993.26", "name": "NITA WULANASARI", "gender": "P"}, {"id": "st_x-8_34", "no": 34, "nis": "11050.26", "name": "SYAFIERA RAHMAH DANI", "gender": "P"}, {"id": "st_x-8_35", "no": 35, "nis": "11063.26", "name": "YASHINTA KHALIQA AZALIA ARDHIN", "gender": "P"}, {"id": "st_x-8_36", "no": 36, "nis": "11070.26", "name": "ZAFIRA AURELIA", "gender": "P"}], "meetings": []}, {"id": "cls_xi-1", "name": "XI 1", "wali": "Rosydah, S.Pd", "students": [{"id": "st_xi-1_1", "no": 1, "nis": "10506.25", "name": "ADI IRAWAN", "gender": "L"}, {"id": "st_xi-1_2", "no": 2, "nis": "10508.25", "name": "AFRIZA RAIHAN ANANTA", "gender": "L"}, {"id": "st_xi-1_3", "no": 3, "nis": "10511.25", "name": "AINUR RASYIDAH", "gender": "P"}, {"id": "st_xi-1_4", "no": 4, "nis": "10512.25", "name": "AISHA SAFA ADZRA", "gender": "P"}, {"id": "st_xi-1_5", "no": 5, "nis": "10513.25", "name": "AISYAH RAJWA TINUVA", "gender": "P"}, {"id": "st_xi-1_6", "no": 6, "nis": "10520.25", "name": "ALFARISA AGASSI", "gender": "P"}, {"id": "st_xi-1_7", "no": 7, "nis": "10522.25", "name": "ALMIRA JINAN DAHAYU", "gender": "P"}, {"id": "st_xi-1_8", "no": 8, "nis": "10525.25", "name": "AMIRA KHAIRIYAH", "gender": "P"}, {"id": "st_xi-1_9", "no": 9, "nis": "10526.25", "name": "AMIRA NIKITA NUR SULISTYOWATI", "gender": "P"}, {"id": "st_xi-1_10", "no": 10, "nis": "10534.25", "name": "AQILA HAFIZA", "gender": "P"}, {"id": "st_xi-1_11", "no": 11, "nis": "10539.25", "name": "ASMISABILA ALNADEWA PUTRI", "gender": "P"}, {"id": "st_xi-1_12", "no": 12, "nis": "10550.25", "name": "AZKIYA SHAFA AMIRA", "gender": "P"}, {"id": "st_xi-1_13", "no": 13, "nis": "10555.25", "name": "BUTSAINA AMIRA H. ARISTI", "gender": "P"}, {"id": "st_xi-1_14", "no": 14, "nis": "10564.25", "name": "DAVINO MIRZA JULIANDRIAN", "gender": "L"}, {"id": "st_xi-1_15", "no": 15, "nis": "10581.25", "name": "ELIANA MASELA", "gender": "P"}, {"id": "st_xi-1_16", "no": 16, "nis": "10601.25", "name": "GABRIEL CORRY AUGUSTIN", "gender": "P"}, {"id": "st_xi-1_17", "no": 17, "nis": "10609.25", "name": "HANIF FIRMAN MAULANA", "gender": "L"}, {"id": "st_xi-1_18", "no": 18, "nis": "10618.25", "name": "INTAN RAHMANIA RAMADHANI", "gender": "P"}, {"id": "st_xi-1_19", "no": 19, "nis": "10629.25", "name": "KHANSA SYAKIRA MAHRUS", "gender": "P"}, {"id": "st_xi-1_20", "no": 20, "nis": "10637.25", "name": "LINGGA ELIAN BIMANTARA", "gender": "L"}, {"id": "st_xi-1_21", "no": 21, "nis": "10639.25", "name": "LUQMAN DANANG WIJAYA", "gender": "L"}, {"id": "st_xi-1_22", "no": 22, "nis": "10649.25", "name": "MARSYA CLARISA PUTRI", "gender": "P"}, {"id": "st_xi-1_23", "no": 23, "nis": "10651.25", "name": "MAZIDA RISKI", "gender": "P"}, {"id": "st_xi-1_24", "no": 24, "nis": "10658.25", "name": "MUCHAMMAD ALIFIO ZAYYAN", "gender": "L"}, {"id": "st_xi-1_25", "no": 25, "nis": "10668.25", "name": "MUHAMMAD 'ALIMUN FATTAH", "gender": "L"}, {"id": "st_xi-1_26", "no": 26, "nis": "10670.25", "name": "MUHAMMAD BARIQIL 'ID", "gender": "L"}, {"id": "st_xi-1_27", "no": 27, "nis": "10681.25", "name": "MUHAMMAD SYAMAIDZAR EL FARROS", "gender": "L"}, {"id": "st_xi-1_28", "no": 28, "nis": "10696.25", "name": "NAILA HANA", "gender": "P"}, {"id": "st_xi-1_29", "no": 29, "nis": "10704.25", "name": "NAURA YASMIN", "gender": "P"}, {"id": "st_xi-1_30", "no": 30, "nis": "10722.25", "name": "QONITA FIORENZA RIDVI", "gender": "P"}, {"id": "st_xi-1_31", "no": 31, "nis": "10729.25", "name": "RAKHEL KUS AULIA PUTRI", "gender": "P"}, {"id": "st_xi-1_32", "no": 32, "nis": "10745.25", "name": "SALMA ZAHROTU TAQIYA", "gender": "P"}, {"id": "st_xi-1_33", "no": 33, "nis": "10750.25", "name": "SATYATMO ANINDYO", "gender": "L"}, {"id": "st_xi-1_34", "no": 34, "nis": "10758.25", "name": "SHELA ARIFA RAHMATIKA", "gender": "P"}, {"id": "st_xi-1_35", "no": 35, "nis": "10781.25", "name": "YUSRIL ULINNUHA YAHYA", "gender": "L"}, {"id": "st_xi-1_36", "no": 36, "nis": "10787.25", "name": "ZERLINA ATHA ARUNA", "gender": "P"}], "meetings": []}, {"id": "cls_xi-2", "name": "XI 2", "wali": "Riskiyatin, S.Pd", "students": [{"id": "st_xi-2_1", "no": 1, "nis": "10504.25", "name": "ACHMAD ALDEN EL RAFIF", "gender": "L"}, {"id": "st_xi-2_2", "no": 2, "nis": "10529.25", "name": "ANDINI SUKMA AYU", "gender": "P"}, {"id": "st_xi-2_3", "no": 3, "nis": "10532.25", "name": "ANIIQ FITHROHTUL 'IZZA", "gender": "P"}, {"id": "st_xi-2_4", "no": 4, "nis": "10546.25", "name": "AULINDA ANANTASARI", "gender": "P"}, {"id": "st_xi-2_5", "no": 5, "nis": "10548.25", "name": "AURELIA CHAIRUNNISA", "gender": "P"}, {"id": "st_xi-2_6", "no": 6, "nis": "10562.25", "name": "DARIUS FELIX GUNAWAN", "gender": "L"}, {"id": "st_xi-2_7", "no": 7, "nis": "10582.25", "name": "EVAN DAFFA ALVARO", "gender": "L"}, {"id": "st_xi-2_8", "no": 8, "nis": "10584.25", "name": "FABITA ADINDA MARETISYA", "gender": "P"}, {"id": "st_xi-2_9", "no": 9, "nis": "10593.25", "name": "FIFI SAHIRA", "gender": "P"}, {"id": "st_xi-2_10", "no": 10, "nis": "10606.25", "name": "HABLI RIZQI", "gender": "L"}, {"id": "st_xi-2_11", "no": 11, "nis": "10608.25", "name": "HANA FIDELA ATMOKO", "gender": "P"}, {"id": "st_xi-2_12", "no": 12, "nis": "10611.25", "name": "HANUN FATH ASSYATHIR", "gender": "P"}, {"id": "st_xi-2_13", "no": 13, "nis": "10617.25", "name": "INDRI LESTARI", "gender": "P"}, {"id": "st_xi-2_14", "no": 14, "nis": "10619.25", "name": "IQLIMA DURROTUL ABIDAH", "gender": "P"}, {"id": "st_xi-2_15", "no": 15, "nis": "10633.25", "name": "LEONEL CHRISTIANEVERT KEINARD NGORANUBUN", "gender": "L"}, {"id": "st_xi-2_16", "no": 16, "nis": "10641.25", "name": "M. ARDAN MAULANA", "gender": "L"}, {"id": "st_xi-2_17", "no": 17, "nis": "10643.25", "name": "M. BAYU SAPUTRA", "gender": "L"}, {"id": "st_xi-2_18", "no": 18, "nis": "10647.25", "name": "MARSA LUJAIN", "gender": "P"}, {"id": "st_xi-2_19", "no": 19, "nis": "10659.25", "name": "MUH SYAHRUL ADITYA", "gender": "L"}, {"id": "st_xi-2_20", "no": 20, "nis": "10669.25", "name": "MUHAMMAD ALVINO AFANDI", "gender": "L"}, {"id": "st_xi-2_21", "no": 21, "nis": "10685.25", "name": "MUTIARA DZIKROTUL AZIFA", "gender": "P"}, {"id": "st_xi-2_22", "no": 22, "nis": "10687.25", "name": "MUTIARA NUR SA'DANAH", "gender": "P"}, {"id": "st_xi-2_23", "no": 23, "nis": "10688.25", "name": "NABILA SETYANINGRUM", "gender": "P"}, {"id": "st_xi-2_24", "no": 24, "nis": "10695.25", "name": "NAHLA CHILWANA", "gender": "P"}, {"id": "st_xi-2_25", "no": 25, "nis": "10698.25", "name": "NAILI HANNI", "gender": "P"}, {"id": "st_xi-2_26", "no": 26, "nis": "10699.25", "name": "NAILUL HUSNA", "gender": "P"}, {"id": "st_xi-2_27", "no": 27, "nis": "10701.25", "name": "NATALIA MERSIADOL BENAUYOP", "gender": "P"}, {"id": "st_xi-2_28", "no": 28, "nis": "10710.25", "name": "NIDA ALIMA NAFIA", "gender": "P"}, {"id": "st_xi-2_29", "no": 29, "nis": "10719.25", "name": "PUTRI NAELAZULFA RAMADHANI", "gender": "P"}, {"id": "st_xi-2_30", "no": 30, "nis": "10751.25", "name": "SEKAR AYU RAMADHANA", "gender": "P"}, {"id": "st_xi-2_31", "no": 31, "nis": "10756.25", "name": "SHAFIRA MAULIDA", "gender": "P"}, {"id": "st_xi-2_32", "no": 32, "nis": "10762.25", "name": "SILVANA CHANTIKA RAFIDA TUSALWA", "gender": "P"}, {"id": "st_xi-2_33", "no": 33, "nis": "10769.25", "name": "SYAHARANI", "gender": "P"}, {"id": "st_xi-2_34", "no": 34, "nis": "10771.25", "name": "SYIFAA' NURIL MAULIDYA WIBOWO", "gender": "P"}, {"id": "st_xi-2_35", "no": 35, "nis": "10785.25", "name": "ZAIMATUL KHUSNIYAH", "gender": "P"}], "meetings": []}, {"id": "cls_xi-3", "name": "XI 3", "wali": "Ita Ayu Y, S.Pd", "students": [{"id": "st_xi-3_1", "no": 1, "nis": "10503.25", "name": "ABDULLAH HASAN ASSEGAF", "gender": "L"}, {"id": "st_xi-3_2", "no": 2, "nis": "10517.25", "name": "AKBAR NOVAL PRAKASA PUTRA", "gender": "L"}, {"id": "st_xi-3_3", "no": 3, "nis": "10528.25", "name": "ANDHREA KHAIRA RAMADHANI", "gender": "P"}, {"id": "st_xi-3_4", "no": 4, "nis": "10533.25", "name": "ANISA RISTI APRILIANI", "gender": "P"}, {"id": "st_xi-3_5", "no": 5, "nis": "10556.25", "name": "CHANTIKA TIARA PUTRI", "gender": "P"}, {"id": "st_xi-3_6", "no": 6, "nis": "10558.25", "name": "CORA AMELIA AGATHA", "gender": "P"}, {"id": "st_xi-3_7", "no": 7, "nis": "10568.25", "name": "DEWI AULIA INDAH", "gender": "P"}, {"id": "st_xi-3_8", "no": 8, "nis": "10578.25", "name": "DWI SEPTI RAHMADANI", "gender": "P"}, {"id": "st_xi-3_9", "no": 9, "nis": "10586.25", "name": "FAJAR GALIH PRASTYO", "gender": "L"}, {"id": "st_xi-3_10", "no": 10, "nis": "10597.25", "name": "FOFIANA NOHYAGI", "gender": "P"}, {"id": "st_xi-3_11", "no": 11, "nis": "10607.25", "name": "HADRIANT LIEPUTRA RAHARDJO", "gender": "L"}, {"id": "st_xi-3_12", "no": 12, "nis": "10610.25", "name": "HANINIA UMI ASTUTI", "gender": "P"}, {"id": "st_xi-3_13", "no": 13, "nis": "10621.25", "name": "JAFIS ARIFIANO", "gender": "L"}, {"id": "st_xi-3_14", "no": 14, "nis": "10634.25", "name": "LEVINA ZAKHRUF", "gender": "P"}, {"id": "st_xi-3_15", "no": 15, "nis": "10645.25", "name": "M. NIZAM PRATAMA", "gender": "L"}, {"id": "st_xi-3_16", "no": 16, "nis": "10654.25", "name": "MOCHAMMAD ALVINO SYAHPUTRA", "gender": "L"}, {"id": "st_xi-3_17", "no": 17, "nis": "10657.25", "name": "MUAFIZAH", "gender": "P"}, {"id": "st_xi-3_18", "no": 18, "nis": "10671.25", "name": "MUHAMMAD FARIZI FEBRIAN", "gender": "L"}, {"id": "st_xi-3_19", "no": 19, "nis": "10678.25", "name": "MUHAMMAD NAZHIFUL IRSYAD", "gender": "L"}, {"id": "st_xi-3_20", "no": 20, "nis": "10689.25", "name": "NABILA SYAKIRA PUTRI", "gender": "P"}, {"id": "st_xi-3_21", "no": 21, "nis": "10693.25", "name": "NADIA KHUSUMA AYU ANGGRAINI", "gender": "P"}, {"id": "st_xi-3_22", "no": 22, "nis": "10700.25", "name": "NAJMA SEPTIYANI", "gender": "P"}, {"id": "st_xi-3_23", "no": 23, "nis": "10724.25", "name": "RAFI SAPUTRA", "gender": "L"}, {"id": "st_xi-3_24", "no": 24, "nis": "10727.25", "name": "RAHMADHEA CANTIKA PUTRI RIFMASYAH", "gender": "L"}, {"id": "st_xi-3_25", "no": 25, "nis": "10728.25", "name": "RAHMI KUSUMA ARINILHAQQI", "gender": "P"}, {"id": "st_xi-3_26", "no": 26, "nis": "10741.25", "name": "SAFINATUN NAJA", "gender": "P"}, {"id": "st_xi-3_27", "no": 27, "nis": "10743.25", "name": "SAFIRA CHOIRUNNISA", "gender": "P"}, {"id": "st_xi-3_28", "no": 28, "nis": "10752.25", "name": "SENO ERGATA BAIDILLA TAMIM", "gender": "L"}, {"id": "st_xi-3_29", "no": 29, "nis": "10755.25", "name": "SHAFIRA MARITZA PUTRI", "gender": "P"}, {"id": "st_xi-3_30", "no": 30, "nis": "10757.25", "name": "SHAQEELA ZHAFIRA ANNAFA PUTRI", "gender": "P"}, {"id": "st_xi-3_31", "no": 31, "nis": "10759.25", "name": "SHELLA NABRISA", "gender": "P"}, {"id": "st_xi-3_32", "no": 32, "nis": "10765.25", "name": "SYAFIQ ACHMAD HAIKAL", "gender": "L"}, {"id": "st_xi-3_33", "no": 33, "nis": "10780.25", "name": "WIDYADHARI PARAMITHA WIBOWO", "gender": "P"}, {"id": "st_xi-3_34", "no": 34, "nis": "10783.25", "name": "ZAHRA AMALIYANA FITRI", "gender": "P"}, {"id": "st_xi-3_35", "no": 35, "nis": "10786.25", "name": "ZA'IMATUZ ZULFA", "gender": "P"}], "meetings": []}, {"id": "cls_xi-4", "name": "XI 4", "wali": "Cum Kusrini, S.Pd", "students": [{"id": "st_xi-4_1", "no": 1, "nis": "10505.25", "name": "ACHMAD NOVEL NASRUL KHAQ", "gender": "L"}, {"id": "st_xi-4_2", "no": 2, "nis": "10510.25", "name": "AHMAD ARZAQ AFROHIL ABIL", "gender": "L"}, {"id": "st_xi-4_3", "no": 3, "nis": "10518.25", "name": "AKIFA NAILA FIRDAUS", "gender": "P"}, {"id": "st_xi-4_4", "no": 4, "nis": "10527.25", "name": "AMOS PURNAMA WIJAYA", "gender": "L"}, {"id": "st_xi-4_5", "no": 5, "nis": "10542.25", "name": "ATHALLAH FAVIAN RYANDHIKA", "gender": "L"}, {"id": "st_xi-4_6", "no": 6, "nis": "10549.25", "name": "AXL SUNNY AKBAR", "gender": "L"}, {"id": "st_xi-4_7", "no": 7, "nis": "10553.25", "name": "BIANCA AURELL RATNA PUTRI", "gender": "P"}, {"id": "st_xi-4_8", "no": 8, "nis": "10559.25", "name": "DAFFA RAMDAN HARTONO", "gender": "L"}, {"id": "st_xi-4_9", "no": 9, "nis": "10565.25", "name": "DEVI ARIKA ANGGRAENI", "gender": "P"}, {"id": "st_xi-4_10", "no": 10, "nis": "10576.25", "name": "DINI KHUSNA LAILI", "gender": "P"}, {"id": "st_xi-4_11", "no": 11, "nis": "10592.25", "name": "FERIZKA AURELLIA DIENISYA", "gender": "P"}, {"id": "st_xi-4_12", "no": 12, "nis": "10602.25", "name": "GHEA MIFTAH SALSABILA DIFEREGINA", "gender": "P"}, {"id": "st_xi-4_13", "no": 13, "nis": "10622.25", "name": "JASMINE AZALEA FIRDAUS", "gender": "L"}, {"id": "st_xi-4_14", "no": 14, "nis": "10624.25", "name": "KAKA HUTAMA PUTRA", "gender": "L"}, {"id": "st_xi-4_15", "no": 15, "nis": "10625.25", "name": "KALLISTA WINDY AGUSTIN", "gender": "P"}, {"id": "st_xi-4_16", "no": 16, "nis": "10627.25", "name": "KAYLA PUTRI HANIF", "gender": "P"}, {"id": "st_xi-4_17", "no": 17, "nis": "10632.25", "name": "KHOIRUL KHAKIM JAWWAD", "gender": "L"}, {"id": "st_xi-4_18", "no": 18, "nis": "10635.25", "name": "LILA ESTUNAN", "gender": "P"}, {"id": "st_xi-4_19", "no": 19, "nis": "10636.25", "name": "LILIANA WIDIASIH", "gender": "P"}, {"id": "st_xi-4_20", "no": 20, "nis": "10648.25", "name": "MARSHA SYFANIA", "gender": "P"}, {"id": "st_xi-4_21", "no": 21, "nis": "10650.25", "name": "MAULANA ICHSANUDIN", "gender": "L"}, {"id": "st_xi-4_22", "no": 22, "nis": "10672.25", "name": "MUHAMMAD FATIH IKHSANI", "gender": "L"}, {"id": "st_xi-4_23", "no": 23, "nis": "10674.25", "name": "MUHAMMAD KEN NAUVAL ZAKI", "gender": "L"}, {"id": "st_xi-4_24", "no": 24, "nis": "10679.25", "name": "MUHAMMAD NUR ALIF", "gender": "L"}, {"id": "st_xi-4_25", "no": 25, "nis": "10684.25", "name": "MUSLIMAH NURJANAH", "gender": "P"}, {"id": "st_xi-4_26", "no": 26, "nis": "10690.25", "name": "NABILAH SHAFY", "gender": "P"}, {"id": "st_xi-4_27", "no": 27, "nis": "10707.25", "name": "NAYLA ADIVA", "gender": "P"}, {"id": "st_xi-4_28", "no": 28, "nis": "10725.25", "name": "RAFIF RADHITYA FEBRIYANTO", "gender": "L"}, {"id": "st_xi-4_29", "no": 29, "nis": "10731.25", "name": "RATNA GALUH CAKRANINGRAT", "gender": "P"}, {"id": "st_xi-4_30", "no": 30, "nis": "10733.25", "name": "REYVAN AFERLY FIRMANSYAH", "gender": "L"}, {"id": "st_xi-4_31", "no": 31, "nis": "10735.25", "name": "RISKA PERMATA SARI", "gender": "P"}, {"id": "st_xi-4_32", "no": 32, "nis": "10747.25", "name": "SATRIA AGUNG MAULANA", "gender": "L"}, {"id": "st_xi-4_33", "no": 33, "nis": "10748.25", "name": "SATRIA AUFAMIRZA MUTTAQIN", "gender": "L"}, {"id": "st_xi-4_34", "no": 34, "nis": "10775.25", "name": "UMI MADINA", "gender": "P"}, {"id": "st_xi-4_35", "no": 35, "nis": "10788.25", "name": "ZUBAIR RAMADHAN HILTON", "gender": "L"}], "meetings": []}, {"id": "cls_xi-5", "name": "XI 5", "wali": "M. Izzul Fahmi, S.Pd", "students": [{"id": "st_xi-5_1", "no": 1, "nis": "10507.25", "name": "ADRIAN MAULANA", "gender": "L"}, {"id": "st_xi-5_2", "no": 2, "nis": "10509.25", "name": "AGNA GALIH SYAHPUTRA", "gender": "L"}, {"id": "st_xi-5_3", "no": 3, "nis": "10516.25", "name": "AKANE PUTRI", "gender": "P"}, {"id": "st_xi-5_4", "no": 4, "nis": "10521.25", "name": "ALLARICK HAEDAR AHMAD", "gender": "L"}, {"id": "st_xi-5_5", "no": 5, "nis": "10523.25", "name": "ALMIRANES", "gender": "P"}, {"id": "st_xi-5_6", "no": 6, "nis": "10531.25", "name": "ANIFAH APRILLIA", "gender": "P"}, {"id": "st_xi-5_7", "no": 7, "nis": "10545.25", "name": "AULIA ZASKIYA PUTRI", "gender": "P"}, {"id": "st_xi-5_8", "no": 8, "nis": "10560.25", "name": "DAHAYU VERLITA ZHAFIRA", "gender": "P"}, {"id": "st_xi-5_9", "no": 9, "nis": "10566.25", "name": "DEWI AISAH", "gender": "P"}, {"id": "st_xi-5_10", "no": 10, "nis": "10570.25", "name": "DIAN KAMILAH", "gender": "P"}, {"id": "st_xi-5_11", "no": 11, "nis": "10572.25", "name": "DIFA ARESTA ZULFA", "gender": "P"}, {"id": "st_xi-5_12", "no": 12, "nis": "10574.25", "name": "DIMAS BAGAS SATRIO", "gender": "L"}, {"id": "st_xi-5_13", "no": 13, "nis": "10575.25", "name": "DINAR KAMILIA ZALFA", "gender": "P"}, {"id": "st_xi-5_14", "no": 14, "nis": "10590.25", "name": "FATIMAH INTAN", "gender": "P"}, {"id": "st_xi-5_15", "no": 15, "nis": "10591.25", "name": "FEBRINA MAYA MAHENDRA", "gender": "P"}, {"id": "st_xi-5_16", "no": 16, "nis": "10614.25", "name": "ILYAS BAGUS PRASETYO", "gender": "L"}, {"id": "st_xi-5_17", "no": 17, "nis": "10644.25", "name": "M. BISMA PUTRA GANGGA", "gender": "L"}, {"id": "st_xi-5_18", "no": 18, "nis": "10646.25", "name": "MARISA SINTIA BELA", "gender": "P"}, {"id": "st_xi-5_19", "no": 19, "nis": "10652.25", "name": "MESKE MUYAPA", "gender": "L"}, {"id": "st_xi-5_20", "no": 20, "nis": "10663.25", "name": "MUHAMMAD ABDURROHMAN DIAS SYAHPUTRA", "gender": "L"}, {"id": "st_xi-5_21", "no": 21, "nis": "10664.25", "name": "MUHAMMAD ADIRA PRATAMA", "gender": "L"}, {"id": "st_xi-5_22", "no": 22, "nis": "10680.25", "name": "MUHAMMAD SALMAN AL FARIZI", "gender": "L"}, {"id": "st_xi-5_23", "no": 23, "nis": "10682.25", "name": "MUHAMMAD VEMAS RAMADHANI", "gender": "L"}, {"id": "st_xi-5_24", "no": 24, "nis": "10705.25", "name": "NAVIRA ZAHRA NUR MEIDIANA", "gender": "P"}, {"id": "st_xi-5_25", "no": 25, "nis": "10708.25", "name": "NEVA MULIA INSANI", "gender": "P"}, {"id": "st_xi-5_26", "no": 26, "nis": "10709.25", "name": "NIA NIKMAHTUL KARIMAH", "gender": "P"}, {"id": "st_xi-5_27", "no": 27, "nis": "10715.25", "name": "PUTRA ANDHIKA ADITTYA", "gender": "L"}, {"id": "st_xi-5_28", "no": 28, "nis": "10717.25", "name": "PUTRI AZZAHRA", "gender": "P"}, {"id": "st_xi-5_29", "no": 29, "nis": "10721.25", "name": "QAYLA ISAURA FERDINAND", "gender": "P"}, {"id": "st_xi-5_30", "no": 30, "nis": "10737.25", "name": "RIVA NADIA PUTRI", "gender": "P"}, {"id": "st_xi-5_31", "no": 31, "nis": "10739.25", "name": "RIZQI MAULANA", "gender": "L"}, {"id": "st_xi-5_32", "no": 32, "nis": "10772.25", "name": "TERRY TALITHA TSAQIVA", "gender": "P"}, {"id": "st_xi-5_33", "no": 33, "nis": "10773.25", "name": "TIANA OKTAVIANA", "gender": "P"}, {"id": "st_xi-5_34", "no": 34, "nis": "10778.25", "name": "VANIA AZARIA", "gender": "P"}, {"id": "st_xi-5_35", "no": 35, "nis": "10784.25", "name": "ZAHRA FARODIS", "gender": "P"}, {"id": "st_xi-5_36", "no": 36, "nis": "10789.25", "name": "ZULFINA SAVILLAIYKA DARIS", "gender": "P"}], "meetings": []}, {"id": "cls_xi-6", "name": "XI 6", "wali": "Lubna Shofuroya, S.Pd.I", "students": [{"id": "st_xi-6_1", "no": 1, "nis": "10515.25", "name": "AJENG KAMILA FIFA WULANDARI", "gender": "P"}, {"id": "st_xi-6_2", "no": 2, "nis": "10535.25", "name": "AQILA MARCHA NAURA", "gender": "P"}, {"id": "st_xi-6_3", "no": 3, "nis": "10538.25", "name": "ASIFA KENNIA PUTRI", "gender": "P"}, {"id": "st_xi-6_4", "no": 4, "nis": "10547.25", "name": "AUREL SEKAR AYU", "gender": "P"}, {"id": "st_xi-6_5", "no": 5, "nis": "10552.25", "name": "AZZA ZABIDA SH-SHUFA", "gender": "P"}, {"id": "st_xi-6_6", "no": 6, "nis": "10554.25", "name": "BUNGA PUTRI OLIVIA", "gender": "P"}, {"id": "st_xi-6_7", "no": 7, "nis": "10561.25", "name": "DANANG ARYADITYA", "gender": "L"}, {"id": "st_xi-6_8", "no": 8, "nis": "10569.25", "name": "DIAJENG SEKAR SARI", "gender": "P"}, {"id": "st_xi-6_9", "no": 9, "nis": "10573.25", "name": "DIMAS ARIQ ALFARO", "gender": "L"}, {"id": "st_xi-6_10", "no": 10, "nis": "10579.25", "name": "DZULVIANI RIZKI IKRAAMI", "gender": "P"}, {"id": "st_xi-6_11", "no": 11, "nis": "10585.25", "name": "FADLIL ABDILLAH", "gender": "L"}, {"id": "st_xi-6_12", "no": 12, "nis": "10589.25", "name": "FATIMA FARIDA UMAYA", "gender": "P"}, {"id": "st_xi-6_13", "no": 13, "nis": "10594.25", "name": "FINA MAHALIL ASNA", "gender": "P"}, {"id": "st_xi-6_14", "no": 14, "nis": "10596.25", "name": "FITROH NAFIDA", "gender": "P"}, {"id": "st_xi-6_15", "no": 15, "nis": "10598.25", "name": "FOURA MOHANDISA NUFUNASA", "gender": "P"}, {"id": "st_xi-6_16", "no": 16, "nis": "10599.25", "name": "FRINSCA ADELIA OCTA", "gender": "P"}, {"id": "st_xi-6_17", "no": 17, "nis": "10613.25", "name": "IKA PUTRI RAMADHANI", "gender": "P"}, {"id": "st_xi-6_18", "no": 18, "nis": "10615.25", "name": "INDAH AMALYA", "gender": "P"}, {"id": "st_xi-6_19", "no": 19, "nis": "10642.25", "name": "M. BANYU PRATAMA PUTRA", "gender": "L"}, {"id": "st_xi-6_20", "no": 20, "nis": "10653.25", "name": "MIKHAEL ALEXANDER OCTAVIUS", "gender": "L"}, {"id": "st_xi-6_21", "no": 21, "nis": "10673.25", "name": "MUHAMMAD IMAMUDDIN", "gender": "L"}, {"id": "st_xi-6_22", "no": 22, "nis": "10676.25", "name": "MUHAMMAD KHAFID ARROSYID", "gender": "L"}, {"id": "st_xi-6_23", "no": 23, "nis": "10677.25", "name": "MUHAMMAD KHAIRUL ANAM", "gender": "L"}, {"id": "st_xi-6_24", "no": 24, "nis": "10686.25", "name": "MUTIARA NAUFAL ALAYYA", "gender": "P"}, {"id": "st_xi-6_25", "no": 25, "nis": "10697.25", "name": "NAILA RIZKA ROZAQTANIA", "gender": "P"}, {"id": "st_xi-6_26", "no": 26, "nis": "10702.25", "name": "NAURA KHUSNA", "gender": "P"}, {"id": "st_xi-6_27", "no": 27, "nis": "10711.25", "name": "NIDA KHALISHAH HANAN", "gender": "P"}, {"id": "st_xi-6_28", "no": 28, "nis": "10712.25", "name": "PINGKAN DAMAYANTI", "gender": "P"}, {"id": "st_xi-6_29", "no": 29, "nis": "10736.25", "name": "RISMA YUNITA SARI", "gender": "P"}, {"id": "st_xi-6_30", "no": 30, "nis": "10738.25", "name": "RIZQI ALISA", "gender": "P"}, {"id": "st_xi-6_31", "no": 31, "nis": "10746.25", "name": "SAMUNA SAMUEL HOWAY", "gender": "L"}, {"id": "st_xi-6_32", "no": 32, "nis": "10749.25", "name": "SATRIA LINTANG KEANO", "gender": "L"}, {"id": "st_xi-6_33", "no": 33, "nis": "10760.25", "name": "SHEVINDRA AQEELA JASMINE", "gender": "P"}, {"id": "st_xi-6_34", "no": 34, "nis": "10774.25", "name": "TSANIA QONITA", "gender": "P"}, {"id": "st_xi-6_35", "no": 35, "nis": "10779.25", "name": "VIONA ZAHRA DWI FEBRIANI", "gender": "P"}], "meetings": []}, {"id": "cls_xi-7", "name": "XI 7", "wali": "Slamet Ambariah, S.Pd", "students": [{"id": "st_xi-7_1", "no": 1, "nis": "10514.25", "name": "AISYATUN NAFISAH", "gender": "P"}, {"id": "st_xi-7_2", "no": 2, "nis": "10530.25", "name": "ANGGER PRAYOGA", "gender": "L"}, {"id": "st_xi-7_3", "no": 3, "nis": "10536.25", "name": "ARDHI FAZA ZAIN", "gender": "L"}, {"id": "st_xi-7_4", "no": 4, "nis": "10540.25", "name": "ASOKA KARIMATUN NISA", "gender": "P"}, {"id": "st_xi-7_5", "no": 5, "nis": "10541.25", "name": "ASZHARA KARLINA", "gender": "P"}, {"id": "st_xi-7_6", "no": 6, "nis": "10543.25", "name": "ATHAYA NASWA AYONA", "gender": "P"}, {"id": "st_xi-7_7", "no": 7, "nis": "10571.25", "name": "DIAR NENSI ANGGRAENI", "gender": "P"}, {"id": "st_xi-7_8", "no": 8, "nis": "10580.25", "name": "EKA VITASARI", "gender": "P"}, {"id": "st_xi-7_9", "no": 9, "nis": "10595.25", "name": "FINO NITI NEGORO", "gender": "L"}, {"id": "st_xi-7_10", "no": 10, "nis": "10600.25", "name": "FRIZKI NOUVAN AREZA", "gender": "L"}, {"id": "st_xi-7_11", "no": 11, "nis": "10604.25", "name": "GUMLAR WICAKSONO", "gender": "L"}, {"id": "st_xi-7_12", "no": 12, "nis": "10605.25", "name": "GURUH AJI PAMUNGKAS", "gender": "L"}, {"id": "st_xi-7_13", "no": 13, "nis": "10616.25", "name": "INDI AULIA PUTRI", "gender": "P"}, {"id": "st_xi-7_14", "no": 14, "nis": "10628.25", "name": "KHANSA ATIKAH PUTRI", "gender": "P"}, {"id": "st_xi-7_15", "no": 15, "nis": "10630.25", "name": "KHARISMA", "gender": "P"}, {"id": "st_xi-7_16", "no": 16, "nis": "10631.25", "name": "KHAZMI ZIYADHAR ARRUMI", "gender": "P"}, {"id": "st_xi-7_17", "no": 17, "nis": "10662.25", "name": "MUHAMAD NADHIF AKMAL", "gender": "L"}, {"id": "st_xi-7_18", "no": 18, "nis": "10665.25", "name": "MUHAMMAD ADITYA APRILYONO", "gender": "L"}, {"id": "st_xi-7_19", "no": 19, "nis": "10667.25", "name": "MUHAMMAD ALIF KURNIAWAN", "gender": "L"}, {"id": "st_xi-7_20", "no": 20, "nis": "10683.25", "name": "MUKHAMMAD RAFI", "gender": "L"}, {"id": "st_xi-7_21", "no": 21, "nis": "10692.25", "name": "NADIA CALLISTA AGUNG", "gender": "P"}, {"id": "st_xi-7_22", "no": 22, "nis": "10694.25", "name": "NAFILA ADILA", "gender": "P"}, {"id": "st_xi-7_23", "no": 23, "nis": "10703.25", "name": "NAURA SYIFA AL MAGHFIROH", "gender": "P"}, {"id": "st_xi-7_24", "no": 24, "nis": "10713.25", "name": "PRABU ADLI BRILLIANDO OETOMO", "gender": "L"}, {"id": "st_xi-7_25", "no": 25, "nis": "10718.25", "name": "PUTRI DIAN AYU ANGGRAENI", "gender": "P"}, {"id": "st_xi-7_26", "no": 26, "nis": "10734.25", "name": "RISIQOH", "gender": "P"}, {"id": "st_xi-7_27", "no": 27, "nis": "10740.25", "name": "SABRINA NUR AINI", "gender": "P"}, {"id": "st_xi-7_28", "no": 28, "nis": "10742.25", "name": "SAFIRA AULIA", "gender": "P"}, {"id": "st_xi-7_29", "no": 29, "nis": "10744.25", "name": "SAHFA SANIA RISQINA", "gender": "P"}, {"id": "st_xi-7_30", "no": 30, "nis": "10761.25", "name": "SILMA YUMNA", "gender": "P"}, {"id": "st_xi-7_31", "no": 31, "nis": "10764.25", "name": "SURYA FAREL MANERO", "gender": "L"}, {"id": "st_xi-7_32", "no": 32, "nis": "10767.25", "name": "SYAFIRA JULIA AURA", "gender": "P"}, {"id": "st_xi-7_33", "no": 33, "nis": "10770.25", "name": "SYIFA SALSA BILLA", "gender": "P"}, {"id": "st_xi-7_34", "no": 34, "nis": "10776.25", "name": "VALENZA IRENA YANUARTA", "gender": "P"}, {"id": "st_xi-7_35", "no": 35, "nis": "10777.25", "name": "VANESYA ZHARA ADIVA", "gender": "P"}], "meetings": []}, {"id": "cls_xi-8", "name": "XI 8", "wali": "M. Fadil Shahab, S.Pd", "students": [{"id": "st_xi-8_1", "no": 1, "nis": "10502.25", "name": "ABDUL GHOFUR", "gender": "L"}, {"id": "st_xi-8_2", "no": 2, "nis": "10519.25", "name": "ALDEN EZRA PRATAMA", "gender": "L"}, {"id": "st_xi-8_3", "no": 3, "nis": "10524.25", "name": "AMALIA AZKIYA NINGRUM", "gender": "P"}, {"id": "st_xi-8_4", "no": 4, "nis": "10537.25", "name": "ARYA DWI PRASETYO", "gender": "L"}, {"id": "st_xi-8_5", "no": 5, "nis": "10544.25", "name": "ATIYA LAILA RAMADHANI", "gender": "P"}, {"id": "st_xi-8_6", "no": 6, "nis": "10551.25", "name": "AZZA FADHILAH", "gender": "P"}, {"id": "st_xi-8_7", "no": 7, "nis": "10557.25", "name": "CLEO SOLAGRACIA MANIK", "gender": "P"}, {"id": "st_xi-8_8", "no": 8, "nis": "10567.25", "name": "DEWI ASMOROWATI", "gender": "P"}, {"id": "st_xi-8_9", "no": 9, "nis": "10577.25", "name": "DWI NUR RAHMADHANI", "gender": "P"}, {"id": "st_xi-8_10", "no": 10, "nis": "10583.25", "name": "EXCEL SABILY", "gender": "L"}, {"id": "st_xi-8_11", "no": 11, "nis": "10587.25", "name": "FAREL AFRIAN SAPUTERA", "gender": "L"}, {"id": "st_xi-8_12", "no": 12, "nis": "10588.25", "name": "FARISKA AUREL APRILIA", "gender": "P"}, {"id": "st_xi-8_13", "no": 13, "nis": "10603.25", "name": "GILANG ARYA RAMADHAN", "gender": "L"}, {"id": "st_xi-8_14", "no": 14, "nis": "10612.25", "name": "HELLO PRAWIRA", "gender": "L"}, {"id": "st_xi-8_15", "no": 15, "nis": "10620.25", "name": "JABBAR BACHTIAR WIBOWO", "gender": "L"}, {"id": "st_xi-8_16", "no": 16, "nis": "10623.25", "name": "KAISA AULIA NUHLA", "gender": "P"}, {"id": "st_xi-8_17", "no": 17, "nis": "10626.25", "name": "KANAYA NAMIRA ALUNA", "gender": "P"}, {"id": "st_xi-8_18", "no": 18, "nis": "10638.25", "name": "LOLITA AMADEA SYAFIIQAH", "gender": "P"}, {"id": "st_xi-8_19", "no": 19, "nis": "10640.25", "name": "LUTFIANA ZULFA", "gender": "P"}, {"id": "st_xi-8_20", "no": 20, "nis": "10655.25", "name": "MOHAMMAD ARFAN MAULANA", "gender": "L"}, {"id": "st_xi-8_21", "no": 21, "nis": "10656.25", "name": "MOHAMMAD NASRULULOH", "gender": "L"}, {"id": "st_xi-8_22", "no": 22, "nis": "10660.25", "name": "MUHAMAD AZKI AINUR YANIS", "gender": "L"}, {"id": "st_xi-8_23", "no": 23, "nis": "10661.25", "name": "MUHAMAD HARSA MUHTAMA", "gender": "L"}, {"id": "st_xi-8_24", "no": 24, "nis": "10666.25", "name": "MUHAMMAD AKMAL RAFIQ", "gender": "L"}, {"id": "st_xi-8_25", "no": 25, "nis": "10691.25", "name": "NADA NAZHIFAH", "gender": "P"}, {"id": "st_xi-8_26", "no": 26, "nis": "10706.25", "name": "NAWANG PROJO WARDOYO", "gender": "P"}, {"id": "st_xi-8_27", "no": 27, "nis": "10714.25", "name": "PRADIPA ARYA VEDA", "gender": "L"}, {"id": "st_xi-8_28", "no": 28, "nis": "10716.25", "name": "PUTRI ADINDA SARI", "gender": "P"}, {"id": "st_xi-8_29", "no": 29, "nis": "10720.25", "name": "PUTRI RIZQIANA AULIYA'", "gender": "P"}, {"id": "st_xi-8_30", "no": 30, "nis": "10726.25", "name": "RAHMA AMELIA", "gender": "P"}, {"id": "st_xi-8_31", "no": 31, "nis": "10730.25", "name": "RARA SAFA ZURAIDA", "gender": "P"}, {"id": "st_xi-8_32", "no": 32, "nis": "10732.25", "name": "REGINA ALIEFIA PUTRI", "gender": "P"}, {"id": "st_xi-8_33", "no": 33, "nis": "10763.25", "name": "SITI FATIMAH", "gender": "P"}, {"id": "st_xi-8_34", "no": 34, "nis": "10766.25", "name": "SYAFIRA CHIKA ANGGREINA", "gender": "P"}, {"id": "st_xi-8_35", "no": 35, "nis": "10768.25", "name": "SYAFIRA RISYA AHZZANI", "gender": "P"}, {"id": "st_xi-8_36", "no": 36, "nis": "10782.25", "name": "ZACKY HERLAMBANG", "gender": "L"}], "meetings": []}, {"id": "cls_xii-1", "name": "XII 1", "wali": "Dadang Irwanto, S.Pd.I.", "students": [{"id": "st_xii-1_1", "no": 1, "nis": "10216.24", "name": "ACHMAD RAIHAAN TINUVA", "gender": "L"}, {"id": "st_xii-1_2", "no": 2, "nis": "10218.24", "name": "ADE ARDIANSYAH", "gender": "L"}, {"id": "st_xii-1_3", "no": 3, "nis": "10223.24", "name": "AGGHINA MILROZZAQ", "gender": "P"}, {"id": "st_xii-1_4", "no": 4, "nis": "10230.24", "name": "AIDA PUTRI AQILA", "gender": "P"}, {"id": "st_xii-1_5", "no": 5, "nis": "10238.24", "name": "ALLYSA DEANAIRA YLSAN", "gender": "P"}, {"id": "st_xii-1_6", "no": 6, "nis": "10239.24", "name": "ALMEERA FAIHA SUSILO", "gender": "P"}, {"id": "st_xii-1_7", "no": 7, "nis": "10240.24", "name": "ALVARO ARDIANSYAH PRATAMA", "gender": "L"}, {"id": "st_xii-1_8", "no": 8, "nis": "10248.24", "name": "ARARYA ANINDYA PERSADA", "gender": "L"}, {"id": "st_xii-1_9", "no": 9, "nis": "10267.24", "name": "DANIEL AZARIA MISAEL SIDAURUK", "gender": "L"}, {"id": "st_xii-1_10", "no": 10, "nis": "10276.24", "name": "DEWI MARYANTI", "gender": "P"}, {"id": "st_xii-1_11", "no": 11, "nis": "10283.24", "name": "DITA AYU MAHIRA", "gender": "P"}, {"id": "st_xii-1_12", "no": 12, "nis": "10287.24", "name": "EKA SAFIRA", "gender": "P"}, {"id": "st_xii-1_13", "no": 13, "nis": "10304.24", "name": "GHAITSA HUMAIRA ALTHAFUNISA", "gender": "P"}, {"id": "st_xii-1_14", "no": 14, "nis": "10315.24", "name": "ICA TIARA SABRINA", "gender": "P"}, {"id": "st_xii-1_15", "no": 15, "nis": "10327.24", "name": "KAYLA KUMALA RINI", "gender": "P"}, {"id": "st_xii-1_16", "no": 16, "nis": "10328.24", "name": "KENES MANDANI MIKAILOVA", "gender": "P"}, {"id": "st_xii-1_17", "no": 17, "nis": "10349.24", "name": "MA'ARUF RIVAL FAIZAL", "gender": "L"}, {"id": "st_xii-1_18", "no": 18, "nis": "10351.24", "name": "MARSAA ALIFIA", "gender": "P"}, {"id": "st_xii-1_19", "no": 19, "nis": "10352.24", "name": "MAULANA ARSYADA SHODIQ", "gender": "L"}, {"id": "st_xii-1_20", "no": 20, "nis": "10353.24", "name": "MEDINA PANGESTU", "gender": "P"}, {"id": "st_xii-1_21", "no": 21, "nis": "10361.24", "name": "MOCHAMAD RIFKI ALKAYSAN", "gender": "L"}, {"id": "st_xii-1_22", "no": 22, "nis": "10362.24", "name": "MOCHAMAD TSALASA TEGAR WIBOWO", "gender": "L"}, {"id": "st_xii-1_23", "no": 23, "nis": "10370.24", "name": "MUHAMAD SABIQ FIRDAUS", "gender": "L"}, {"id": "st_xii-1_24", "no": 24, "nis": "10377.24", "name": "MUHAMMAD 'AQILA ' ABQARYAZHAR FIRDAUSILLAH", "gender": "L"}, {"id": "st_xii-1_25", "no": 25, "nis": "10379.24", "name": "MUHAMMAD ASFA DAVY BYA", "gender": "L"}, {"id": "st_xii-1_26", "no": 26, "nis": "10391.24", "name": "MUHAMMAD NAUFAL", "gender": "L"}, {"id": "st_xii-1_27", "no": 27, "nis": "10399.24", "name": "MUHAMMAD ROSIM ALFATIH", "gender": "L"}, {"id": "st_xii-1_28", "no": 28, "nis": "10428.24", "name": "NUR MAULIDIYA TUZZAHRO", "gender": "P"}, {"id": "st_xii-1_29", "no": 29, "nis": "10454.24", "name": "RR. ARSYILLA LAELLY WHISNU RESWARI", "gender": "P"}, {"id": "st_xii-1_30", "no": 30, "nis": "10457.24", "name": "SALMA KHOIRUNNISA A. RIDHO", "gender": "P"}, {"id": "st_xii-1_31", "no": 31, "nis": "10467.24", "name": "STARLA FEBRIANTI WIJIAYUNINGSIH", "gender": "P"}, {"id": "st_xii-1_32", "no": 32, "nis": "10473.24", "name": "SYAKILA NI'MATUL MAULA", "gender": "P"}, {"id": "st_xii-1_33", "no": 33, "nis": "10489.24", "name": "YASINTHA PUTRI RAMADHANI", "gender": "P"}, {"id": "st_xii-1_34", "no": 34, "nis": "10498.24", "name": "ZAZKIA CHURYATU SOFI", "gender": "P"}], "meetings": []}, {"id": "cls_xii-2", "name": "XII 2", "wali": "Alif Mahbub Zainal F, S.Pd.", "students": [{"id": "st_xii-2_1", "no": 1, "nis": "10226.24", "name": "AHMAD ARIF FANDISYAH PUTRA", "gender": "L"}, {"id": "st_xii-2_2", "no": 2, "nis": "10227.24", "name": "AHMAD ISA ARMUNA", "gender": "L"}, {"id": "st_xii-2_3", "no": 3, "nis": "10233.24", "name": "AKHLISHA SYAFA PUTRA", "gender": "L"}, {"id": "st_xii-2_4", "no": 4, "nis": "10234.24", "name": "AKHMAD AMIN MA'RUF", "gender": "L"}, {"id": "st_xii-2_5", "no": 5, "nis": "10255.24", "name": "ATSNA DZHULFATUSAFIRA", "gender": "P"}, {"id": "st_xii-2_6", "no": 6, "nis": "10257.24", "name": "AULIA SYIFA SETYARINI", "gender": "P"}, {"id": "st_xii-2_7", "no": 7, "nis": "10258.24", "name": "AURORA CHERYL KNIGHTLEY", "gender": "P"}, {"id": "st_xii-2_8", "no": 8, "nis": "10259.24", "name": "AVRILIA RAFIKA PUTRI", "gender": "P"}, {"id": "st_xii-2_9", "no": 9, "nis": "10273.24", "name": "DERIEL FEBRIANSYAH", "gender": "L"}, {"id": "st_xii-2_10", "no": 10, "nis": "10308.24", "name": "GUSTI ARDA RAHMATULLAH", "gender": "L"}, {"id": "st_xii-2_11", "no": 11, "nis": "10329.24", "name": "KEYLA AULIA PURWANINGTYAS", "gender": "P"}, {"id": "st_xii-2_12", "no": 12, "nis": "10337.24", "name": "LAILA GHOLIA", "gender": "P"}, {"id": "st_xii-2_13", "no": 13, "nis": "10338.24", "name": "LAILA KARUNIATUN NISA", "gender": "P"}, {"id": "st_xii-2_14", "no": 14, "nis": "10340.24", "name": "LIDIA GABRIELA ALBERTINA EDOWAI", "gender": "P"}, {"id": "st_xii-2_15", "no": 15, "nis": "10356.24", "name": "MOCH. DESTA ARDIANSYAH", "gender": "L"}, {"id": "st_xii-2_16", "no": 16, "nis": "10372.24", "name": "MUHAMMAD AHNAF FAWWAZ PUTRA", "gender": "L"}, {"id": "st_xii-2_17", "no": 17, "nis": "10382.24", "name": "MUHAMMAD AZZAM AZFAR RIZKY", "gender": "L"}, {"id": "st_xii-2_18", "no": 18, "nis": "10385.24", "name": "MUHAMMAD FARREL RAIS", "gender": "L"}, {"id": "st_xii-2_19", "no": 19, "nis": "10393.24", "name": "MUHAMMAD PAREL REZKEE EDELSTEEN", "gender": "L"}, {"id": "st_xii-2_20", "no": 20, "nis": "10401.24", "name": "MUHAMMAD WIBI PRATAMA", "gender": "L"}, {"id": "st_xii-2_21", "no": 21, "nis": "10412.24", "name": "NADHIRA SHAFIRA", "gender": "P"}, {"id": "st_xii-2_22", "no": 22, "nis": "10419.24", "name": "NASRULLAH ARJUNA FAIZ", "gender": "L"}, {"id": "st_xii-2_23", "no": 23, "nis": "10424.24", "name": "NOVITASARI", "gender": "P"}, {"id": "st_xii-2_24", "no": 24, "nis": "10426.24", "name": "NUR ALIYAH SAMANTHA", "gender": "P"}, {"id": "st_xii-2_25", "no": 25, "nis": "10432.24", "name": "OKTAVIA ANGGRAENI PUJI LESTARI", "gender": "P"}, {"id": "st_xii-2_26", "no": 26, "nis": "10439.24", "name": "RADITYA DANADYAKSA", "gender": "L"}, {"id": "st_xii-2_27", "no": 27, "nis": "10441.24", "name": "RENATA PRAJNA PARAMITHA", "gender": "P"}, {"id": "st_xii-2_28", "no": 28, "nis": "10446.24", "name": "RIFDA LATHIFA SALMA", "gender": "P"}, {"id": "st_xii-2_29", "no": 29, "nis": "10464.24", "name": "SHINTA NABILLA CHAERNI", "gender": "P"}, {"id": "st_xii-2_30", "no": 30, "nis": "10465.24", "name": "SISLIN ENAMBERE", "gender": "P"}, {"id": "st_xii-2_31", "no": 31, "nis": "10469.24", "name": "SUCIATI", "gender": "P"}, {"id": "st_xii-2_32", "no": 32, "nis": "10475.24", "name": "SYFA ANUGERAH OKTAVIA MARYOTO", "gender": "P"}, {"id": "st_xii-2_33", "no": 33, "nis": "10481.24", "name": "TRI BUANA PITALOKA", "gender": "P"}, {"id": "st_xii-2_34", "no": 34, "nis": "10493.24", "name": "ZAHROTUN NISA'", "gender": "P"}], "meetings": []}, {"id": "cls_xii-3", "name": "XII 3", "wali": "Ike Lilis Herawati, S.Pd.", "students": [{"id": "st_xii-3_1", "no": 1, "nis": "10219.24", "name": "ADINDA MAGHDALENA", "gender": "P"}, {"id": "st_xii-3_2", "no": 2, "nis": "10246.24", "name": "ANGGI VIANA", "gender": "P"}, {"id": "st_xii-3_3", "no": 3, "nis": "10247.24", "name": "ANNISA INTAN AYU", "gender": "P"}, {"id": "st_xii-3_4", "no": 4, "nis": "10265.24", "name": "CHINTYA ANANDA SOPUTRO", "gender": "P"}, {"id": "st_xii-3_5", "no": 5, "nis": "10274.24", "name": "DEVYA MAHARANI", "gender": "P"}, {"id": "st_xii-3_6", "no": 6, "nis": "10281.24", "name": "DIMAS NIRMAWAN", "gender": "L"}, {"id": "st_xii-3_7", "no": 7, "nis": "10291.24", "name": "ESMERALDA GRECIA URPON", "gender": "P"}, {"id": "st_xii-3_8", "no": 8, "nis": "10292.24", "name": "EVANGELINA KRISZTINA WIDJAYA", "gender": "P"}, {"id": "st_xii-3_9", "no": 9, "nis": "10301.24", "name": "FYA HIMATUL KAUTSAR", "gender": "P"}, {"id": "st_xii-3_10", "no": 10, "nis": "10303.24", "name": "GERY ANDREA VIOLENT", "gender": "L"}, {"id": "st_xii-3_11", "no": 11, "nis": "10310.24", "name": "HENDRA RAHMAN MAKINO", "gender": "L"}, {"id": "st_xii-3_12", "no": 12, "nis": "10318.24", "name": "IMELIA RAHMADAHNI", "gender": "P"}, {"id": "st_xii-3_13", "no": 13, "nis": "10321.24", "name": "ISNA RAHMAWATI", "gender": "P"}, {"id": "st_xii-3_14", "no": 14, "nis": "10324.24", "name": "JOFFA IBRA TAFAREL", "gender": "L"}, {"id": "st_xii-3_15", "no": 15, "nis": "10326.24", "name": "KANESIA REFANI MARTONO", "gender": "P"}, {"id": "st_xii-3_16", "no": 16, "nis": "10330.24", "name": "KHAILA CHOIRUN NISSA", "gender": "P"}, {"id": "st_xii-3_17", "no": 17, "nis": "10339.24", "name": "LAILATUL ULFA", "gender": "P"}, {"id": "st_xii-3_18", "no": 18, "nis": "10342.24", "name": "LITUHAYU ILLONA QUINN", "gender": "P"}, {"id": "st_xii-3_19", "no": 19, "nis": "10344.24", "name": "M. ERSA YUSRON TAMA", "gender": "L"}, {"id": "st_xii-3_20", "no": 20, "nis": "10346.24", "name": "M. GATTHAN SALEH HUSIN", "gender": "L"}, {"id": "st_xii-3_21", "no": 21, "nis": "10350.24", "name": "MANDALA WIRATAMA", "gender": "L"}, {"id": "st_xii-3_22", "no": 22, "nis": "10400.24", "name": "MUHAMMAD SHOFHID ZULMARNA", "gender": "L"}, {"id": "st_xii-3_23", "no": 23, "nis": "10406.24", "name": "MUSTAFIDUL KHADIQ", "gender": "L"}, {"id": "st_xii-3_24", "no": 24, "nis": "10410.24", "name": "NABILAH NAZALA RAHMA", "gender": "P"}, {"id": "st_xii-3_25", "no": 25, "nis": "10414.24", "name": "NADYA APRILIANA ARTANTI", "gender": "P"}, {"id": "st_xii-3_26", "no": 26, "nis": "10415.24", "name": "NAIL RIZQULLAH SAPUTRA", "gender": "L"}, {"id": "st_xii-3_27", "no": 27, "nis": "10434.24", "name": "OWEN YUHAZ", "gender": "L"}, {"id": "st_xii-3_28", "no": 28, "nis": "10444.24", "name": "REZA ARIYA NOVIANTO", "gender": "L"}, {"id": "st_xii-3_29", "no": 29, "nis": "10459.24", "name": "SALSABILA IZZATI", "gender": "P"}, {"id": "st_xii-3_30", "no": 30, "nis": "10460.24", "name": "SATRIA ERLANGGA", "gender": "L"}, {"id": "st_xii-3_31", "no": 31, "nis": "10466.24", "name": "SITI ROKHIMA", "gender": "P"}, {"id": "st_xii-3_32", "no": 32, "nis": "10479.24", "name": "TREYNATHAN DASTIANNO BUDI SANTOSA", "gender": "L"}, {"id": "st_xii-3_33", "no": 33, "nis": "10494.24", "name": "ZAKIYYAH HUSNA SYAFIQAH", "gender": "P"}, {"id": "st_xii-3_34", "no": 34, "nis": "10497.24", "name": "ZAZKIA CHURYATU SOFA", "gender": "P"}], "meetings": []}, {"id": "cls_xii-4", "name": "XII 4", "wali": "Daryanto, S.Pd.", "students": [{"id": "st_xii-4_1", "no": 1, "nis": "10221.24", "name": "AFFAN HADI PANGESTU", "gender": "L"}, {"id": "st_xii-4_2", "no": 2, "nis": "10237.24", "name": "ALISHA PUSPITA SARI", "gender": "P"}, {"id": "st_xii-4_3", "no": 3, "nis": "10245.24", "name": "ANGGI JOFAN PRATAMA", "gender": "L"}, {"id": "st_xii-4_4", "no": 4, "nis": "10261.24", "name": "BAL'QUIS DWI MELANI", "gender": "P"}, {"id": "st_xii-4_5", "no": 5, "nis": "10270.24", "name": "DAVINA YUMNA RIHADATUL AISY", "gender": "P"}, {"id": "st_xii-4_6", "no": 6, "nis": "10275.24", "name": "DEWI KALISTA", "gender": "P"}, {"id": "st_xii-4_7", "no": 7, "nis": "10277.24", "name": "DEWI SINTA MURTASYA", "gender": "P"}, {"id": "st_xii-4_8", "no": 8, "nis": "10288.24", "name": "ELISA ARISTIVANI", "gender": "P"}, {"id": "st_xii-4_9", "no": 9, "nis": "10290.24", "name": "ERLANGGA DIAZ PRATAMA", "gender": "L"}, {"id": "st_xii-4_10", "no": 10, "nis": "10296.24", "name": "FAURINATA", "gender": "P"}, {"id": "st_xii-4_11", "no": 11, "nis": "10332.24", "name": "KHIZANA RIDHA NAILA", "gender": "P"}, {"id": "st_xii-4_12", "no": 12, "nis": "10335.24", "name": "KINANTI FAYRA ALLYNISA", "gender": "P"}, {"id": "st_xii-4_13", "no": 13, "nis": "10341.24", "name": "LINDA RATNA SARI", "gender": "P"}, {"id": "st_xii-4_14", "no": 14, "nis": "10343.24", "name": "M HAIDAR RAFIF", "gender": "L"}, {"id": "st_xii-4_15", "no": 15, "nis": "10348.24", "name": "M. ZIDNI ILMANSYAH", "gender": "L"}, {"id": "st_xii-4_16", "no": 16, "nis": "10354.24", "name": "MELANI AGUSTIN", "gender": "P"}, {"id": "st_xii-4_17", "no": 17, "nis": "10369.24", "name": "MUHAMAD GALANG FAIZIN", "gender": "L"}, {"id": "st_xii-4_18", "no": 18, "nis": "10376.24", "name": "MUHAMMAD ALIF PUTRA SEPTIANTO", "gender": "L"}, {"id": "st_xii-4_19", "no": 19, "nis": "10380.24", "name": "MUHAMMAD AUFA RIZKI KURNIAWAN", "gender": "L"}, {"id": "st_xii-4_20", "no": 20, "nis": "10392.24", "name": "MUHAMMAD NUR AZKA", "gender": "L"}, {"id": "st_xii-4_21", "no": 21, "nis": "10394.24", "name": "MUHAMMAD RAKA KHAEDAR AL-MUTTAQIEN", "gender": "L"}, {"id": "st_xii-4_22", "no": 22, "nis": "10395.24", "name": "MUHAMMAD RAYFAN RADITYA", "gender": "L"}, {"id": "st_xii-4_23", "no": 23, "nis": "10407.24", "name": "NABILA KHANSA RIZKY MAULIDA", "gender": "P"}, {"id": "st_xii-4_24", "no": 24, "nis": "10423.24", "name": "NISWATUL IZZAH", "gender": "P"}, {"id": "st_xii-4_25", "no": 25, "nis": "10425.24", "name": "NOVIYATI", "gender": "P"}, {"id": "st_xii-4_26", "no": 26, "nis": "10437.24", "name": "PRADITHA IMANUEL AWINERO", "gender": "L"}, {"id": "st_xii-4_27", "no": 27, "nis": "10438.24", "name": "PUTRI RAHMADHANI", "gender": "P"}, {"id": "st_xii-4_28", "no": 28, "nis": "10448.24", "name": "RIRIN ARIANTI", "gender": "P"}, {"id": "st_xii-4_29", "no": 29, "nis": "10451.24", "name": "RIZKI AMALIA SYIFA", "gender": "P"}, {"id": "st_xii-4_30", "no": 30, "nis": "10471.24", "name": "SYAHDA KIRANA ADIANSI", "gender": "P"}, {"id": "st_xii-4_31", "no": 31, "nis": "10478.24", "name": "TIN FAINANI", "gender": "P"}, {"id": "st_xii-4_32", "no": 32, "nis": "10480.24", "name": "TRI AGUS HARYO PAMUNGKAS", "gender": "L"}, {"id": "st_xii-4_33", "no": 33, "nis": "10483.24", "name": "VANIA PUTRI ARDELIA", "gender": "P"}, {"id": "st_xii-4_34", "no": 34, "nis": "10492.24", "name": "ZAHRA AURILLIA PUTRI", "gender": "P"}], "meetings": []}, {"id": "cls_xii-5", "name": "XII 5", "wali": "Dian Septiani, S.Pd.", "students": [{"id": "st_xii-5_1", "no": 1, "nis": "10222.24", "name": "AFFIFAH NITA NIRMALA", "gender": "P"}, {"id": "st_xii-5_2", "no": 2, "nis": "10235.24", "name": "ALFARO ZIDHAN", "gender": "L"}, {"id": "st_xii-5_3", "no": 3, "nis": "10241.24", "name": "ANDIKA AMADA", "gender": "L"}, {"id": "st_xii-5_4", "no": 4, "nis": "10242.24", "name": "ANDIKA MAULANA", "gender": "L"}, {"id": "st_xii-5_5", "no": 5, "nis": "10243.24", "name": "ANDINI AGUSTINA SIAGIAN", "gender": "P"}, {"id": "st_xii-5_6", "no": 6, "nis": "10249.24", "name": "ARDAN APRIYAN NURHADI", "gender": "L"}, {"id": "st_xii-5_7", "no": 7, "nis": "10252.24", "name": "ARLA KANAYYA", "gender": "P"}, {"id": "st_xii-5_8", "no": 8, "nis": "10256.24", "name": "AULIA SOVIANI", "gender": "P"}, {"id": "st_xii-5_9", "no": 9, "nis": "10271.24", "name": "DEBY MINEOLA", "gender": "P"}, {"id": "st_xii-5_10", "no": 10, "nis": "10280.24", "name": "DIMAS BAGUS PERMANA", "gender": "L"}, {"id": "st_xii-5_11", "no": 11, "nis": "10286.24", "name": "EKA NOVALINA", "gender": "P"}, {"id": "st_xii-5_12", "no": 12, "nis": "10297.24", "name": "FAUZI ATA", "gender": "L"}, {"id": "st_xii-5_13", "no": 13, "nis": "10317.24", "name": "IMANIA RACHMAWATI", "gender": "P"}, {"id": "st_xii-5_14", "no": 14, "nis": "10322.24", "name": "ISNAENI AZZAHRO", "gender": "P"}, {"id": "st_xii-5_15", "no": 15, "nis": "10325.24", "name": "JOSE MOURINHO", "gender": "L"}, {"id": "st_xii-5_16", "no": 16, "nis": "10336.24", "name": "KURNIAWAN AJI SAPUTRA", "gender": "L"}, {"id": "st_xii-5_17", "no": 17, "nis": "10345.24", "name": "M. FASLUKI KHAFIDHIN", "gender": "L"}, {"id": "st_xii-5_18", "no": 18, "nis": "10359.24", "name": "MOCHAMAD FEBRIMAN WIDYOKA", "gender": "L"}, {"id": "st_xii-5_19", "no": 19, "nis": "10363.24", "name": "MOHAMAD ILHAM AL FAIRUZ", "gender": "L"}, {"id": "st_xii-5_20", "no": 20, "nis": "10368.24", "name": "MUHAMAD AKBAR ALVARIZI", "gender": "L"}, {"id": "st_xii-5_21", "no": 21, "nis": "10373.24", "name": "MUHAMMAD AL-FATHIR", "gender": "L"}, {"id": "st_xii-5_22", "no": 22, "nis": "10375.24", "name": "MUHAMMAD ALFIAN", "gender": "L"}, {"id": "st_xii-5_23", "no": 23, "nis": "10381.24", "name": "MUHAMMAD AZKA AZKIYA", "gender": "L"}, {"id": "st_xii-5_24", "no": 24, "nis": "10383.24", "name": "MUHAMMAD DAFA ARDI", "gender": "L"}, {"id": "st_xii-5_25", "no": 25, "nis": "10388.24", "name": "MUHAMMAD HAFIDZ RAMADHAN", "gender": "L"}, {"id": "st_xii-5_26", "no": 26, "nis": "10409.24", "name": "NABILAH", "gender": "P"}, {"id": "st_xii-5_27", "no": 27, "nis": "10422.24", "name": "NISMA SYIFA ASSA'ADI", "gender": "P"}, {"id": "st_xii-5_28", "no": 28, "nis": "10429.24", "name": "NUR SHIAM RAMADHANI", "gender": "P"}, {"id": "st_xii-5_29", "no": 29, "nis": "10431.24", "name": "NURUL RISKIANA", "gender": "P"}, {"id": "st_xii-5_30", "no": 30, "nis": "10436.24", "name": "PIPIT NOVITA SARI", "gender": "P"}, {"id": "st_xii-5_31", "no": 31, "nis": "10440.24", "name": "RASYA ISLAMI PASHA", "gender": "L"}, {"id": "st_xii-5_32", "no": 32, "nis": "10445.24", "name": "RIFA MIATI", "gender": "P"}, {"id": "st_xii-5_33", "no": 33, "nis": "10450.24", "name": "RIZKA ARUMILLAH", "gender": "P"}, {"id": "st_xii-5_34", "no": 34, "nis": "10486.24", "name": "WIDYA CAHYA PRASASTI", "gender": "P"}], "meetings": []}, {"id": "cls_xii-6", "name": "XII 6", "wali": "Lelono Handoko, S.Pd.", "students": [{"id": "st_xii-6_1", "no": 1, "nis": "10217.24", "name": "ADAM ERLANGGA", "gender": "L"}, {"id": "st_xii-6_2", "no": 2, "nis": "10250.24", "name": "ARDHIMAS BAGAS PRASETYA", "gender": "L"}, {"id": "st_xii-6_3", "no": 3, "nis": "10251.24", "name": "ARIF SETIAWAN", "gender": "L"}, {"id": "st_xii-6_4", "no": 4, "nis": "10253.24", "name": "ARYA DWI SANTOSA", "gender": "L"}, {"id": "st_xii-6_5", "no": 5, "nis": "10262.24", "name": "BUNGA PAVITA SARI", "gender": "P"}, {"id": "st_xii-6_6", "no": 6, "nis": "10266.24", "name": "CITRA AYU SELLA", "gender": "P"}, {"id": "st_xii-6_7", "no": 7, "nis": "10279.24", "name": "DIMAS ADITYA PRATAMA", "gender": "L"}, {"id": "st_xii-6_8", "no": 8, "nis": "10284.24", "name": "DITA PUSPITA SARI", "gender": "P"}, {"id": "st_xii-6_9", "no": 9, "nis": "10293.24", "name": "FANI RAHMA RAFIF", "gender": "P"}, {"id": "st_xii-6_10", "no": 10, "nis": "10295.24", "name": "FAT'IMATUZ ZAHRO", "gender": "P"}, {"id": "st_xii-6_11", "no": 11, "nis": "10298.24", "name": "FEBRIAN ADI SETIAWAN", "gender": "L"}, {"id": "st_xii-6_12", "no": 12, "nis": "10314.24", "name": "I GEDE RADITYA SURYA NAGARA", "gender": "L"}, {"id": "st_xii-6_13", "no": 13, "nis": "10323.24", "name": "ISTI NURAINI", "gender": "P"}, {"id": "st_xii-6_14", "no": 14, "nis": "10334.24", "name": "KHOIRUL RIZIQ AKBAR", "gender": "L"}, {"id": "st_xii-6_15", "no": 15, "nis": "10358.24", "name": "MOCHAMAD ARVIN SATYA FARRAS", "gender": "L"}, {"id": "st_xii-6_16", "no": 16, "nis": "10366.24", "name": "MUCHAMMAD NOVEL", "gender": "L"}, {"id": "st_xii-6_17", "no": 17, "nis": "10378.24", "name": "MUHAMMAD ARSYANO SYAFIQ", "gender": "L"}, {"id": "st_xii-6_18", "no": 18, "nis": "10390.24", "name": "MUHAMMAD NABIL", "gender": "L"}, {"id": "st_xii-6_19", "no": 19, "nis": "10403.24", "name": "MUHAMMAD ZIDAN", "gender": "L"}, {"id": "st_xii-6_20", "no": 20, "nis": "10405.24", "name": "MUKHAMMAD ROBBET AKROHMAN", "gender": "L"}, {"id": "st_xii-6_21", "no": 21, "nis": "10408.24", "name": "NABILA SYAFANI", "gender": "P"}, {"id": "st_xii-6_22", "no": 22, "nis": "10411.24", "name": "NABILAH TIYAS AMALIA", "gender": "P"}, {"id": "st_xii-6_23", "no": 23, "nis": "10416.24", "name": "NAILA CITRA AULIA", "gender": "P"}, {"id": "st_xii-6_24", "no": 24, "nis": "10418.24", "name": "NAISILA SYARA DIVA", "gender": "P"}, {"id": "st_xii-6_25", "no": 25, "nis": "10427.24", "name": "NUR FAIZIN", "gender": "L"}, {"id": "st_xii-6_26", "no": 26, "nis": "10430.24", "name": "NURUL ATIFAH", "gender": "P"}, {"id": "st_xii-6_27", "no": 27, "nis": "10435.24", "name": "PINK AURA FELISHA", "gender": "P"}, {"id": "st_xii-6_28", "no": 28, "nis": "10472.24", "name": "SYAHRUL ARZAQI GUNAWAN", "gender": "L"}, {"id": "st_xii-6_29", "no": 29, "nis": "10474.24", "name": "SYAKIRA ADILIA PUTRI", "gender": "P"}, {"id": "st_xii-6_30", "no": 30, "nis": "10476.24", "name": "TEGAR ALFIANSYAH", "gender": "L"}, {"id": "st_xii-6_31", "no": 31, "nis": "10482.24", "name": "ULFATUN NISA", "gender": "P"}, {"id": "st_xii-6_32", "no": 32, "nis": "10491.24", "name": "ZAGHLUU SUNNII ARABIY", "gender": "P"}, {"id": "st_xii-6_33", "no": 33, "nis": "10499.24", "name": "ZIL ZIDAN", "gender": "L"}], "meetings": []}, {"id": "cls_xii-7", "name": "XII 7", "wali": "Feni Kusuma Wardani, S.Pd.", "students": [{"id": "st_xii-7_1", "no": 1, "nis": "10220.24", "name": "ADIT AL HUDA", "gender": "L"}, {"id": "st_xii-7_2", "no": 2, "nis": "10225.24", "name": "AGUNG BUDI SETIAWAN", "gender": "L"}, {"id": "st_xii-7_3", "no": 3, "nis": "10232.24", "name": "AKHBAR HAKAM WAHAB", "gender": "L"}, {"id": "st_xii-7_4", "no": 4, "nis": "10244.24", "name": "ANGELIA AMRULLAH", "gender": "P"}, {"id": "st_xii-7_5", "no": 5, "nis": "10260.24", "name": "BALGIS AULIA RATNA PUTRI", "gender": "P"}, {"id": "st_xii-7_6", "no": 6, "nis": "10263.24", "name": "CAHYARANI AURELLIA TARA", "gender": "P"}, {"id": "st_xii-7_7", "no": 7, "nis": "10269.24", "name": "DAVID WELLES", "gender": "L"}, {"id": "st_xii-7_8", "no": 8, "nis": "10272.24", "name": "DEFINA ISLAMI", "gender": "P"}, {"id": "st_xii-7_9", "no": 9, "nis": "10278.24", "name": "DIAN BUDI SULISTIANINGRUM", "gender": "P"}, {"id": "st_xii-7_10", "no": 10, "nis": "10285.24", "name": "DWI ALISA", "gender": "P"}, {"id": "st_xii-7_11", "no": 11, "nis": "10289.24", "name": "ENDRU RAFA RADITYO", "gender": "L"}, {"id": "st_xii-7_12", "no": 12, "nis": "10302.24", "name": "GALANG GEZA MAULANA", "gender": "L"}, {"id": "st_xii-7_13", "no": 13, "nis": "10305.24", "name": "GILANG PRADITA JULIANTO", "gender": "L"}, {"id": "st_xii-7_14", "no": 14, "nis": "10307.24", "name": "GURUH SURYA ABAS", "gender": "L"}, {"id": "st_xii-7_15", "no": 15, "nis": "10313.24", "name": "HOTIMAH", "gender": "P"}, {"id": "st_xii-7_16", "no": 16, "nis": "10333.24", "name": "KHOIRIN TSABITA SYAKIRA", "gender": "P"}, {"id": "st_xii-7_17", "no": 17, "nis": "10347.24", "name": "M. TAMAM WAFA", "gender": "L"}, {"id": "st_xii-7_18", "no": 18, "nis": "10355.24", "name": "MENTARI ANGGUN", "gender": "P"}, {"id": "st_xii-7_19", "no": 19, "nis": "10357.24", "name": "MOCH. NAUFAL BAQHIS RINANTO", "gender": "L"}, {"id": "st_xii-7_20", "no": 20, "nis": "10360.24", "name": "MOCHAMAD HAMZAH", "gender": "L"}, {"id": "st_xii-7_21", "no": 21, "nis": "10365.24", "name": "MOHAMMAD DANIYAL FARKHAN", "gender": "L"}, {"id": "st_xii-7_22", "no": 22, "nis": "10384.24", "name": "MUHAMMAD FAJAR BAGUS WIBOWO", "gender": "L"}, {"id": "st_xii-7_23", "no": 23, "nis": "10404.24", "name": "MUKHAMMAD FIRZA ALHABSYI", "gender": "L"}, {"id": "st_xii-7_24", "no": 24, "nis": "10420.24", "name": "NASYWA HIDAYATUN NISA", "gender": "P"}, {"id": "st_xii-7_25", "no": 25, "nis": "10421.24", "name": "NAUFAL ABIYI APRILIAN", "gender": "L"}, {"id": "st_xii-7_26", "no": 26, "nis": "10442.24", "name": "REVINA FEBI SAFARTY", "gender": "P"}, {"id": "st_xii-7_27", "no": 27, "nis": "10447.24", "name": "RIRIN AMANDA", "gender": "P"}, {"id": "st_xii-7_28", "no": 28, "nis": "10449.24", "name": "RISQA ROHMATUL TANIA", "gender": "P"}, {"id": "st_xii-7_29", "no": 29, "nis": "10452.24", "name": "RIZKY RAMADHANI", "gender": "L"}, {"id": "st_xii-7_30", "no": 30, "nis": "10461.24", "name": "SAYYIDUL BANGKIT ABUM", "gender": "L"}, {"id": "st_xii-7_31", "no": 31, "nis": "10477.24", "name": "TEJA KUSUMA", "gender": "L"}, {"id": "st_xii-7_32", "no": 32, "nis": "10485.24", "name": "VENNY CHUA", "gender": "P"}, {"id": "st_xii-7_33", "no": 33, "nis": "10490.24", "name": "YUNIAR PURNOMO", "gender": "P"}, {"id": "st_xii-7_34", "no": 34, "nis": "10500.24", "name": "ZUROTUN AINI", "gender": "P"}], "meetings": []}, {"id": "cls_xii-8", "name": "XII 8", "wali": "Prasifita Finisha Khodijah, S.Pd.", "students": [{"id": "st_xii-8_1", "no": 1, "nis": "10224.24", "name": "AGITA GUSTINA", "gender": "P"}, {"id": "st_xii-8_2", "no": 2, "nis": "10236.24", "name": "ALIEF RAHMAN MAULA", "gender": "L"}, {"id": "st_xii-8_3", "no": 3, "nis": "10254.24", "name": "ATIKAH AZARIA", "gender": "P"}, {"id": "st_xii-8_4", "no": 4, "nis": "10264.24", "name": "CHAIRUN NISA", "gender": "P"}, {"id": "st_xii-8_5", "no": 5, "nis": "10268.24", "name": "DANIEL GIANTARA", "gender": "L"}, {"id": "st_xii-8_6", "no": 6, "nis": "10282.24", "name": "DINI YUNITA", "gender": "P"}, {"id": "st_xii-8_7", "no": 7, "nis": "10294.24", "name": "FAREL DWI ALEXANDRA", "gender": "L"}, {"id": "st_xii-8_8", "no": 8, "nis": "10300.24", "name": "FUZTI NADIA", "gender": "P"}, {"id": "st_xii-8_9", "no": 9, "nis": "10306.24", "name": "GUNTUR SURYA ABAS", "gender": "L"}, {"id": "st_xii-8_10", "no": 10, "nis": "10309.24", "name": "HELMI ARDI SAPUTRA", "gender": "L"}, {"id": "st_xii-8_11", "no": 11, "nis": "10312.24", "name": "HERU AL HAFFIED", "gender": "L"}, {"id": "st_xii-8_12", "no": 12, "nis": "10316.24", "name": "IKE ELISA PUTRI", "gender": "P"}, {"id": "st_xii-8_13", "no": 13, "nis": "10319.24", "name": "INDRA PUTRA", "gender": "L"}, {"id": "st_xii-8_14", "no": 14, "nis": "10320.24", "name": "INTAN SURAYA", "gender": "P"}, {"id": "st_xii-8_15", "no": 15, "nis": "10331.24", "name": "KHANAYA FEBRIANTI", "gender": "P"}, {"id": "st_xii-8_16", "no": 16, "nis": "10364.24", "name": "MOHAMMAD ADITYA MAULANA", "gender": "L"}, {"id": "st_xii-8_17", "no": 17, "nis": "10374.24", "name": "MUHAMMAD ALFHAN SUKRON", "gender": "L"}, {"id": "st_xii-8_18", "no": 18, "nis": "10386.24", "name": "MUHAMMAD FATHIR RIYANTO", "gender": "L"}, {"id": "st_xii-8_19", "no": 19, "nis": "10387.24", "name": "MUHAMMAD FITROH AS. SHIDIQ", "gender": "L"}, {"id": "st_xii-8_20", "no": 20, "nis": "10389.24", "name": "MUHAMMAD IRKHAM", "gender": "L"}, {"id": "st_xii-8_21", "no": 21, "nis": "10396.24", "name": "MUHAMMAD RIFKI", "gender": "L"}, {"id": "st_xii-8_22", "no": 22, "nis": "10397.24", "name": "MUHAMMAD RIZKY ADITYA", "gender": "L"}, {"id": "st_xii-8_23", "no": 23, "nis": "10398.24", "name": "MUHAMMAD RIZQI", "gender": "L"}, {"id": "st_xii-8_24", "no": 24, "nis": "10417.24", "name": "NA'ILAH AZZAHRA", "gender": "P"}, {"id": "st_xii-8_25", "no": 25, "nis": "10413.24", "name": "NADIN ROHANA", "gender": "P"}, {"id": "st_xii-8_26", "no": 26, "nis": "10433.24", "name": "OKTAVIANA MARGARETA", "gender": "P"}, {"id": "st_xii-8_27", "no": 27, "nis": "10443.24", "name": "REYNO RIZKY ISMANIDA", "gender": "L"}, {"id": "st_xii-8_28", "no": 28, "nis": "10453.24", "name": "ROIHAN AZIZ", "gender": "L"}, {"id": "st_xii-8_29", "no": 29, "nis": "10455.24", "name": "SABIAN ADIKA RAHMAN", "gender": "L"}, {"id": "st_xii-8_30", "no": 30, "nis": "10458.24", "name": "SALSABILA", "gender": "P"}, {"id": "st_xii-8_31", "no": 31, "nis": "10462.24", "name": "SELVI RIA ASTUTIANA", "gender": "P"}, {"id": "st_xii-8_32", "no": 32, "nis": "10463.24", "name": "SHABRINA AGUSTIN DEKA TRI SOMAYAH", "gender": "P"}, {"id": "st_xii-8_33", "no": 33, "nis": "10468.24", "name": "STEVEN CHRISTIAN", "gender": "L"}, {"id": "st_xii-8_34", "no": 34, "nis": "10495.24", "name": "ZALIKA AFARIN", "gender": "P"}], "meetings": []}];

/* ---------- STATE ---------- */
let state = null;
let charts = {}; // simpan instance Chart.js supaya bisa di-destroy sebelum re-render
let pendingConfirmAction = null;
let activeMeetingId = null;   // dipakai saat halaman absensi dibuka
let activeStudentId = null;   // dipakai saat halaman detail siswa dibuka
let autosaveTimer = null;

/* ---------- UTIL ---------- */
function uid(prefix){ return prefix + '_' + Date.now().toString(36) + Math.random().toString(36).slice(2,7); }

function defaultState(){
  return {
    profile:{ nama:'', nip:'', mapel:'', tahun:'', semester:'Ganjil' },
    classes:[],
    currentClassId:null,
    theme:'light'
  };
}

function getCurrentClass(){
  return state.classes.find(c=>c.id===state.currentClassId) || null;
}

/* ---------- STORAGE ---------- */
async function loadState(){
  if(!isConfigured_()){
    showToast('APPS_SCRIPT_URL belum diisi. Lihat CARA_DEPLOY.md untuk memasang backend Google Apps Script.', 'error');
    state = buildSeedState();
    return;
  }
  try{
    const res = await fetch(APPS_SCRIPT_URL, { method:'GET' });
    if(!res.ok) throw new Error('HTTP ' + res.status);
    const payload = await res.json();
    if(!payload.success) throw new Error(payload.error || 'Gagal memuat data');

    if(payload.data && payload.data.classes && payload.data.classes.length){
      state = payload.data;
    } else {
      // Server masih kosong -> kirim data awal (seed) hasil import Excel
      state = buildSeedState();
      await saveState(false);
    }
  }catch(e){
    console.error('Gagal memuat data dari server:', e);
    showToast('Gagal terhubung ke server (Google Apps Script). Memakai data sementara di perangkat ini saja.', 'error');
    state = buildSeedState();
  }
  if(!state.classes) state.classes = [];
  if(!state.profile) state.profile = defaultState().profile;
  if(!state.currentClassId && state.classes.length) state.currentClassId = state.classes[0].id;
}

function isConfigured_(){
  return typeof APPS_SCRIPT_URL === 'string' && APPS_SCRIPT_URL.startsWith('http');
}

function buildSeedState(){
  const s = defaultState();
  s.profile = { nama:'', nip:'', mapel:'', tahun:'2026/2027', semester:'Ganjil' };
  s.classes = JSON.parse(JSON.stringify(SEED_CLASSES));
  s.currentClassId = s.classes.length ? s.classes[0].id : null;
  return s;
}

async function saveState(showIndicator=true){
  if(!isConfigured_()) return;
  if(showIndicator) setAutosaveIndicator('saving');
  try{
    // Body dikirim sebagai text/plain (bukan application/json) supaya browser
    // tidak melakukan CORS preflight, yang tidak didukung Apps Script Web App.
    const res = await fetch(APPS_SCRIPT_URL, { method:'POST', body: JSON.stringify(state) });
    if(!res.ok) throw new Error('HTTP ' + res.status);
    const payload = await res.json();
    if(!payload.success) throw new Error(payload.error || 'Gagal menyimpan');
    if(showIndicator){
      clearTimeout(autosaveTimer);
      autosaveTimer = setTimeout(()=> setAutosaveIndicator('saved'), 350);
    }
  }catch(e){
    console.error(e);
    setAutosaveIndicator('error');
    showToast('Gagal menyimpan ke server. Periksa koneksi internet dan URL Apps Script Anda.', 'error');
  }
}

function setAutosaveIndicator(mode){
  const el = document.getElementById('autosaveIndicator');
  if(!el) return;
  el.classList.remove('saving','error-indicator');
  if(mode==='saving'){
    el.classList.add('saving');
    el.innerHTML = '<i class="fa-solid fa-arrows-rotate fa-spin"></i> Menyinkronkan...';
  }else if(mode==='error'){
    el.classList.add('error-indicator');
    el.innerHTML = '<i class="fa-solid fa-triangle-exclamation"></i> Gagal sync';
  }else{
    el.innerHTML = '<i class="fa-solid fa-circle-check"></i> Tersinkron';
  }
}

/* ---------- TOAST ---------- */
function showToast(msg, type='info'){
  const container = document.getElementById('toastContainer');
  const div = document.createElement('div');
  div.className = 'app-toast ' + (type==='success'?'success':type==='error'?'error':'');
  div.innerHTML = msg;
  container.appendChild(div);
  setTimeout(()=>{ div.style.opacity='0'; div.style.transition='opacity .3s'; setTimeout(()=>div.remove(),300); }, 2800);
}

/* ---------- CONFIRM MODAL ---------- */
function askConfirm(message, onYes){
  document.getElementById('confirmMessage').textContent = message;
  pendingConfirmAction = onYes;
  new bootstrap.Modal(document.getElementById('modalConfirm')).show();
}
document.getElementById('btnConfirmYes').addEventListener('click', ()=>{
  if(pendingConfirmAction) pendingConfirmAction();
  pendingConfirmAction = null;
  bootstrap.Modal.getInstance(document.getElementById('modalConfirm')).hide();
});

/* ===========================================================
   NAVIGASI
   =========================================================== */
const PAGE_TITLES = {
  dashboard:'Dashboard', jurnal:'Jurnal Mengajar', absensi:'Absensi',
  rekap:'Rekap Kehadiran', 'detail-siswa':'Detail Siswa', siswa:'Data Siswa', profil:'Profil & Kelas'
};

function goToPage(pageId){
  document.querySelectorAll('.page').forEach(p=>p.classList.add('d-none'));
  const target = document.getElementById('page-'+pageId);
  if(target) target.classList.remove('d-none');
  document.getElementById('topbarTitle').textContent = PAGE_TITLES[pageId] || '';
  document.querySelectorAll('.nav-link').forEach(a=>a.classList.remove('active'));
  const navLink = document.querySelector(`.nav-link[data-page="${pageId}"]`);
  if(navLink) navLink.classList.add('active');
  document.getElementById('sidebar').classList.remove('open');

  if(pageId==='dashboard') renderDashboard();
  if(pageId==='jurnal') renderJurnal();
  if(pageId==='rekap') renderRekap();
  if(pageId==='siswa') renderSiswa();
  if(pageId==='profil') renderProfil();
}

document.querySelectorAll('.nav-link').forEach(link=>{
  link.addEventListener('click', e=>{
    e.preventDefault();
    goToPage(link.dataset.page);
  });
});
document.getElementById('hamburgerBtn').addEventListener('click', ()=>{
  document.getElementById('sidebar').classList.toggle('open');
});

/* ===========================================================
   DARK MODE
   =========================================================== */
function applyTheme(){
  document.documentElement.setAttribute('data-theme', state.theme);
  const btn = document.getElementById('darkModeToggle');
  btn.innerHTML = state.theme==='dark'
    ? '<i class="fa-solid fa-sun"></i> <span>Mode Terang</span>'
    : '<i class="fa-solid fa-moon"></i> <span>Mode Gelap</span>';
}
document.getElementById('darkModeToggle').addEventListener('click', ()=>{
  state.theme = state.theme==='dark' ? 'light' : 'dark';
  applyTheme();
  saveState(false);
});

/* ===========================================================
   CLASS SWITCHER
   =========================================================== */
function renderClassSwitcher(){
  const sel = document.getElementById('classSwitcher');
  sel.innerHTML = '';
  if(state.classes.length===0){
    sel.innerHTML = '<option value="">Belum ada kelas</option>';
    return;
  }
  state.classes.forEach(c=>{
    const opt = document.createElement('option');
    opt.value = c.id; opt.textContent = c.name;
    if(c.id===state.currentClassId) opt.selected = true;
    sel.appendChild(opt);
  });
}
document.getElementById('classSwitcher').addEventListener('change', e=>{
  state.currentClassId = e.target.value;
  saveState(false);
  refreshCurrentPage();
});

function refreshCurrentPage(){
  const visible = document.querySelector('.page:not(.d-none)');
  if(!visible) return;
  const pid = visible.id.replace('page-','');
  goToPage(pid);
}

/* ===========================================================
   DASHBOARD
   =========================================================== */
function computeClassStats(cls){
  const totals = {H:0,S:0,I:0,A:0,D:0};
  cls.meetings.forEach(m=>{
    cls.students.forEach(s=>{
      const st = m.attendance[s.id] || 'H';
      totals[st] = (totals[st]||0)+1;
    });
  });
  const totalTally = Object.values(totals).reduce((a,b)=>a+b,0);
  const pctHadir = totalTally>0 ? (totals.H/totalTally*100) : 0;
  return {totals, pctHadir};
}

function renderDashboard(){
  const cls = getCurrentClass();
  const cardsBox = document.getElementById('dashboardCards');

  if(!cls){
    cardsBox.innerHTML = `<div class="panel" style="grid-column:1/-1">
      <p class="text-muted mb-0">Belum ada kelas. Silakan tambah kelas terlebih dahulu di menu <strong>Profil &amp; Kelas</strong>.</p>
    </div>`;
    destroyChart('chartClassAttendance'); destroyChart('chartMeetingTrend');
    document.getElementById('bestStudentsList').innerHTML='';
    document.getElementById('worstStudentsList').innerHTML='';
    return;
  }

  const {totals, pctHadir} = computeClassStats(cls);

  const cardsData = [
    {icon:'fa-calendar-check', color:'var(--primary)', bg:'var(--primary-light)', value:cls.meetings.length, label:'Jumlah Pertemuan'},
    {icon:'fa-user-graduate', color:'#0f766e', bg:'#ccfbf1', value:cls.students.length, label:'Jumlah Siswa'},
    {icon:'fa-percent', color:'var(--h-color)', bg:'var(--h-bg)', value:pctHadir.toFixed(1)+'%', label:'Persentase Kehadiran'},
    {icon:'fa-circle-xmark', color:'var(--a-color)', bg:'var(--a-bg)', value:totals.A||0, label:'Jumlah Alpha'},
    {icon:'fa-file-signature', color:'var(--i-color)', bg:'var(--i-bg)', value:totals.I||0, label:'Jumlah Izin'},
    {icon:'fa-briefcase-medical', color:'var(--s-color)', bg:'var(--s-bg)', value:totals.S||0, label:'Jumlah Sakit'},
    {icon:'fa-hand', color:'var(--d-color)', bg:'var(--d-bg)', value:totals.D||0, label:'Jumlah Dispensasi'},
  ];
  cardsBox.innerHTML = cardsData.map(c=>`
    <div class="stat-card">
      <div class="icon" style="background:${c.bg};color:${c.color}"><i class="fa-solid ${c.icon}"></i></div>
      <div class="value">${c.value}</div>
      <div class="label">${c.label}</div>
    </div>`).join('');

  // Chart: rekap kehadiran keseluruhan kelas (pie/doughnut)
  destroyChart('chartClassAttendance');
  const ctx1 = document.getElementById('chartClassAttendance').getContext('2d');
  charts.chartClassAttendance = new Chart(ctx1, {
    type:'doughnut',
    data:{
      labels:['Hadir','Sakit','Izin','Alpha','Dispensasi'],
      datasets:[{ data:[totals.H,totals.S,totals.I,totals.A,totals.D],
        backgroundColor:['#16a34a','#ca8a04','#2563eb','#dc2626','#9333ea'] }]
    },
    options:{ plugins:{legend:{position:'bottom'}}, maintainAspectRatio:true }
  });

  // Chart: tren persentase hadir tiap pertemuan
  destroyChart('chartMeetingTrend');
  const sortedMeetings = [...cls.meetings].sort((a,b)=> a.no-b.no);
  const labels = sortedMeetings.map(m=>'P'+m.no);
  const dataPct = sortedMeetings.map(m=>{
    let h=0;
    cls.students.forEach(s=>{ if((m.attendance[s.id]||'H')==='H') h++; });
    return cls.students.length ? (h/cls.students.length*100) : 0;
  });
  const ctx2 = document.getElementById('chartMeetingTrend').getContext('2d');
  charts.chartMeetingTrend = new Chart(ctx2, {
    type:'line',
    data:{ labels, datasets:[{ label:'% Hadir', data:dataPct, borderColor:'#2563eb',
      backgroundColor:'rgba(37,99,235,0.15)', tension:.3, fill:true }] },
    options:{ scales:{ y:{min:0,max:100} }, plugins:{legend:{display:false}} }
  });

  // Best / worst list
  const perStudent = cls.students.map(s=>{
    const tally = {H:0,S:0,I:0,A:0,D:0};
    cls.meetings.forEach(m=>{ const st = m.attendance[s.id]||'H'; tally[st]++; });
    const total = cls.meetings.length || 1;
    return { s, pct: (tally.H/total*100), alpha: tally.A };
  });
  const best = [...perStudent].sort((a,b)=>b.pct-a.pct).slice(0,5);
  const worst = [...perStudent].sort((a,b)=>b.alpha-a.alpha).slice(0,5);

  document.getElementById('bestStudentsList').innerHTML = best.length ? best.map((x,i)=>`
    <div class="mini-list-item"><span><span class="rank">#${i+1}</span>${escapeHtml(x.s.name)}</span><strong>${x.pct.toFixed(0)}%</strong></div>
  `).join('') : '<p class="text-muted mb-0">Belum ada data.</p>';

  document.getElementById('worstStudentsList').innerHTML = worst.length ? worst.map((x,i)=>`
    <div class="mini-list-item"><span><span class="rank">#${i+1}</span>${escapeHtml(x.s.name)}</span><strong>${x.alpha} Alpha</strong></div>
  `).join('') : '<p class="text-muted mb-0">Belum ada data.</p>';
}

function destroyChart(id){
  if(charts[id]){ charts[id].destroy(); delete charts[id]; }
}

function escapeHtml(str){
  return String(str??'').replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

/* ===========================================================
   JURNAL MENGAJAR
   =========================================================== */
function renderJurnal(){
  const cls = getCurrentClass();
  const tbody = document.querySelector('#tableJurnal tbody');
  tbody.innerHTML = '';
  if(!cls){
    tbody.innerHTML = '<tr><td colspan="6" class="text-muted text-center py-4">Pilih atau tambah kelas terlebih dahulu.</td></tr>';
    return;
  }
  const keyword = (document.getElementById('searchJurnal').value||'').toLowerCase();
  const sorted = [...cls.meetings].sort((a,b)=> a.no-b.no);

  sorted.filter(m=> m.materi.toLowerCase().includes(keyword)).forEach((m,idx)=>{
    const dateObj = new Date(m.date+'T00:00:00');
    const hari = HARI_ID[dateObj.getDay()];
    const attendanceSummary = summarizeAttendance(cls, m);
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${idx+1}</td>
      <td>${hari}, ${formatDate(m.date)}</td>
      <td>Ke-${m.no}</td>
      <td style="max-width:280px;white-space:pre-wrap;">${escapeHtml(m.materi)}</td>
      <td><div class="attendance-mini">${attendanceSummary}</div></td>
      <td>
        <button class="btn btn-sm btn-outline-primary" data-action="absen" data-id="${m.id}" title="Isi/Lihat Absensi"><i class="fa-solid fa-clipboard-check"></i></button>
        <button class="btn btn-sm btn-outline-secondary" data-action="edit" data-id="${m.id}" title="Edit"><i class="fa-solid fa-pen"></i></button>
        <button class="btn btn-sm btn-outline-danger" data-action="hapus" data-id="${m.id}" title="Hapus"><i class="fa-solid fa-trash"></i></button>
      </td>`;
    tbody.appendChild(tr);
  });

  if(sorted.length===0){
    tbody.innerHTML = '<tr><td colspan="6" class="text-muted text-center py-4">Belum ada pertemuan. Klik "Tambah Pertemuan".</td></tr>';
  }

  tbody.querySelectorAll('button').forEach(btn=>{
    btn.addEventListener('click', ()=>{
      const id = btn.dataset.id;
      const action = btn.dataset.action;
      if(action==='absen') openAbsensi(id);
      if(action==='edit') openMeetingModal(id);
      if(action==='hapus'){
        askConfirm('Hapus pertemuan ini beserta data absensinya?', ()=>{
          cls.meetings = cls.meetings.filter(m=>m.id!==id);
          saveState();
          renderJurnal();
          showToast('Pertemuan berhasil dihapus.', 'success');
        });
      }
    });
  });
}

function summarizeAttendance(cls, meeting){
  const tally = {H:0,S:0,I:0,A:0,D:0};
  cls.students.forEach(s=>{ const st = meeting.attendance[s.id]||'H'; tally[st]++; });
  return STATUS_LIST.map(st=> tally[st] ? `<span class="status-badge status-${st}">${st} ${tally[st]}</span>` : '').join('');
}

function formatDate(isoDate){
  if(!isoDate) return '-';
  const [y,m,d] = isoDate.split('-');
  return `${d}-${m}-${y}`;
}

document.getElementById('searchJurnal').addEventListener('input', renderJurnal);

/* ---- Modal Pertemuan (Tambah/Edit) ---- */
const modalPertemuanEl = document.getElementById('modalPertemuan');
const modalPertemuan = new bootstrap.Modal(modalPertemuanEl);

document.getElementById('btnTambahPertemuan').addEventListener('click', ()=>{
  if(!getCurrentClass()){ showToast('Tambah/pilih kelas terlebih dahulu.', 'error'); return; }
  openMeetingModal(null);
});

function openMeetingModal(meetingId){
  const cls = getCurrentClass();
  document.getElementById('meetingEditId').value = meetingId || '';
  if(meetingId){
    const m = cls.meetings.find(x=>x.id===meetingId);
    document.getElementById('modalPertemuanTitle').textContent = 'Edit Pertemuan';
    document.getElementById('meetingDate').value = m.date;
    document.getElementById('meetingNumber').value = m.no;
    document.getElementById('meetingMateri').value = m.materi;
  } else {
    document.getElementById('modalPertemuanTitle').textContent = 'Tambah Pertemuan';
    document.getElementById('meetingDate').value = '';
    document.getElementById('meetingNumber').value = (cls.meetings.length + 1);
    document.getElementById('meetingMateri').value = '';
  }
  updateDayField();
  modalPertemuan.show();
}
document.getElementById('meetingDate').addEventListener('change', updateDayField);
function updateDayField(){
  const val = document.getElementById('meetingDate').value;
  const dayField = document.getElementById('meetingDay');
  if(val){
    const d = new Date(val+'T00:00:00');
    dayField.value = HARI_ID[d.getDay()];
  } else {
    dayField.value = '';
  }
}

document.getElementById('btnSimpanPertemuan').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  const id = document.getElementById('meetingEditId').value;
  const date = document.getElementById('meetingDate').value;
  const no = parseInt(document.getElementById('meetingNumber').value, 10);
  const materi = document.getElementById('meetingMateri').value.trim();

  if(!date){ showToast('Tanggal wajib diisi.', 'error'); return; }
  if(!materi){ showToast('Materi tidak boleh kosong.', 'error'); return; }
  if(!no || no < 1){ showToast('Pertemuan ke harus diisi dengan angka valid.', 'error'); return; }

  // validasi: tidak boleh ada dua jurnal pada tanggal yang sama
  const dupDate = cls.meetings.find(m => m.date === date && m.id !== id);
  if(dupDate){ showToast('Sudah ada jurnal pada tanggal tersebut.', 'error'); return; }

  // validasi: pertemuan harus berurutan (tidak boleh duplikat nomor)
  const dupNo = cls.meetings.find(m => m.no === no && m.id !== id);
  if(dupNo){ showToast('Nomor pertemuan tersebut sudah digunakan.', 'error'); return; }

  if(id){
    const m = cls.meetings.find(x=>x.id===id);
    m.date = date; m.no = no; m.materi = materi;
  } else {
    cls.meetings.push({ id: uid('mt'), date, no, materi, attendance:{} });
  }
  saveState();
  modalPertemuan.hide();
  renderJurnal();
  showToast('Pertemuan berhasil disimpan.', 'success');
});

document.getElementById('btnKembaliJurnal').addEventListener('click', ()=> goToPage('jurnal'));

/* ===========================================================
   ABSENSI PER PERTEMUAN
   =========================================================== */
function openAbsensi(meetingId){
  activeMeetingId = meetingId;
  goToPage('absensi');
}

function renderAbsensi(){
  const cls = getCurrentClass();
  const m = cls?.meetings.find(x=>x.id===activeMeetingId);
  if(!cls || !m){ goToPage('jurnal'); return; }

  const dateObj = new Date(m.date+'T00:00:00');
  document.getElementById('absensiTitle').textContent =
    `Absensi Pertemuan Ke-${m.no} — ${HARI_ID[dateObj.getDay()]}, ${formatDate(m.date)}`;

  const tbody = document.querySelector('#tableAbsensi tbody');
  tbody.innerHTML = '';
  [...cls.students].sort((a,b)=>a.no-b.no).forEach((s,idx)=>{
    const status = m.attendance[s.id] || 'H';
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${idx+1}</td>
      <td>${escapeHtml(s.name)}</td>
      <td>
        <select class="form-select form-select-sm status-select status-${status}" data-student="${s.id}">
          ${STATUS_LIST.map(st=>`<option value="${st}" ${st===status?'selected':''}>${STATUS_LABEL[st]} (${st})</option>`).join('')}
        </select>
      </td>`;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll('select').forEach(sel=>{
    sel.addEventListener('change', ()=>{
      sel.className = 'form-select form-select-sm status-select status-' + sel.value;
    });
  });
}

document.getElementById('btnSimpanAbsensi').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  const m = cls.meetings.find(x=>x.id===activeMeetingId);
  document.querySelectorAll('#tableAbsensi select').forEach(sel=>{
    m.attendance[sel.dataset.student] = sel.value;
  });
  saveState();
  showToast('Absensi berhasil disimpan.', 'success');
  goToPage('jurnal');
});

/* ===========================================================
   REKAP KEHADIRAN
   =========================================================== */
function renderRekap(){
  const cls = getCurrentClass();
  const tbody = document.querySelector('#tableRekap tbody');
  tbody.innerHTML = '';
  if(!cls){ tbody.innerHTML = '<tr><td colspan="8" class="text-muted text-center py-4">Pilih kelas terlebih dahulu.</td></tr>'; return; }

  const keyword = (document.getElementById('searchRekap').value||'').toLowerCase();
  const rows = [...cls.students].sort((a,b)=>a.no-b.no)
    .filter(s=> s.name.toLowerCase().includes(keyword));

  rows.forEach((s,idx)=>{
    const tally = {H:0,S:0,I:0,A:0,D:0};
    cls.meetings.forEach(m=>{ const st = m.attendance[s.id]||'H'; tally[st]++; });
    const total = cls.meetings.length || 1;
    const pct = (tally.H/total*100).toFixed(1);
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${idx+1}</td>
      <td><span class="student-link" data-id="${s.id}">${escapeHtml(s.name)}</span></td>
      <td>${tally.H}</td><td>${tally.S}</td><td>${tally.I}</td><td>${tally.A}</td><td>${tally.D}</td>
      <td><strong>${pct}%</strong></td>`;
    tbody.appendChild(tr);
  });

  if(rows.length===0){
    tbody.innerHTML = '<tr><td colspan="8" class="text-muted text-center py-4">Tidak ada data siswa.</td></tr>';
  }

  tbody.querySelectorAll('.student-link').forEach(el=>{
    el.addEventListener('click', ()=>{
      activeStudentId = el.dataset.id;
      goToPage('detail-siswa');
    });
  });
}
document.getElementById('searchRekap').addEventListener('input', renderRekap);

/* ===========================================================
   DETAIL SISWA
   =========================================================== */
function renderDetailSiswa(){
  const cls = getCurrentClass();
  const s = cls?.students.find(x=>x.id===activeStudentId);
  if(!cls || !s){ goToPage('rekap'); return; }

  document.getElementById('studentDetailInfo').innerHTML = `
    <div><strong>Nama</strong>${escapeHtml(s.name)}</div>
    <div><strong>Nomor Absen</strong>${s.no}</div>
    <div><strong>NIS/NISN</strong>${escapeHtml(s.nis || '-')}</div>
    <div><strong>Jenis Kelamin</strong>${s.gender==='P'?'Perempuan':'Laki-laki'}</div>
  `;

  const tally = {H:0,S:0,I:0,A:0,D:0};
  const sortedM = [...cls.meetings].sort((a,b)=>a.no-b.no);
  sortedM.forEach(m=>{ const st = m.attendance[s.id]||'H'; tally[st]++; });

  destroyChart('chartStudentDetail');
  const ctx = document.getElementById('chartStudentDetail').getContext('2d');
  charts.chartStudentDetail = new Chart(ctx, {
    type:'bar',
    data:{ labels:['Hadir','Sakit','Izin','Alpha','Dispensasi'],
      datasets:[{ label:'Jumlah', data:[tally.H,tally.S,tally.I,tally.A,tally.D],
        backgroundColor:['#16a34a','#ca8a04','#2563eb','#dc2626','#9333ea'] }] },
    options:{ plugins:{legend:{display:false}}, scales:{ y:{beginAtZero:true, ticks:{stepSize:1}} } }
  });

  const body = document.getElementById('studentHistoryBody');
  body.innerHTML = sortedM.map(m=>{
    const st = m.attendance[s.id] || 'H';
    const d = new Date(m.date+'T00:00:00');
    return `<tr><td>Ke-${m.no}</td><td>${HARI_ID[d.getDay()]}, ${formatDate(m.date)}</td>
      <td style="max-width:260px;">${escapeHtml(m.materi)}</td>
      <td><span class="status-badge status-${st}">${STATUS_LABEL[st]}</span></td></tr>`;
  }).join('') || '<tr><td colspan="4" class="text-muted text-center py-3">Belum ada riwayat.</td></tr>';
}
document.getElementById('btnKembaliSiswa').addEventListener('click', ()=> goToPage('rekap'));

/* ===========================================================
   DATA SISWA
   =========================================================== */
function renderSiswa(){
  const cls = getCurrentClass();
  const tbody = document.getElementById('tableSiswaBody');
  tbody.innerHTML = '';
  if(!cls){ tbody.innerHTML = '<tr><td colspan="5" class="text-muted text-center py-4">Pilih kelas terlebih dahulu.</td></tr>'; return; }

  const keyword = (document.getElementById('searchSiswa').value||'').toLowerCase();
  const rows = [...cls.students].sort((a,b)=>a.no-b.no).filter(s=>s.name.toLowerCase().includes(keyword));

  rows.forEach(s=>{
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${s.no}</td><td>${escapeHtml(s.nis||'-')}</td><td>${escapeHtml(s.name)}</td>
      <td>${s.gender==='P'?'Perempuan':'Laki-laki'}</td>
      <td>
        <button class="btn btn-sm btn-outline-secondary" data-action="edit" data-id="${s.id}"><i class="fa-solid fa-pen"></i></button>
        <button class="btn btn-sm btn-outline-danger" data-action="hapus" data-id="${s.id}"><i class="fa-solid fa-trash"></i></button>
      </td>`;
    tbody.appendChild(tr);
  });
  if(rows.length===0){ tbody.innerHTML = '<tr><td colspan="5" class="text-muted text-center py-4">Belum ada siswa. Import Excel atau tambah manual.</td></tr>'; }

  tbody.querySelectorAll('button').forEach(btn=>{
    btn.addEventListener('click', ()=>{
      const id = btn.dataset.id;
      if(btn.dataset.action==='edit') openStudentModal(id);
      if(btn.dataset.action==='hapus'){
        askConfirm('Hapus siswa ini? Data absensinya di seluruh pertemuan juga akan dihapus.', ()=>{
          cls.students = cls.students.filter(s=>s.id!==id);
          cls.meetings.forEach(m=> delete m.attendance[id]);
          saveState();
          renderSiswa();
          showToast('Siswa berhasil dihapus.', 'success');
        });
      }
    });
  });
}
document.getElementById('searchSiswa').addEventListener('input', renderSiswa);

const modalSiswa = new bootstrap.Modal(document.getElementById('modalSiswa'));
document.getElementById('btnTambahSiswa').addEventListener('click', ()=>{
  if(!getCurrentClass()){ showToast('Tambah/pilih kelas terlebih dahulu.', 'error'); return; }
  openStudentModal(null);
});
function openStudentModal(studentId){
  const cls = getCurrentClass();
  document.getElementById('studentEditId').value = studentId || '';
  if(studentId){
    const s = cls.students.find(x=>x.id===studentId);
    document.getElementById('modalSiswaTitle').textContent = 'Edit Siswa';
    document.getElementById('studentNo').value = s.no;
    document.getElementById('studentNIS').value = s.nis;
    document.getElementById('studentName').value = s.name;
    document.getElementById('studentGender').value = s.gender || 'L';
  } else {
    document.getElementById('modalSiswaTitle').textContent = 'Tambah Siswa';
    document.getElementById('studentNo').value = (cls.students.length + 1);
    document.getElementById('studentNIS').value = '';
    document.getElementById('studentName').value = '';
    document.getElementById('studentGender').value = 'L';
  }
  modalSiswa.show();
}
document.getElementById('btnSimpanSiswa').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  const id = document.getElementById('studentEditId').value;
  const no = parseInt(document.getElementById('studentNo').value,10);
  const nis = document.getElementById('studentNIS').value.trim();
  const name = document.getElementById('studentName').value.trim();
  const gender = document.getElementById('studentGender').value;
  if(!name){ showToast('Nama siswa tidak boleh kosong.', 'error'); return; }
  if(id){
    const s = cls.students.find(x=>x.id===id);
    s.no=no; s.nis=nis; s.name=name; s.gender=gender;
  } else {
    cls.students.push({ id: uid('st'), no, nis, name, gender });
  }
  saveState();
  modalSiswa.hide();
  renderSiswa();
  showToast('Data siswa berhasil disimpan.', 'success');
});

/* ---- Import Excel ---- */
document.getElementById('btnImportExcel').addEventListener('click', ()=>{
  if(!getCurrentClass()){ showToast('Tambah/pilih kelas terlebih dahulu.', 'error'); return; }
  document.getElementById('fileExcelInput').click();
});
document.getElementById('fileExcelInput').addEventListener('change', e=>{
  const file = e.target.files[0];
  if(!file) return;
  const reader = new FileReader();
  reader.onload = evt=>{
    try{
      const wb = XLSX.read(evt.target.result, {type:'binary'});
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, {defval:''});
      if(rows.length===0){ showToast('File Excel kosong atau format tidak dikenali.', 'error'); return; }

      const cls = getCurrentClass();
      let imported = 0;
      rows.forEach((row, i)=>{
        const keys = Object.keys(row).reduce((acc,k)=>{ acc[k.toLowerCase().trim()] = row[k]; return acc; }, {});
        const findKey = (candidates)=> candidates.map(c=>keys[c]).find(v=>v!==undefined && v!=='');
        const no = findKey(['no','no absen','nomor','nomor absen']) || (i+1);
        const nis = findKey(['nis','nisn','nis/nisn']) || '';
        const name = findKey(['nama','nama siswa','name']);
        const genderRaw = findKey(['jenis kelamin','gender','jk']) || '';
        const gender = /^p/i.test(String(genderRaw)) ? 'P' : 'L';
        if(name){
          cls.students.push({ id: uid('st'), no: parseInt(no,10)||(i+1), nis: String(nis), name: String(name).trim(), gender });
          imported++;
        }
      });
      saveState();
      renderSiswa();
      showToast(`${imported} siswa berhasil diimpor dari Excel.`, 'success');
    }catch(err){
      console.error(err);
      showToast('Gagal membaca file Excel. Pastikan format file benar.', 'error');
    }
    e.target.value = '';
  };
  reader.readAsBinaryString(file);
});

/* ===========================================================
   PROFIL & KELAS
   =========================================================== */
function renderProfil(){
  document.getElementById('profNama').value = state.profile.nama || '';
  document.getElementById('profNIP').value = state.profile.nip || '';
  document.getElementById('profMapel').value = state.profile.mapel || '';
  document.getElementById('profTahun').value = state.profile.tahun || '';
  document.getElementById('profSemester').value = state.profile.semester || 'Ganjil';
  renderClassList();
}
document.getElementById('formProfil').addEventListener('submit', e=>{
  e.preventDefault();
  state.profile = {
    nama: document.getElementById('profNama').value.trim(),
    nip: document.getElementById('profNIP').value.trim(),
    mapel: document.getElementById('profMapel').value.trim(),
    tahun: document.getElementById('profTahun').value.trim(),
    semester: document.getElementById('profSemester').value,
  };
  saveState();
  showToast('Profil guru berhasil disimpan.', 'success');
});

function renderClassList(){
  const box = document.getElementById('classListBox');
  if(state.classes.length===0){
    box.innerHTML = '<p class="text-muted mb-0">Belum ada kelas.</p>';
    return;
  }
  box.innerHTML = state.classes.map(c=>`
    <div class="class-item ${c.id===state.currentClassId?'active-class':''}">
      <div>
        <div>${escapeHtml(c.name)}</div>
        <small>${c.students.length} siswa · ${c.meetings.length} pertemuan</small>
      </div>
      <div>
        <button class="btn btn-sm btn-outline-primary" data-action="pilih" data-id="${c.id}" title="Pilih Kelas"><i class="fa-solid fa-check"></i></button>
        <button class="btn btn-sm btn-outline-secondary" data-action="rename" data-id="${c.id}" title="Ubah Nama"><i class="fa-solid fa-pen"></i></button>
        <button class="btn btn-sm btn-outline-danger" data-action="hapus" data-id="${c.id}" title="Hapus Kelas"><i class="fa-solid fa-trash"></i></button>
      </div>
    </div>`).join('');

  box.querySelectorAll('button').forEach(btn=>{
    btn.addEventListener('click', ()=>{
      const id = btn.dataset.id;
      const cls = state.classes.find(c=>c.id===id);
      if(btn.dataset.action==='pilih'){
        state.currentClassId = id; saveState(false); renderClassSwitcher(); renderClassList();
        showToast('Kelas aktif: ' + cls.name, 'success');
      }
      if(btn.dataset.action==='rename'){
        const newName = prompt('Nama kelas baru:', cls.name);
        if(newName && newName.trim()){ cls.name = newName.trim(); saveState(); renderClassSwitcher(); renderClassList(); }
      }
      if(btn.dataset.action==='hapus'){
        askConfirm(`Hapus kelas "${cls.name}" beserta seluruh data siswa dan jurnalnya? Tindakan ini tidak bisa dibatalkan.`, ()=>{
          state.classes = state.classes.filter(c=>c.id!==id);
          if(state.currentClassId===id) state.currentClassId = state.classes[0]?.id || null;
          saveState();
          renderClassSwitcher(); renderClassList();
          showToast('Kelas berhasil dihapus.', 'success');
        });
      }
    });
  });
}

const modalKelas = new bootstrap.Modal(document.getElementById('modalKelas'));
document.getElementById('btnTambahKelas').addEventListener('click', ()=>{
  document.getElementById('newClassName').value = '';
  modalKelas.show();
});
document.getElementById('btnSimpanKelas').addEventListener('click', ()=>{
  const name = document.getElementById('newClassName').value.trim();
  if(!name){ showToast('Nama kelas tidak boleh kosong.', 'error'); return; }
  const newClass = { id: uid('cls'), name, students:[], meetings:[] };
  state.classes.push(newClass);
  state.currentClassId = newClass.id;
  saveState();
  modalKelas.hide();
  renderClassSwitcher(); renderClassList();
  showToast('Kelas baru berhasil ditambahkan.', 'success');
});

/* ---- Backup & Restore JSON ---- */
document.getElementById('btnExportJSON').addEventListener('click', ()=>{
  const blob = new Blob([JSON.stringify(state, null, 2)], {type:'application/json'});
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = `backup-jurnal-guru-${todayStr()}.json`;
  a.click();
  URL.revokeObjectURL(url);
  showToast('Backup data berhasil diunduh.', 'success');
});
document.getElementById('btnImportJSON').addEventListener('click', ()=> document.getElementById('fileJSONInput').click());
document.getElementById('fileJSONInput').addEventListener('change', e=>{
  const file = e.target.files[0];
  if(!file) return;
  const reader = new FileReader();
  reader.onload = evt=>{
    try{
      const imported = JSON.parse(evt.target.result);
      askConfirm('Import data ini akan MENGGANTI seluruh data yang ada saat ini. Lanjutkan?', ()=>{
        state = imported;
        if(!state.theme) state.theme='light';
        saveState();
        applyTheme();
        renderClassSwitcher();
        goToPage('dashboard');
        showToast('Data berhasil dipulihkan (restore).', 'success');
      });
    }catch(err){
      showToast('File JSON tidak valid.', 'error');
    }
    e.target.value='';
  };
  reader.readAsText(file);
});

function todayStr(){
  const d = new Date();
  return `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
}

/* ===========================================================
   EXPORT EXCEL (Rekap)
   =========================================================== */
document.getElementById('btnExportExcel').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  if(!cls){ showToast('Pilih kelas terlebih dahulu.', 'error'); return; }

  const wb = XLSX.utils.book_new();

  // Sheet 1: Jurnal Mengajar
  const jurnalRows = [['No','Hari/Tanggal','Pertemuan Ke','Materi Pembelajaran']];
  [...cls.meetings].sort((a,b)=>a.no-b.no).forEach((m,i)=>{
    const d = new Date(m.date+'T00:00:00');
    jurnalRows.push([i+1, `${HARI_ID[d.getDay()]}, ${formatDate(m.date)}`, 'Ke-'+m.no, m.materi]);
  });
  const ws1 = XLSX.utils.aoa_to_sheet(jurnalRows);
  XLSX.utils.book_append_sheet(wb, ws1, 'Jurnal Mengajar');

  // Sheet 2: Rekap Kehadiran
  const rekapRows = [['No','Nama','H','S','I','A','D','% Hadir']];
  [...cls.students].sort((a,b)=>a.no-b.no).forEach((s,i)=>{
    const tally = {H:0,S:0,I:0,A:0,D:0};
    cls.meetings.forEach(m=>{ const st = m.attendance[s.id]||'H'; tally[st]++; });
    const total = cls.meetings.length || 1;
    rekapRows.push([i+1, s.name, tally.H, tally.S, tally.I, tally.A, tally.D, (tally.H/total*100).toFixed(1)+'%']);
  });
  const ws2 = XLSX.utils.aoa_to_sheet(rekapRows);
  XLSX.utils.book_append_sheet(wb, ws2, 'Rekap Kehadiran');

  // Sheet 3: Riwayat Absensi Semua Pertemuan
  const riwayatRows = [['Pertemuan','Hari/Tanggal','Nama Siswa','Status']];
  [...cls.meetings].sort((a,b)=>a.no-b.no).forEach(m=>{
    const d = new Date(m.date+'T00:00:00');
    [...cls.students].sort((a,b)=>a.no-b.no).forEach(s=>{
      riwayatRows.push(['Ke-'+m.no, `${HARI_ID[d.getDay()]}, ${formatDate(m.date)}`, s.name, STATUS_LABEL[m.attendance[s.id]||'H']]);
    });
  });
  const ws3 = XLSX.utils.aoa_to_sheet(riwayatRows);
  XLSX.utils.book_append_sheet(wb, ws3, 'Riwayat Absensi');

  XLSX.writeFile(wb, `Rekap-Kehadiran-${cls.name.replace(/\s+/g,'_')}-${todayStr()}.xlsx`);
  showToast('File Excel berhasil diunduh.', 'success');
});

/* ===========================================================
   CETAK (PDF via print)
   =========================================================== */
document.getElementById('btnCetakJurnal').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  if(!cls){ showToast('Pilih kelas terlebih dahulu.', 'error'); return; }
  const rows = [...cls.meetings].sort((a,b)=>a.no-b.no).map((m,i)=>{
    const d = new Date(m.date+'T00:00:00');
    return `<tr><td>${i+1}</td><td>${HARI_ID[d.getDay()]}, ${formatDate(m.date)}</td><td>Ke-${m.no}</td><td>${escapeHtml(m.materi)}</td></tr>`;
  }).join('');
  document.getElementById('printArea').innerHTML = `
    <h2>Jurnal Mengajar Guru</h2>
    <h4>${escapeHtml(state.profile.nama||'-')} — ${escapeHtml(state.profile.mapel||'-')} — Kelas ${escapeHtml(cls.name)}</h4>
    <h4>Tahun Ajaran ${escapeHtml(state.profile.tahun||'-')} · Semester ${escapeHtml(state.profile.semester||'-')}</h4>
    <table><thead><tr><th>No</th><th>Hari/Tanggal</th><th>Pertemuan Ke</th><th>Materi Pembelajaran</th></tr></thead>
    <tbody>${rows}</tbody></table>`;
  window.print();
});

document.getElementById('btnCetakRekap').addEventListener('click', ()=>{
  const cls = getCurrentClass();
  if(!cls){ showToast('Pilih kelas terlebih dahulu.', 'error'); return; }
  const rows = [...cls.students].sort((a,b)=>a.no-b.no).map((s,i)=>{
    const tally = {H:0,S:0,I:0,A:0,D:0};
    cls.meetings.forEach(m=>{ const st = m.attendance[s.id]||'H'; tally[st]++; });
    const total = cls.meetings.length || 1;
    return `<tr><td>${i+1}</td><td>${escapeHtml(s.name)}</td><td>${tally.H}</td><td>${tally.S}</td><td>${tally.I}</td><td>${tally.A}</td><td>${tally.D}</td><td>${(tally.H/total*100).toFixed(1)}%</td></tr>`;
  }).join('');
  document.getElementById('printArea').innerHTML = `
    <h2>Rekap Kehadiran Siswa</h2>
    <h4>${escapeHtml(state.profile.nama||'-')} — ${escapeHtml(state.profile.mapel||'-')} — Kelas ${escapeHtml(cls.name)}</h4>
    <table><thead><tr><th>No</th><th>Nama</th><th>H</th><th>S</th><th>I</th><th>A</th><th>D</th><th>% Hadir</th></tr></thead>
    <tbody>${rows}</tbody></table>`;
  window.print();
});

/* ===========================================================
   INIT
   =========================================================== */
async function init(){
  const overlay = document.getElementById('loadingOverlay');
  try{
    await loadState();
  }catch(e){
    console.error('Kesalahan fatal saat memuat data:', e);
    state = defaultState();
  }
  applyTheme();
  renderClassSwitcher();

  const originalGoToPage = goToPage;
  window.goToPage = function(pageId){
    originalGoToPage(pageId);
    if(pageId==='absensi') renderAbsensi();
    if(pageId==='detail-siswa') renderDetailSiswa();
  };

  goToPage('dashboard');
  if(overlay){ overlay.style.opacity='0'; setTimeout(()=> overlay.remove(), 250); }
}

document.addEventListener('DOMContentLoaded', init);

/* ---- Reset Data (kembali ke data awal hasil import Excel) ---- */
document.addEventListener('DOMContentLoaded', ()=>{
  const btnReset = document.getElementById('btnResetData');
  if(btnReset){
    btnReset.addEventListener('click', ()=>{
      askConfirm('Ini akan MENGHAPUS seluruh data di server (jurnal, absensi, kelas tambahan) dan mengembalikan ke daftar siswa awal hasil import Excel. Lanjutkan?', async ()=>{
        state = buildSeedState();
        await saveState();
        applyTheme();
        renderClassSwitcher();
        goToPage('dashboard');
        showToast('Data berhasil direset ke data awal.', 'success');
      });
    });
  }
});
