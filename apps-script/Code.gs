// ============================================================
// Absensi Online ICMI Koordinator Wilayah Aceh
// Backend: Google Spreadsheet + Google Apps Script (Web App)
//
// CARA PASANG:
// 1. Buat Google Spreadsheet baru.
// 2. Extensions > Apps Script, hapus isi editor, paste seluruh file ini.
// 3. Project Settings > Script Properties > tambah: ADMIN_TOKEN = token rahasia Anda.
// 4. Jalankan fungsi setup() sekali (izinkan akses), sheet + 421 peserta dibuat.
// 5. Deploy > New deployment > Web app:
//    Execute as: Me | Who has access: Anyone
// 6. Salin URL Web App (.../exec) ke config.js frontend (APPS_SCRIPT_URL).
// ============================================================

var TZ = 'Asia/Jakarta';
var PESERTA_AWAL = [[1, "Wali Nanggroe Aceh", "Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [2, "Gubernur Aceh", "Wakil Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [3, "Ketua DPRA", "Wakil Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [4, "Kepala Kejaksaan Tinggi Aceh", "Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [5, "Kakanwil Kemenag Aceh", "Wakil Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [6, "Majelis Adat Aceh (MAA)", "Wakil Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [7, "Majelis Permusyawaratan Ulama (MPU) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [8, "Majelis Pendidikan Aceh (MPA)", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [9, "Panglima Kodam Iskandar Muda", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [10, "Kapolda Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [11, "Kepala Badan Intelijen Negara Daerah (Kabinda) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [12, "Badan Narkotika Nasional (BNN) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [13, "Mahkamah Syariah Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [14, "Kepala Pengadilan Tinggi Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [15, "Danlanud", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [16, "Danlanal", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [17, "Yusny Saby, Prof., Drs., MA., Ph. D.", "Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [18, "Muhibbuthabry, Prof., Dr., M.Ag.", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [19, "Azwar Umri, Drs.", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [20, "Jakfaruddin Husen", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [21, "Taqwadin, Dr., S.H., S.E., M.S.", "Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [22, "Ilmiza Sa’aduddin Djamal, MBA.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [23, "Muzakkar A Gani, Dr., S.H, M.Si.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [24, "Said Mulyadi, Dr., S.E., M.Si.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [25, "Sofyan A Gani, Prof., Dr., M.Pd.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [26, "Al Yasa' Abubakar, Prof., Dr., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [27, "Azwar Abu Bakar, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [28, "M. Hasbi Amiruddin, Prof., Dr., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [29, "Syamsuar Basyariah, Prof., Dr., M.Ag.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [30, "A. Malek Raden, Drs., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [31, "A. Malik Musa, S.H., M.Hum.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [32, "Sofyan Sahnur, Prof., Dr., M.Si., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [33, "T. A. Khalid, M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [34, "Muslim Ayub, S.H., M.H.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [35, "M. Nasir Jamil, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [36, "Ibrahim Bewa, Drs. MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [37, "H. Nazaruddin Dek Gam, S.I.P.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [38, "H. Ghufran Zainal Abidin, MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [39, "H. T. Ibrahim, Ir., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [40, "H. M. Salim Fakhry, S.E., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [41, "H. T. Zulkarnain, Drs.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [42, "H. Muslem Aiyub, S.H., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [43, "Ruslan M. Daud, S.E., M.AP.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [44, "Irmawan, S.Sos., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [45, "Jamaluddin Idham, S.H., M.H.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [46, "Irsan Sosiawan, M.B.A.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [47, "Syafei Ibrahim, Prof., Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [48, "H. Ilham Pangestu", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [49, "Darwati A Gani, S.E.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [50, "Sudirman Haji Uma, S.Sos., M.Sos.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [51, "Tgk. Ahmada MZ", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [52, "Amiruddin Idris, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [53, "H. Aminullah Usman, S.E., Ak., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [54, "Safrizal Zakaria Ali, Dr., Drs., M.Si.", "Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [55, "Mirza Tabrani, Prof. S.E., M.BA, DBA.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [56, "Alfian, Dr., S.H.I., MA.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [57, "Habiburrahim, Prof., MS, Ph.D.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [58, "Mustanir Yahya, Prof. Dr., M.Sc.", "Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [59, "Rustam Effendi, Prof. Dr., S.E., M.Econ.", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [60, "Irawan Abdullah, S.Ag., M.M.", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [61, "M. Suhaily Sofyan, Dr., MA", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [62, "Zulkarnaini Abdullah, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [63, "Asna Husin, Prof., MA., Ph.D.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [64, "Eka Srimulyani, Prof., Ph.D., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [65, "Nyak Amir, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [66, "R. Agung Efriyo Hadi, Ph.D., Ir., M.Sc.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [67, "Wildan, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [68, "Nazaruddin AW, Prof., Dr., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [69, "Ismail Anshari, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [70, "Akhyar Abdullah, Dr., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [71, "Rusli Yusuf, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [72, "Faisal A. Rani, Prof, Dr., S.H., M.H.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [73, "Ismail Rasyid, Dr., S.E., M.Tr.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [74, "Jasman J Ma’ruf, Prof., Dr., S.E., MBA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [75, "Khairil Daud, Prof., Dr., lr. M.Eng.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [76, "Ilham Maulana, Prof., Dr., rer., nat., S.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [77, "Hizir Sofyan, Prof., Dr.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [78, "Sulaiman Abda, Drs., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [79, "M. Shabri Abdul Madjid, Prof., Dr., MBA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [80, "Mukhlis Yunus, Prof., Dr., S.E., M.M.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [81, "H. Amiruddin Husein, Dr., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [82, "Mirza Irwansyah, Dr., Ir., MBA, MLA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [83, "Muksin Nyak Umar, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [84, "Salami Mahmud., Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [85, "Bustamam Ali, Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [86, "Khairan M. Nur, Dr., M.Ag.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [87, "Rizanizarli, Prof., Dr., S.H., M.H.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [88, "T. Zulham, Prof., Dr., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [89, "Faridah, SE., M.Sc.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [90, "Muhammad Aulia, Dr., MTESOL., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [91, "Mujiburrahman, Prof., Dr., M.Ag.", "Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [92, "Safwan, Dr., S.Pd.I., M.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [93, "Reza Idria, Ph.D., M.A.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [94, "Ismed Nur Aj Hasan, S.Sos.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [95, "Taufiq, S.T., M.Si.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [96, "Rajuddin, Prof., Dr., dr., SpOG., Subsp.FER.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [97, "Illiza Sa’adudin Djamal, S.E.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [98, "Naimah Hasan, Dra., MA.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [99, "Aisyah M. Ali, Dra., M.Pd.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [100, "Dasni Husin, S.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [101, "Tarmizi M. Daud, Dr., M.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [102, "Muslim Zainuddin, Prof., Dr., M.Si.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [103, "Apridar, Prof., Dr., S.E., M.Si.", "Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [104, "Muhammad Rizki, Dr., S.Pd.I., M.Pd.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [105, "Sabirin, Dr., S.Sos.I., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [106, "Khairan, Dr., S.Pd., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [107, "Sri Rahmi, Prof., Dr., M.A", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [108, "Hasnul Arifin Melayu, Dr., M.A.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [109, "Lailisma Sofyati, Dra.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [110, "M. Nasir, Dr., M.Si., MA.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [111, "Rahmad Syah Putra, Dr., M.Pd., M.Ag.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [112, "Dzarnisa Araby, Dr., Ir., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [113, "Cut Risya Varlitya, Dr., S.E., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [114, "Zakki Fuad Khalil, S.IP., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [115, "Fadhil Ilyas, S.H., M.H.", "Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [116, "Saiful Musadir, Ir., M.Si", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [117, "Sofiatuddinsyah, S.E., Ak.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [118, "Soraya Devi, Prof. Dr., M.Ag.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [119, "M. Nazir, S.Ag., M.Ag.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [120, "T. Firmansyah, S.E.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [121, "Nursiah, Dr., M.Pd.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [122, "Jasafat, Prof., Dr., MA.", "Ketua", "Departemen Organisasi dan Kelembagaan"], [123, "Muhammad Yasar, Dr., S.TP., M.Sc.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [124, "Nurullah, S.H.I., M.Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [125, "H. Abdul Rajak, S.Ag., M.Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [126, "Nevi Ariani, SE", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [127, "Safirussalim, M.Sc.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [128, "Muhammad Riza, Dr., MA", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [129, "Mahmuddin, Dr., M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [130, "Ansari Muhammad, Dr., Ir., S.Pt., M.Si.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [131, "Abu Bakar, Drs., M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [132, "Sarina Aini, Dr., Lc., M.A.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [133, "Muhammad Firdaus, Dr., MA", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [134, "Subhan M. Isa, M. Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [135, "Zikra Noprita, S.T., M.T.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [136, "Irhamna, S.E.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [137, "Silahuddin, Dr., M.Ag.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [138, "Suraiya Kamaruzzaman, Ir., ST., LLM., M.T.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [139, "Ismaniar, S.E.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [140, "Mujiburrahman, M.M.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [141, "Umar Bin Abd. Aziz, Dr., S.Ag., S.S., M.A.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [142, "Maimun, S.Pd., MA.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [143, "Jarnawi, S.Ag., M.Pd.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [144, "Saifuddin A Rasyid, Drs., M.Hum.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [145, "Zulfan, Dr., S.H., M.H.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [146, "Muhammad Makmun", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [147, "Radhi Darmansyah, M.Sc.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [148, "Ichwanul Fitri, S.Ag., M.Kes.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [149, "Ruslan, S.Ag., MGPP.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [150, "Joni Satria, M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [151, "Bustami Usman, Dr., S.H., SAP, M.Si.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi"], [152, "Safrul Muluk, Prof., S.Ag., MA., M.Ed.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [153, "Amiruddin, Dr., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [154, "Syarwan Joni, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [155, "Muslem Yacob, Dr., S.Ag, M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [156, "Sehat Ihsan Shadiqin, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [157, "Wahdi, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [158, "Jamaluddin, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [159, "Fairuzzabadi, Dr., S.E., M.Sc.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [160, "T. Zulfikar, Prof., Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [161, "Rizal Munadi, Dr., Ir., M.T.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [162, "Edward M.Nur, Dr., S.E., MM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [163, "Yusran Asnawi, Dr., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [164, "M. Dayyan, Dr., M.Sc", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [165, "Jamaluddin Thaib, Dr. MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [166, "Murthalamuddin, S.Pd., M.SP.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [167, "Munawar AR, M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [168, "Arif Fadillah, S.I.Kom, M.M.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [169, "Samsul Bahri, Dr., S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [170, "A. Razak, S.Pd. M.SM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [171, "Muliadi Kurdi, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [172, "Mulkan Fadhli, M.T.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [173, "Saifullah Maysa, Dr., S.Ag., M.A.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [174, "Musradinur, Dr., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [175, "Saiful, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [176, "Arief Fadillah, S.I.Kom., M.Sos.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [177, "Muliadi Makmuman, Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [178, "Azmil Hasan Lubis, M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [179, "Muhammad Al Akhyar Buchari, M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [180, "Marthunis, D.E.A., S.T.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [181, "H. Abdurahman Ahmad, Drs., M.M.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [182, "Isfannusir, Dr., S.Ag., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [183, "Nevi Hasnita, Dr., S.Ag., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [184, "Muammar Yulian, M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [185, "Amrullah Bustamam, Dr., S.H., LLM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [186, "Furqan, Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [187, "Fakruddin Lahmuddin, S.Ag., M.Pd.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [188, "T. Mardhatillah, S.HI., M.H.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [189, "Fahrur Rijal, Dr. MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [190, "Siti Zahara, S.Pd., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [191, "Khalid Muddatstsir, Lc., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [192, "Muhajirul Fadli, Dr., Lc., M.A.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [193, "Ainal Mardhiah, M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [194, "Sugito, SE., M.E.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi"], [195, "T. Murdani, Ph.D., M.Develop.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [196, "Azizon Nurza, Ir.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [197, "Azhar Idris, Ir.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [198, "Asrul Abbas, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [199, "Saifudin A. Malik, SKM", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [200, "Samsul Bahri, S.Ag., S.E., M.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [201, "Muhammad Iqbal, SE., MM.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [202, "Mawardi M. Nur, S.E., M.B.A.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [203, "Amri, Dr., S.E., M.Si.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [204, "Iskandar Nurdin, S.E., M.Si", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [205, "Hilmi, S.Ag., M.Pd.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [206, "Yusri Ahmad, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [207, "Ibnu Hasyim HR, Drs., M.M.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [208, "Zakaria A Gani, S.P.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [209, "Nazamuddin, Prof., Dr., MA.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [210, "Irfandi Djailani, Ph.D., M.B.A.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [211, "Muhammad Hambal, Prof. Dr, drh.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [212, "Muhammad Cut Bit, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [213, "Teuku Muhammad Zulfikar, Ir, ST, MT.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [214, "Muhammadar, Dr., S.T., MP.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [215, "Samsuardi, Dr., M.A.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [216, "Mustafa Sabri, Dr., Drh, M.P", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [217, "Abdullah, Dr., M.Si.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [218, "Monalisa, Dr., Sp. MP.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [219, "Muhammad Iqbal Lintang D, S.Pt.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [220, "Syarifah Yusna, S.H.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [221, "Fairus M. Nur Ibrahim, Dr., MA.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [222, "Sofyan Haris, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [223, "Misran Fuadi, Dr. S.Ag., M.Ap.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama"], [224, "Iskandar Ibrahim, Ph.D., MA.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [225, "M. Ridha, Dr., M.Ag.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [226, "Amir Khalis, Dr., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [227, "Tgk. Masrul Aidi Lc", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [228, "Hamdi Yusliani, Dr., S.Pd.I., M.A.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [229, "Salman Al Farisi, Dr., S.Ag., M.Pd.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [230, "Siti Zahra A Jalil, S.Pd., M.Si.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [231, "Muqni Affan, Dr. Lc., M.A.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [232, "Zahrol Fajri, S.H., M.H.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [233, "Fithriady, Ph.D., Lc., M.A.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [234, "Suraiya IT, Dr.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [235, "Almuzanni, S.Sos.I., M.Sos.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [236, "Hanif Dahlan, Lc., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [237, "Rusmadi, S.H.I.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [238, "Mulia Rahman, Dr., S.Pd.I., MA.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [239, "Danil Akbar Taqwadin, Ph.D., BIA, MSc.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [240, "Iflan Nauval, dr. M.ScIH, Sp.GK(K)", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [241, "Muhammad Fadhil, S.T., M.T.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [242, "Said Usman, Dr., S.Pd., M.Kes.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [243, "Azhari, S.Sos.I., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [244, "Nasrullah Jailani, S.E., M.E.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [245, "Tuanku Muhammad, S.Pd.I., M.Ag.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [246, "Salman Abdul Muthalib, Prof., Dr., Lc., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [247, "Zulbaidi S.P., M.M.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [248, "Cut Meurah Yeni, dr. Spo.G.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [249, "Salmiah Jamil, Dra., M.Pd.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [250, "Cut Nur Nabilah Fildzah, S.T., M.Ling.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [251, "Mixsalmina, Ph.D., S.E., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [252, "Muhammad Yasir Yusuf, Prof., Dr., MA.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi"], [253, "Teuku Reza Ferasyi, Prof., Ph.D. drh., M.Sc.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [254, "Mukhlisuddin Ilyas, Dr., M.Pd", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [255, "Nyak Umar, S.E., M.Si.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [256, "Emi Yasir, Dr., Lc., M.A.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [257, "M. Nur, S.Sos., M.I. Kom.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [258, "Afdhal Purnama, M.Sos.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [259, "Tathahira, M.Ed.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [260, "Nizamuddin, Dr., M.Info.Sc.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [261, "Hafidl Arsy, Ir., B.Eng.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [262, "Khairizzaman, Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [263, "Munawarsyah, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [264, "Riswandi, Ph.D., S.E., MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [265, "H. Sri Suyanta, Prof., Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [266, "Zulfahmi, Dr., S.Pd.I., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [267, "Saifullah Muhammad, Dr., S.T., M.Eng.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [268, "Tgk. Bustamam Usman, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [269, "Husna Amin, Prof., Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [270, "Darlis Azis, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [271, "Syahrul Riza, Dr., MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [272, "Zulkarnaen, S.Pd, M.Pd.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [273, "Nurjani Abdullah Ir. M.H.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [274, "Kamaruzzaman Bustaman Ahmad, Prof., Dr., MA.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan"], [275, "Zahratul Idami, Prof., Dr., S.H., H.Mum.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [276, "Sulaiman Tripa, Prof. Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [277, "Azhari Yahya, Prof., Dr., S.H., MCL., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [278, "Muhammad Ya'kub AK, S.Ag., L.L.M., Ph.D.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [279, "Sri Walny Rahayu, Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [280, "Muhammad Fadhil, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [281, "Edi Yuhermansyah, LL.M.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [282, "Muhammad Insa Ansari, Dr., S.H., M.H.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [283, "Haizir Sulaiman, S.H., M.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [284, "Muhammad Haikal Daudy, S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [285, "Muhammad Iqbal, S.Ag., M.H", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [286, "Lia Sautunnida, Ph.D., S.H., M.C.L.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [287, "T. Surya Reza, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [288, "Tasmiati EMSA, Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [289, "Syarifuddin, Ph.D., M.Ag.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [290, "H. M. Kamaruzzaman HKL, S.E.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [291, "Hamdani, Drs.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [292, "Fauzan Santa", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [293, "Muhammad Iqbal, Dr., M.Si.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [294, "Muhammad Aminullah, Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [295, "Ellin Nita Sari Lubis, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [296, "Bustami Abubakar, Dr. S.Hum .", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [297, "Muhajir Al Fairusy, Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [298, "Nur Chalis, Prof., Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [299, "D Keumalawati", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [300, "Jovial Pally Taran, MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [301, "Hermansyah, M.Th., M.A.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [302, "Ahmad Zaki Husaini, S.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [303, "Abd Mujahid Hamdan, DR., M.Sc.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi"], [304, "Irfannusir Rasman, S.E., S.Ag., M.Ikom.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [305, "Zainal Arifin, S.Ag.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [306, "Aryos Nivada, Dr., M.Hum.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [307, "Bukhari M. Ali", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [308, "Arkin, S.IP.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [309, "Rahmi Fajri", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [310, "Muchlis, S.Pd.I., M.Sos.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [311, "Taufik Fuadi Abidin, Prof. Dr., S.Si., M.Tech.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [312, "Nazaruddin Musa, Ph.D.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [313, "Ghufran Ibnu Yasa, M.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [314, "Hendri Ahmadian, Dr. M.I.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [315, "Fayyad Zafran, S.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [316, "Khairan AR, M.Kom.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [317, "Davi Abdullah, S.T., M.Sn.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [318, "Kahlil Muchtar, Dr., Ir., S.T., M.Eng.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [319, "Dahlan Abdullah, Prof., Dr., Ir., M.Kom, IPU.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [320, "Abdullah, Prof., Dr., M.Pd.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [321, "Mukhsinuddin, Dr., M.M.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [322, "M. Isa Aliman, Drs.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [323, "Eka Saputra, S.Sos., M.Kom.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [324, "Sri Nengsih, Dr., M.Sc.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [325, "Hendra Kurniawan, Dr., dr. M.Sc, Sp.P (K)", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat"], [326, "Munthadar M. Isa, dr, SpB, SpBA(K)", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [327, "Teuku Muhammad Iqbal Muttaqien, M.Med. Sc, Sp.KJ., dr.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [328, "Azwar, Dr.dr., SpMK, SpTHT-KL", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [329, "Muhammad Fuad dr, Sp,PD, KHOM", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [330, "Bambang Irawan, dr., M.Biomed.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [331, "Novina Rahmawati, DR. dr. M.Si. Med., Sp.THTBKL, Sub.Sp.N.O (K)", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [332, "Iskandar Zakaria, Dr.dr, Sp. Rad. Sp.THTBKL, Sub.Sp.N.O (K)", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [333, "Iskandarsyah Madjid, Dr., M.Sc.", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [334, "Rita Meutia, Dr., S.E., M.Si,", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [335, "Faisal Ilyas, S.E., M.M.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [336, "Radhiana Azmi, S.E., M.M.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [337, "Muhammad Jais, S.E., M.Sc. IBF.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [338, "Khairil Huda, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [339, "Cut Intan Arifah, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [340, "Tati Meutia Asmara, S.KH, M.Si.", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [341, "Teuku Zulyadi, Ph.D., M.Kesos", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [342, "Khairan Husaini, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [343, "Juli Saidi, S.Sos.I.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [344, "Asmawati, Dr., M.Ag.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [345, "Maiza Duana, SKM., M.Kes.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [346, "Farah Fadhilah, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [347, "Kusmawati Hatta, Prof., Dr., M.Pd.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak"], [348, "Nashriah, Dr., MA.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [349, "Mustabsyirah M. Husein, Dra., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [350, "Rasyidah, Dr., M.Ag", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [351, "Ns. Rina Karmila, S.Kep., M.Kep.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [352, "Raiyan Fairozi, dr., S.Ked.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [353, "Taufik Adanur, Dr., MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [354, "Dicky Saputra, S.Pd., M.M.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [355, "Hj. Asmahan, Ph.D., S.Ag., M.H., Sc.ASL.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [356, "Muazzinah, B.Sc., MPA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [357, "Kasumi Sulaiman, Dra. MM", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [358, "Marlianita, S.H., M.Hum.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [359, "Ida Friatna, Dr., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [360, "Mirza Fanzikri", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [361, "Rasulun Iman, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [362, "Dahlia, S.Ag., M.Ag.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [363, "Lindawati, S.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [364, "Zaiyana Fitri, S.T.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [365, "Agustin Hanapi, Dr., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [366, "Djusiah Jamaran", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [367, "Afrida, SE., M.Si.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [368, "Ramli, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [369, "Adzniar Araby, Ir", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [370, "Dora Darussalam, Dr., dr., Sp.A (K)", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [371, "Elfiana, S.H., M.Si.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [372, "Faizatul Faridy, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [373, "Rosnidarwati, Dr., S.Ag., MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [374, "Sri Andayani Binti Mahdi Yusuf, Ph.D., B.Ed., M.Ed.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [375, "Fadli, S.Ag, MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [376, "Kombes Pol Carlie Syahputra Bustamam, S.I.K., M.H.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan"], [377, "Baginda, S.H., M.M.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [378, "Mansari, Dr., S.H., M.H.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [379, "Muhammad Zubir, S.H., M.H.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [380, "Fatimah Ibda, Ph.D., M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [381, "Muslimah, M.Ed.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [382, "Barmawi, Dr. S.Ag., M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [383, "Usfur Ridha, S.Psi., M.Psi.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [384, "H. Teuku Adian Makmur Rizqullah, SP.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [385, "Samsul Kamal, Dr., M.Pd.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [386, "Nur Aida, Dr., Eng.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [387, "Aulia Rohendi, M.Sc.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [388, "Risna Rahmi, Ph.D.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [389, "Zya Deyna Meutia, Dr., M.T.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [390, "Jamaluddinsyah, M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [391, "Fauzi Umar, Ir., M.M.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [392, "Dirhamsyah, Prof. Dr., M.T., IPU.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [393, "Nurmalahayati, Ph.D., M.Sc.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [394, "Fadhli Ali, SE, M. Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [395, "Miftach Tjut Adek", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [396, "Teuku Nasri, SE.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [397, "Muhammad Hasan Bangka, S.SI, M.Si", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [398, "Nazli, Prof. Dr., S.Si., M.Si.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [399, "T. M. Zulfikar, Dr., Ir., MP.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [400, "Suardi M. Nur, Ph.D.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [401, "Zubir Husen, Ir., S.E.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [402, "Edy Kurniawan, S.E.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [403, "Afdhalul Rajai Elfaridy, S.T., M.T.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [404, "Chenni septarita, Dr., S.E., M.Si", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [405, "Safriadi, Dr., S.Pd.I., M.Pd.", "Ketua", "Departemen Official MPW ICMI Aceh"], [406, "Muzawir Amir, S.Kom., M.Si.", "Anggota", "Departemen Official MPW ICMI Aceh"], [407, "Muhajir, M.T.", "Anggota", "Departemen Official MPW ICMI Aceh"], [408, "Ira Maghfirah, S.T.", "Anggota", "Departemen Official MPW ICMI Aceh"], [409, "Rini Elvina, S.E.", "Anggota", "Departemen Official MPW ICMI Aceh"], [410, "Iis Marsithah, Dr., S.Pd.I., M.Pd.", "Anggota", "Departemen Official MPW ICMI Aceh"], [411, "Syamira Balqis Jasafat, S.E.", "Anggota", "Departemen Official MPW ICMI Aceh"], [412, "Sofyan, Dr., M.Pd.", "Ketua", "KOORDINATOR WILAYAH I : Banda Aceh, Aceh Besar, Sabang, Pidie, Pidie Jaya"], [413, "H. Jamaluddin, S.T., M.M.", "Sekretaris", "KOORDINATOR WILAYAH I : Banda Aceh, Aceh Besar, Sabang, Pidie, Pidie Jaya"], [414, "Basri Prof. Dr., M.Pd.", "Ketua", "KOORDINATOR WILAYAH II : Bireuen, Aceh Utara Lhokseumawe, Aceh timur, Langsa, Aceh Tamiang"], [415, "Azhari, Dr. S.E., M.Si. AK., CA.", "Sekretaris", "KOORDINATOR WILAYAH II : Bireuen, Aceh Utara Lhokseumawe, Aceh timur, Langsa, Aceh Tamiang"], [416, "Ridwan Nurdin, Prof., Dr., MCL", "Ketua", "KOORDINATOR WILAYAH III : Bener Meriah, Aceh Tengah, Gayo Lues, Aceh Tenggara"], [417, "Tgk. Jamarin", "Sekretaris", "KOORDINATOR WILAYAH III : Bener Meriah, Aceh Tengah, Gayo Lues, Aceh Tenggara"], [418, "T. Raja Keumangan, Dr., S.H., M.H.", "Ketua", "KOORDINATOR WILAYAH IV : Aceh Jaya, Aceh Barat, Simeulue, Nagan Raya"], [419, "Edwarsyah, Dr., Ir., S.P., M.P.", "Sekretaris", "KOORDINATOR WILAYAH IV : Aceh Jaya, Aceh Barat, Simeulue, Nagan Raya"], [420, "H. M. Rasyid Bancin, Lc.", "Ketua", "KOORDINATOR WILAYAH V : Aceh Barat Daya, Aceh Selatan, Subulussalam, Aceh Singkil"], [421, "H. Marwan Z, Dr., M.M.", "Sekretaris", "KOORDINATOR WILAYAH V : Aceh Barat Daya, Aceh Selatan, Subulussalam, Aceh Singkil"]];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(nama) {
  var sh = ss_().getSheetByName(nama);
  if (!sh) sh = ss_().insertSheet(nama);
  return sh;
}
function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function jamSekarang_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm:ss'); }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
function rows_(sh) {
  var v = sh.getDataRange().getValues();
  return v.length > 1 ? v.slice(1) : [];
}
function cekAdmin_(token) {
  var t = PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN');
  return !!t && token === t;
}

// Jalankan sekali dari editor untuk memberi izin Drive (upload bahan/template).
function izinDrive() {
  var folder = DriveApp.getFoldersByName('ICMI MUBES');
  Logger.log(folder.hasNext() ? 'Folder ICMI MUBES ditemukan, izin Drive OK' : 'Izin Drive OK, folder dibuat saat upload pertama');
}

function setup() {
  var p = sheet_('Peserta');
  p.clear();
  p.getRange(1,1,1,4).setValues([['id','nama','jabatan','unit']]);
  p.getRange(2,1,PESERTA_AWAL.length,4).setValues(PESERTA_AWAL);
  p.setFrozenRows(1);
  var k = sheet_('Kehadiran');
  if (k.getLastRow() === 0) k.getRange(1,1,1,5).setValues([['peserta_id','tanggal','waktu','status','pewakil']]);
  else { // migrasi sheet lama: tambah kolom status + pewakil bila belum ada
    if (!k.getRange(1,4).getValue()) k.getRange(1,4).setValue('status');
    if (!k.getRange(1,5).getValue()) k.getRange(1,5).setValue('pewakil');
  }
  var pg = sheet_('Pengumuman');
  if (pg.getLastRow() === 0) pg.getRange(1,1,1,4).setValues([['id','judul','isi','tanggal']]);
  var b = sheet_('Bahan');
  if (b.getLastRow() === 0) b.getRange(1,1,1,5).setValues([['id','nama_file','jenis','url','tanggal']]);
  var st = sheet_('Sertifikat');
  if (st.getLastRow() === 0) st.getRange(1,1,1,2).setValues([['kunci','nilai']]);
  var pg2 = sheet_('Pengaturan');
  if (pg2.getLastRow() === 0) pg2.getRange(1,1,1,2).setValues([['kunci','nilai']]);
  return 'Setup selesai: ' + PESERTA_AWAL.length + ' peserta dimuat.';
}

function daftarPeserta_() {
  return rows_(sheet_('Peserta')).map(function(r){
    return { id:Number(r[0]), nama:String(r[1]), jabatan:String(r[2]), unit:String(r[3]) };
  });
}
// Status kehadiran: hanya 'Hadir' atau 'Diwakilkan'. Kosong (data lama
// sebelum kolom status ada, atau tidak dikirim) dianggap 'Hadir'.
// Nilai lain -> null (tidak valid).
function normalisasiStatus_(s) {
  if (s === undefined || s === null || String(s).trim() === '') return 'Hadir';
  var v = String(s).trim().toLowerCase();
  if (v === 'hadir') return 'Hadir';
  if (v === 'diwakilkan') return 'Diwakilkan';
  return null;
}
// Label tampil: 'Hadir' / 'Diwakilkan oleh <nama pewakil>'.
function labelStatus_(status, pewakil) {
  return status === 'Diwakilkan'
    ? 'Diwakilkan oleh ' + (String(pewakil || '').trim() || '-')
    : 'Hadir';
}
// Validasi status + pewakil dari body. Mengembalikan {status, pewakil}
// atau {error} bila status tidak valid / Diwakilkan tanpa nama pewakil.
function validasiStatusKehadiran_(body) {
  var status = normalisasiStatus_(body.status);
  if (!status) return { error:'Status kehadiran tidak valid. Pilih Hadir atau Diwakilkan.' };
  var pewakil = String(body.pewakil || '').trim().slice(0, 100);
  if (status === 'Diwakilkan' && !pewakil)
    return { error:'Nama yang mewakili wajib diisi untuk status Diwakilkan.' };
  return { status:status, pewakil: status === 'Diwakilkan' ? pewakil : '' };
}
function kehadiranTanggal_(tanggal) {
  var map = {};
  rows_(sheet_('Kehadiran')).forEach(function(r){
    var t = r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1]);
    if (t === tanggal) map[Number(r[0])] = {
      waktu: String(r[2]),
      status: normalisasiStatus_(r[3]) || 'Hadir', // data lama tanpa status = Hadir
      pewakil: String(r[4] || '')
    };
  });
  return map;
}
function state_(tanggal) {
  tanggal = tanggal || hariIni_();
  var hadir = kehadiranTanggal_(tanggal);
  var peserta = daftarPeserta_().map(function(p){
    p.hadir = Object.prototype.hasOwnProperty.call(hadir, p.id);
    p.waktu = p.hadir ? hadir[p.id].waktu : '';
    p.status = p.hadir ? hadir[p.id].status : ''; // 'Hadir' | 'Diwakilkan' | ''
    p.pewakil = p.hadir ? hadir[p.id].pewakil : '';
    return p;
  });
  var sudah = peserta.filter(function(p){ return p.hadir; }).length;
  var jmlHadir = peserta.filter(function(p){ return p.status === 'Hadir'; }).length;
  var jmlDiwakilkan = peserta.filter(function(p){ return p.status === 'Diwakilkan'; }).length;
  return {
    ok:true, tanggal:tanggal, peserta:peserta,
    ringkasan:{ sudah:sudah, hadir:jmlHadir, diwakilkan:jmlDiwakilkan,
                belum:peserta.length - sudah, total:peserta.length },
    pengumuman: rows_(sheet_('Pengumuman')).map(function(r){
      return { id:Number(r[0]), judul:String(r[1]), isi:String(r[2]), tanggal:String(r[3]) };
    }).reverse(),
    bahan: rows_(sheet_('Bahan')).map(function(r){
      return { id:Number(r[0]), nama_file:String(r[1]), jenis:String(r[2]), url:String(r[3]), tanggal:String(r[4]) };
    }).reverse(),
    sertifikat: pengaturanSertifikat_(),
    absensi: statusAbsensi_(),
    sekarang: new Date().toISOString()
  };
}

function doGet(e) {
  try {
    var a = (e.parameter.action || 'state');
    if (a === 'state' || a === 'rekap') return json_(state_(e.parameter.tanggal));
    return json_({ ok:false, error:'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok:false, error:String(err) }); }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var a = body.action;
    if (a === 'absen') {
      var statusAbs = statusAbsensi_();
      if (!statusAbs.terbuka)
        return json_({ ok:false, absensi_tutup:true, error:statusAbs.pesan });
      var id = Number(body.peserta_id);
      var ada = daftarPeserta_().some(function(p){ return p.id === id; });
      if (!ada) return json_({ ok:false, error:'Nama tidak ada dalam daftar SK' });
      var vs = validasiStatusKehadiran_(body);
      if (vs.error) return json_({ ok:false, error:vs.error });
      var tgl = hariIni_();
      var prev = kehadiranTanggal_(tgl)[id];
      if (prev) return json_({ ok:false, sudah_hadir:true, status_kehadiran:prev.status, pewakil:prev.pewakil, waktu:prev.waktu,
        error:'Sudah melakukan absensi hari ini (' + labelStatus_(prev.status, prev.pewakil) + ') pukul ' + prev.waktu });
      var jam = jamSekarang_();
      sheet_('Kehadiran').appendRow([id, tgl, jam, vs.status, vs.pewakil]);
      return json_({ ok:true, tanggal:tgl, waktu:jam, status_kehadiran:vs.status, pewakil:vs.pewakil });
    }
    if (a === 'qr_kode' && !body.peserta_ids) return json_(qrKode_(body));
    // ---- Aksi admin: wajib token ----
    if (!cekAdmin_(body.token)) return json_({ ok:false, error:'Token admin salah' });
    if (a === 'admin_login') return json_({ ok:true });
    if (a === 'qr_kode') return json_(qrKodeBatch_(body)); // batch badge: admin
    if (a === 'qr_cek') return json_(qrCek_(body)); // periksa QR sebelum opsi Hadir/Diwakilkan
    if (a === 'qr_absen') return json_(qrAbsen_(body));
    if (a === 'batalkan') { // atur absensi: hapus kehadiran 1 peserta pada tanggal
      var sh = sheet_('Kehadiran'), v = sh.getDataRange().getValues();
      for (var i = v.length - 1; i >= 1; i--) {
        var t = v[i][1] instanceof Date ? Utilities.formatDate(v[i][1], TZ, 'yyyy-MM-dd') : String(v[i][1]);
        if (Number(v[i][0]) === Number(body.peserta_id) && t === (body.tanggal || hariIni_())) sh.deleteRow(i + 1);
      }
      return json_({ ok:true });
    }
    if (a === 'reset_hari') {
      var sh2 = sheet_('Kehadiran'), v2 = sh2.getDataRange().getValues(), tgl2 = body.tanggal || hariIni_();
      for (var j = v2.length - 1; j >= 1; j--) {
        var t2 = v2[j][1] instanceof Date ? Utilities.formatDate(v2[j][1], TZ, 'yyyy-MM-dd') : String(v2[j][1]);
        if (t2 === tgl2) sh2.deleteRow(j + 1);
      }
      return json_({ ok:true });
    }
    if (a === 'pengumuman_tambah') {
      sheet_('Pengumuman').appendRow([Date.now(), String(body.judul||''), String(body.isi||''), hariIni_()]);
      return json_({ ok:true });
    }
    if (a === 'pengumuman_ubah') {
      var sp = sheet_('Pengumuman'), vp = sp.getDataRange().getValues();
      for (var m = 1; m < vp.length; m++) if (Number(vp[m][0]) === Number(body.id)) {
        sp.getRange(m+1,2).setValue(String(body.judul||''));
        sp.getRange(m+1,3).setValue(String(body.isi||''));
      }
      return json_({ ok:true });
    }
    if (a === 'pengumuman_hapus') return json_(hapusBaris_('Pengumuman', body.id));
    if (a === 'bahan_tambah') {
      var url = String(body.url||'');
      if (!/^https?:\/\//.test(url)) return json_({ ok:false, error:'URL bahan tidak valid' });
      sheet_('Bahan').appendRow([Date.now(), String(body.nama_file||''), String(body.jenis||''), url, hariIni_()]);
      return json_({ ok:true });
    }
    if (a === 'bahan_hapus') return json_(hapusBaris_('Bahan', body.id));
    if (a === 'uploadBahan') return json_(uploadBahan_(body));
    if (a === 'absensi_simpan') return json_(simpanAbsensi_(body));
    if (a === 'sertifikat_simpan') return json_(simpanSertifikat_(body));
    if (a === 'uploadTemplateSertifikat') return json_(uploadTemplateSertifikat_(body));
    return json_({ ok:false, error:'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok:false, error:String(err) }); }
  finally { lock.releaseLock(); }
}

// ---- QR Code Mukerwil ----
// Kode peserta: ICMI1.<id>.<checksum10>. Checksum = 10 hex pertama
// HMAC-SHA256("ICMI1.<id>", QR_SECRET). QR_SECRET di Script Properties
// (disarankan); fallback ADMIN_TOKEN, terakhir nama peserta. Token tidak
// pernah dikirim ke client; validasi selalu di server.
function qrSecret_(peserta) {
  var props = PropertiesService.getScriptProperties();
  return props.getProperty('QR_SECRET') || props.getProperty('ADMIN_TOKEN') ||
         ('icmi-' + peserta.id + '-' + peserta.nama);
}
function qrChecksum_(peserta) {
  var bytes = Utilities.computeHmacSha256Signature('ICMI1.' + peserta.id, qrSecret_(peserta));
  var hex = '';
  for (var i = 0; i < bytes.length && hex.length < 10; i++) {
    var b = (bytes[i] + 256) % 256;
    hex += (b < 16 ? '0' : '') + b.toString(16);
  }
  return hex.slice(0, 10).toUpperCase();
}
function qrKodePeserta_(p) { return 'ICMI1.' + p.id + '.' + qrChecksum_(p); }
function qrKode_(body) {
  var id = Number(body.peserta_id);
  var p = daftarPeserta_().filter(function(x){ return x.id === id; })[0];
  if (!p) return { ok:false, error:'Nama tidak ada dalam daftar SK' };
  return { ok:true, peserta:p, kode:qrKodePeserta_(p) };
}
function qrKodeBatch_(body) {
  var ids = (body.peserta_ids || []).map(Number);
  var semua = daftarPeserta_();
  var hasil = semua.filter(function(p){ return ids.indexOf(p.id) >= 0; })
    .map(function(p){ return { id:p.id, nama:p.nama, jabatan:p.jabatan, unit:p.unit, kode:qrKodePeserta_(p) }; });
  return { ok:true, daftar:hasil };
}
// Validasi kode QR -> peserta, atau {error} bila tidak dikenal/palsu.
function qrPesertaDariKode_(kode) {
  var m = String(kode || '').trim().toUpperCase().match(/^ICMI1\.(\d+)\.([0-9A-F]{10})$/);
  if (!m) return { error:'QR tidak dikenal. Pastikan QR peserta Mukerwil ICMI Aceh.' };
  var p = daftarPeserta_().filter(function(x){ return x.id === Number(m[1]); })[0];
  if (!p) return { error:'Peserta tidak ada dalam daftar SK.' };
  if (qrChecksum_(p) !== m[2]) return { peserta:p, error:'Kode QR tidak valid (checksum salah).' };
  return { peserta:p };
}
// Periksa QR hasil scan TANPA mencatat: frontend menampilkan kartu peserta
// + opsi Hadir / Diwakilkan hanya bila status 'siap'. Sudah tercatat ->
// status sebelumnya; di luar jadwal -> pesan jadwal. Token admin/panitia.
function qrCek_(body) {
  var hasil = qrPesertaDariKode_(body.kode);
  if (hasil.error) return { ok:false, status:'tidak_valid', peserta:hasil.peserta, error:hasil.error };
  var p = hasil.peserta;
  var prev = kehadiranTanggal_(hariIni_())[p.id];
  if (prev) return { ok:false, status:'sudah_hadir', sudah_hadir:true, peserta:p, waktu:prev.waktu,
                     status_kehadiran:prev.status, pewakil:prev.pewakil,
                     error:'Sudah absensi hari ini (' + labelStatus_(prev.status, prev.pewakil) + ') pukul ' + prev.waktu };
  var statusAbs = statusAbsensi_();
  if (!statusAbs.terbuka) return { ok:false, status:'tutup', peserta:p, error:statusAbs.pesan };
  return { ok:true, status:'siap', peserta:p };
}
// Scan panitia (token admin/panitia): validasi checksum + jadwal + anti dobel
// + status Hadir/Diwakilkan (Diwakilkan wajib nama pewakil).
// doPost sudah memegang LockService, jadi scan bersamaan di banyak meja aman.
function qrAbsen_(body) {
  var hasil = qrPesertaDariKode_(body.kode);
  if (hasil.error) return { ok:false, status:'tidak_valid', peserta:hasil.peserta, error:hasil.error };
  var p = hasil.peserta;
  var statusAbs = statusAbsensi_();
  if (!statusAbs.terbuka) return { ok:false, status:'tutup', peserta:p, error:statusAbs.pesan };
  var tgl = hariIni_(), prev = kehadiranTanggal_(tgl)[p.id];
  if (prev) return { ok:false, status:'sudah_hadir', sudah_hadir:true, peserta:p, waktu:prev.waktu,
                       status_kehadiran:prev.status, pewakil:prev.pewakil,
                       error:'Sudah absensi hari ini (' + labelStatus_(prev.status, prev.pewakil) + ') pukul ' + prev.waktu };
  var vs = validasiStatusKehadiran_(body);
  if (vs.error) return { ok:false, status:'status_tidak_valid', peserta:p, error:vs.error };
  var jam = jamSekarang_();
  sheet_('Kehadiran').appendRow([p.id, tgl, jam, vs.status, vs.pewakil]);
  return { ok:true, status:'hadir', peserta:p, tanggal:tgl, waktu:jam,
           status_kehadiran:vs.status, pewakil:vs.pewakil };
}

// Upload file bahan (admin): simpan ke folder Drive "ICMI MUBES",
// bagikan anyone-with-link (reader), catat URL download ke sheet Bahan.
function uploadBahan_(body) {
  var nama = String(body.nama_file || '').trim();
  var jenis = String(body.jenis || '').trim();
  var mime = String(body.mime || 'application/octet-stream');
  var b64 = String(body.data_base64 || '');
  if (!nama || !b64) return { ok:false, error:'File bahan kosong' };
  var ext = (nama.split('.').pop() || '').toLowerCase();
  var jenisDariExt = { pdf:'PDF', ppt:'PowerPoint', pptx:'PowerPoint',
    xls:'Excel', xlsx:'Excel', doc:'Word', docx:'Word' };
  if (!jenisDariExt[ext]) return { ok:false, error:'Jenis file tidak didukung. Hanya PDF, PowerPoint, Excel, atau Word.' };
  if (!jenis) jenis = jenisDariExt[ext];
  var MAKS = 20 * 1024 * 1024; // 20 MB
  var perkiraan = Math.floor(b64.length * 3 / 4);
  if (perkiraan > MAKS) return { ok:false, error:'File terlalu besar (maksimal 20 MB).' };
  var bytes;
  try { bytes = Utilities.base64Decode(b64); }
  catch (e) { return { ok:false, error:'Data file tidak valid' }; }
  if (bytes.length > MAKS) return { ok:false, error:'File terlalu besar (maksimal 20 MB).' };
  var folder = null, folders = DriveApp.getFoldersByName('ICMI MUBES');
  if (folders.hasNext()) folder = folders.next();
  else folder = DriveApp.createFolder('ICMI MUBES');
  var blob = Utilities.newBlob(bytes, mime, nama);
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var url = 'https://drive.google.com/uc?export=download&id=' + file.getId();
  sheet_('Bahan').appendRow([Date.now(), nama, jenis, url, hariIni_()]);
  return { ok:true, url:url, nama_file:nama, jenis:jenis };
}
function hapusBaris_(namaSheet, id) {
  var sh = sheet_(namaSheet), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (Number(v[i][0]) === Number(id)) sh.deleteRow(i + 1);
  return { ok:true };
}

// ---- Generator Sertifikat ----
// Pengaturan disimpan di sheet Sertifikat (kunci,nilai):
// template_url, judul_kegiatan, tanggal_kegiatan, mulai, selesai, aktif.
// Peserta yang boleh generate = nama yang sudah absensi (state.peserta hadir).
function pengaturanSertifikat_() {
  var out = { template_url:'', judul_kegiatan:'', tanggal_kegiatan:'', mulai:'', selesai:'', aktif:false };
  rows_(sheet_('Sertifikat')).forEach(function(r){
    var k = String(r[0]);
    if (k in out) out[k] = (k === 'aktif') ? (String(r[1]) === 'true' || r[1] === true) : String(r[1] || '');
  });
  return out;
}
function setPengaturanSertifikat_(obj) {
  var sh = sheet_('Sertifikat');
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,2).setValues([['kunci','nilai']]);
  var v = sh.getDataRange().getValues(), baris = {};
  for (var i = 1; i < v.length; i++) baris[String(v[i][0])] = i + 1;
  Object.keys(obj).forEach(function(k){
    if (baris[k]) sh.getRange(baris[k], 2).setValue(obj[k]);
    else sh.appendRow([k, obj[k]]);
  });
}
function simpanSertifikat_(body) {
  var mulai = String(body.mulai || ''), selesai = String(body.selesai || '');
  if (mulai && selesai && mulai >= selesai)
    return { ok:false, error:'Waktu selesai harus setelah waktu mulai.' };
  var obj = {
    judul_kegiatan: String(body.judul_kegiatan || ''),
    tanggal_kegiatan: String(body.tanggal_kegiatan || ''),
    mulai: mulai, selesai: selesai,
    aktif: body.aktif ? 'true' : 'false'
  };
  if (body.template_url !== undefined && String(body.template_url).trim() !== '') {
    var url = String(body.template_url).trim();
    if (!/^https?:\/\//.test(url)) return { ok:false, error:'Link template tidak valid' };
    obj.template_url = url;
  }
  setPengaturanSertifikat_(obj);
  return { ok:true, sertifikat: pengaturanSertifikat_() };
}
function uploadTemplateSertifikat_(body) {
  var nama = String(body.nama_file || 'template-sertifikat.png').trim();
  var mime = String(body.mime || 'image/png');
  var b64 = String(body.data_base64 || '');
  if (!b64) return { ok:false, error:'File template kosong' };
  var ext = (nama.split('.').pop() || '').toLowerCase();
  if (['png','jpg','jpeg'].indexOf(ext) < 0)
    return { ok:false, error:'Template harus gambar PNG atau JPG.' };
  var MAKS = 10 * 1024 * 1024; // 10 MB
  if (Math.floor(b64.length * 3 / 4) > MAKS)
    return { ok:false, error:'Template terlalu besar (maksimal 10 MB).' };
  var bytes;
  try { bytes = Utilities.base64Decode(b64); }
  catch (e) { return { ok:false, error:'Data template tidak valid' }; }
  if (bytes.length > MAKS) return { ok:false, error:'Template terlalu besar (maksimal 10 MB).' };
  var folder = null, folders = DriveApp.getFoldersByName('ICMI MUBES');
  if (folders.hasNext()) folder = folders.next();
  else folder = DriveApp.createFolder('ICMI MUBES');
  var file = folder.createFile(Utilities.newBlob(bytes, mime, nama));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  // URL tampil langsung agar bisa dimuat canvas frontend.
  var url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w2000';
  setPengaturanSertifikat_({ template_url: url });
  return { ok:true, template_url:url, sertifikat: pengaturanSertifikat_() };
}

// ---- Jadwal Buka/Tutup Absensi ----
// Pengaturan disimpan di sheet Pengaturan (kunci,nilai):
// absensi_buka (datetime mulai), absensi_tutup (datetime selesai),
// absensi_aktif (manual buka/tutup). Waktu diisi admin lewat
// datetime-local dan ditafsirkan sebagai Asia/Jakarta (WIB, UTC+7).
// Belum pernah diatur = absensi terbuka seperti biasa (tanpa jadwal).
function pengaturanAbsensi_() {
  var out = { absensi_buka:'', absensi_tutup:'', absensi_aktif:true };
  rows_(sheet_('Pengaturan')).forEach(function(r){
    var k = String(r[0]);
    if (k === 'absensi_buka' || k === 'absensi_tutup') out[k] = String(r[1] || '');
    if (k === 'absensi_aktif') out.absensi_aktif = (String(r[1]) === 'true' || r[1] === true);
  });
  return out;
}
function setPengaturanAbsensi_(obj) {
  var sh = sheet_('Pengaturan');
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,2).setValues([['kunci','nilai']]);
  var v = sh.getDataRange().getValues(), baris = {};
  for (var i = 1; i < v.length; i++) baris[String(v[i][0])] = i + 1;
  Object.keys(obj).forEach(function(k){
    if (baris[k]) sh.getRange(baris[k], 2).setValue(obj[k]);
    else sh.appendRow([k, obj[k]]);
  });
}
// "2026-12-26T08:30" (datetime-local) ditafsirkan Asia/Jakarta.
function parseWaktuJakarta_(s) {
  s = String(s || '').trim();
  if (!s) return null;
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?$/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] - 7, +m[5], +(m[6] || 0)));
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
function formatPukul_(d) { return Utilities.formatDate(d, TZ, 'HH.mm'); }
function formatTanggalPukul_(d) {
  return Utilities.formatDate(d, TZ, 'dd-MM-yyyy') + ' pukul ' + formatPukul_(d) + ' WIB';
}
// status: 'belum' | 'buka' | 'tutup' | 'nonaktif'
function statusAbsensi_(sekarang) {
  var p = pengaturanAbsensi_();
  var now = sekarang || new Date();
  var buka = parseWaktuJakarta_(p.absensi_buka);
  var tutup = parseWaktuJakarta_(p.absensi_tutup);
  var hasil = { absensi_buka:p.absensi_buka, absensi_tutup:p.absensi_tutup,
                absensi_aktif:p.absensi_aktif, status:'buka', terbuka:true,
                pesan:'Absensi dibuka.' };
  if (!p.absensi_aktif) {
    hasil.status = 'nonaktif'; hasil.terbuka = false;
    hasil.pesan = 'Absensi ditutup oleh admin.';
  } else if (buka && now < buka) {
    hasil.status = 'belum'; hasil.terbuka = false;
    hasil.pesan = 'Absensi belum dibuka, dibuka pukul ' + formatPukul_(buka) +
                  ' WIB (' + formatTanggalPukul_(buka) + ').';
  } else if (tutup && now > tutup) {
    hasil.status = 'tutup'; hasil.terbuka = false;
    hasil.pesan = 'Absensi sudah ditutup pukul ' + formatPukul_(tutup) +
                  ' WIB (' + formatTanggalPukul_(tutup) + ').';
  } else if (tutup) {
    hasil.pesan = 'Absensi dibuka, ditutup pukul ' + formatPukul_(tutup) +
                  ' WIB (' + formatTanggalPukul_(tutup) + ').';
  }
  return hasil;
}
function simpanAbsensi_(body) {
  var buka = String(body.absensi_buka || ''), tutup = String(body.absensi_tutup || '');
  var dBuka = parseWaktuJakarta_(buka), dTutup = parseWaktuJakarta_(tutup);
  if (buka && !dBuka) return { ok:false, error:'Waktu buka absensi tidak valid.' };
  if (tutup && !dTutup) return { ok:false, error:'Waktu tutup absensi tidak valid.' };
  if (dBuka && dTutup && dBuka >= dTutup)
    return { ok:false, error:'Waktu tutup harus setelah waktu buka.' };
  setPengaturanAbsensi_({
    absensi_buka: buka, absensi_tutup: tutup,
    absensi_aktif: body.absensi_aktif ? 'true' : 'false'
  });
  return { ok:true, absensi: statusAbsensi_() };
}
