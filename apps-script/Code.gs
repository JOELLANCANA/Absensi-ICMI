// ============================================================
// Absensi Online ICMI Koordinator Wilayah Aceh
// Backend: Google Spreadsheet + Google Apps Script (Web App)
//
// CARA PASANG:
// 1. Buat Google Spreadsheet baru.
// 2. Extensions > Apps Script, hapus isi editor, paste seluruh file ini.
// 3. Project Settings > Script Properties > tambah: ADMIN_TOKEN = token rahasia Anda.
// 4. Jalankan fungsi setup() sekali (izinkan akses), sheet + 422 peserta dibuat.
// 5. Deploy > New deployment > Web app:
//    Execute as: Me | Who has access: Anyone
// 6. Salin URL Web App (.../exec) ke config.js frontend (APPS_SCRIPT_URL).
// ============================================================

var TZ = 'Asia/Jakarta';
var PESERTA_AWAL = [[1, "Wali Nanggroe Aceh", "Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [2, "Gubernur Aceh", "Wakil Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [3, "Ketua DPRA", "Wakil Ketua", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [4, "Kepala Kejaksaan Tinggi Aceh", "Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [5, "Kakanwil Kemenag Aceh", "Wakil Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [6, "Majelis Adat Aceh (MAA)", "Wakil Sekretaris", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [7, "Majelis Permusyawaratan Ulama (MPU) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [8, "Majelis Pendidikan Aceh (MPA)", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [9, "Panglima Kodam Iskandar Muda", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [10, "Kapolda Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [11, "Kepala Badan Intelijen Negara Daerah (Kabinda) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [12, "Badan Narkotika Nasional (BNN) Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [13, "Mahkamah Syariah Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [14, "Kepala Pengadilan Tinggi Aceh", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [15, "Danlanud", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [16, "Danlanal", "Anggota", "Dewan Pembina ICMI Organisasi Wilayah Aceh"], [17, "Yusny Saby, Prof., Drs., MA., Ph. D.", "Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [18, "Muhibbuthabry, Prof., Dr., M.Ag.", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [19, "Azwar Umri, Drs.", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [20, "Jakfaruddin Husen", "Wakil Ketua", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [21, "Taqwadin, Dr., S.H., S.E., M.S.", "Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [22, "Ilmiza Sa’aduddin Djamal, MBA.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [23, "Muzakkar A Gani, Dr., S.H, M.Si.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [24, "Said Mulyadi, Dr., S.E., M.Si.", "Wakil Sekretaris", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [25, "Sofyan A Gani, Prof., Dr., M.Pd.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [26, "Al Yasa' Abubakar, Prof., Dr., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [27, "Azwar Abu Bakar, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [28, "M. Hasbi Amiruddin, Prof., Dr., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [29, "Syamsuar Basyariah, Prof., Dr., M.Ag.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [30, "A. Malek Raden, Drs., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [31, "A. Malik Musa, S.H., M.Hum.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [32, "Sofyan Sahnur, Prof., Dr., M.Si., MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [33, "T. A. Khalid, M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [34, "Muslim Ayub, S.H., M.H.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [35, "M. Nasir Jamil, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [36, "Ibrahim Bewa, Drs. MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [37, "H. Nazaruddin Dek Gam, S.I.P.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [38, "H. Ghufran Zainal Abidin, MA.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [39, "H. T. Ibrahim, Ir., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [40, "H. M. Salim Fakhry, S.E., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [41, "H. T. Zulkarnain, Drs.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [42, "H. Muslem Aiyub, S.H., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [43, "Ruslan M. Daud, S.E., M.AP.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [44, "Irmawan, S.Sos., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [45, "Jamaluddin Idham, S.H., M.H.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [46, "Irsan Sosiawan, M.B.A.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [47, "Syafei Ibrahim, Prof., Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [48, "H. Ilham Pangestu", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [49, "Darwati A Gani, S.E.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [50, "Sudirman Haji Uma, S.Sos., M.Sos.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [51, "Tgk. Ahmada MZ", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [52, "Amiruddin Idris, Dr., M.Si.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [53, "H. Aminullah Usman, S.E., Ak., M.M.", "Anggota", "Dewan Penasehat ICMI Organisasi Wilayah Aceh"], [54, "Safrizal Zakaria Ali, Dr., Drs., M.Si.", "Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [55, "Mirza Tabrani, Prof. S.E., M.BA, DBA.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [56, "Marwan, Prof. Dr., Ir.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [57, "Alfian, Dr., S.H.I., MA.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [58, "Habiburrahim, Prof., MS, Ph.D.", "Wakil Ketua", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [59, "Mustanir Yahya, Prof. Dr., M.Sc.", "Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [60, "Rustam Effendi, Prof. Dr., S.E., M.Econ.", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [61, "Irawan Abdullah, S.Ag., M.M.", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [62, "M. Suhaily Sofyan, Dr., MA", "Wakil Sekretaris", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [63, "Zulkarnaini Abdullah, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [64, "Asna Husin, Prof., MA., Ph.D.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [65, "Eka Srimulyani, Prof., Ph.D., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [66, "Nyak Amir, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [67, "R. Agung Efriyo Hadi, Ph.D., Ir., M.Sc.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [68, "Wildan, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [69, "Nazaruddin AW, Prof., Dr., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [70, "Ismail Anshari, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [71, "Akhyar Abdullah, Dr., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [72, "Rusli Yusuf, Prof., Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [73, "Faisal A. Rani, Prof, Dr., S.H., M.H.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [74, "Ismail Rasyid, Dr., S.E., M.Tr.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [75, "Jasman J Ma’ruf, Prof., Dr., S.E., MBA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [76, "Khairil Daud, Prof., Dr., lr. M.Eng.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [77, "Ilham Maulana, Prof., Dr., rer., nat., S.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [78, "Hizir Sofyan, Prof., Dr.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [79, "Sulaiman Abda, Drs., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [80, "M. Shabri Abdul Madjid, Prof., Dr., MBA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [81, "Mukhlis Yunus, Prof., Dr., S.E., M.M.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [82, "H. Amiruddin Husein, Dr., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [83, "Mirza Irwansyah, Dr., Ir., MBA, MLA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [84, "Muksin Nyak Umar, Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [85, "Salami Mahmud., Prof., Dr., MA.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [86, "Bustamam Ali, Dr., M.Pd.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [87, "Khairan M. Nur, Dr., M.Ag.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [88, "Rizanizarli, Prof., Dr., S.H., M.H.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [89, "T. Zulham, Prof., Dr., M.Si.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [90, "Faridah, SE., M.Sc.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [91, "Muhammad Aulia, Dr., MTESOL., M.A.", "Anggota", "Dewan Pakar ICMI Organisasi Wilayah Aceh"], [92, "Mujiburrahman, Prof., Dr., M.Ag.", "Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [93, "Safwan, Dr., S.Pd.I., M.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [94, "Reza Idria, Ph.D., M.A.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [95, "Ismed Nur Aj Hasan, S.Sos.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [96, "Taufiq, S.T., M.Si.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [97, "Rajuddin, Prof., Dr., dr., SpOG., Subsp.FER.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [98, "Illiza Sa’adudin Djamal, S.E.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [99, "Naimah Hasan, Dra., MA.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [100, "Aisyah M. Ali, Dra., M.Pd.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [101, "Dasni Husin, S.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [102, "Tarmizi M. Daud, Dr., M.Ag.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [103, "Muslim Zainuddin, Prof., Dr., M.Si.", "Wakil Ketua", "Majelis Pengurus ICMI Wilayah Aceh"], [104, "Apridar, Prof., Dr., S.E., M.Si.", "Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [105, "Muhammad Rizki, Dr., S.Pd.I., M.Pd.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [106, "Sabirin, Dr., S.Sos.I., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [107, "Khairan, Dr., S.Pd., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [108, "Sri Rahmi, Prof., Dr., M.A", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [109, "Hasnul Arifin Melayu, Dr., M.A.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [110, "Lailisma Sofyati, Dra.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [111, "M. Nasir, Dr., M.Si., MA.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [112, "Rahmad Syah Putra, Dr., M.Pd., M.Ag.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [113, "Dzarnisa Araby, Dr., Ir., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [114, "Cut Risya Varlitya, Dr., S.E., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [115, "Zakki Fuad Khalil, S.IP., M.Si.", "Wakil Sekretaris", "Majelis Pengurus ICMI Wilayah Aceh"], [116, "Fadhil Ilyas, S.H., M.H.", "Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [117, "Saiful Musadir, Ir., M.Si", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [118, "Sofiatuddinsyah, S.E., Ak.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [119, "Soraya Devi, Prof. Dr., M.Ag.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [120, "M. Nazir, S.Ag., M.Ag.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [121, "T. Firmansyah, S.E.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [122, "Nursiah, Dr., M.Pd.", "Wakil Bendahara", "Majelis Pengurus ICMI Wilayah Aceh"], [123, "Jasafat, Prof., Dr., MA.", "Ketua", "Departemen Organisasi dan Kelembagaan"], [124, "Muhammad Yasar, Dr., S.TP., M.Sc.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [125, "Nurullah, S.H.I., M.Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [126, "H. Abdul Rajak, S.Ag., M.Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [127, "Nevi Ariani, SE", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [128, "Safirussalim, M.Sc.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [129, "Muhammad Riza, Dr., MA", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [130, "Mahmuddin, Dr., M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Cendekiawan Muda dan Personil"], [131, "Ansari Muhammad, Dr., Ir., S.Pt., M.Si.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [132, "Abu Bakar, Drs., M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [133, "Sarina Aini, Dr., Lc., M.A.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [134, "Muhammad Firdaus, Dr., MA", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [135, "Subhan M. Isa, M. Ag.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [136, "Zikra Noprita, S.T., M.T.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [137, "Irhamna, S.E.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Satuan dan Mekanisme Kerja Organisasi"], [138, "Silahuddin, Dr., M.Ag.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [139, "Suraiya Kamaruzzaman, Ir., ST., LLM., M.T.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [140, "Ismaniar, S.E.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [141, "Mujiburrahman, M.M.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [142, "Umar Bin Abd. Aziz, Dr., S.Ag., S.S., M.A.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [143, "Maimun, S.Pd., MA.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [144, "Jarnawi, S.Ag., M.Pd.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Pengembangan Keanggotaan"], [145, "Saifuddin A Rasyid, Drs., M.Hum.", "Ketua", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [146, "Zulfan, Dr., S.H., M.H.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [147, "Muhammad Makmun", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [148, "Radhi Darmansyah, M.Sc.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [149, "Ichwanul Fitri, S.Ag., M.Kes.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [150, "Ruslan, S.Ag., MGPP.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [151, "Joni Satria, M.Si.", "Anggota", "Departemen Organisasi dan Kelembagaan — Divisi Kemitraan dan Kerjasama Antar Lembaga"], [152, "Bustami Usman, Dr., S.H., SAP, M.Si.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi"], [153, "Safrul Muluk, Prof., S.Ag., MA., M.Ed.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [154, "Amiruddin, Dr., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [155, "Syarwan Joni, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [156, "Muslem Yacob, Dr., S.Ag, M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [157, "Sehat Ihsan Shadiqin, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [158, "Wahdi, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [159, "Jamaluddin, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Pendidikan dan Pelatihan"], [160, "Fairuzzabadi, Dr., S.E., M.Sc.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [161, "T. Zulfikar, Prof., Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [162, "Rizal Munadi, Dr., Ir., M.T.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [163, "Edward M.Nur, Dr., S.E., MM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [164, "Yusran Asnawi, Dr., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [165, "M. Dayyan, Dr., M.Sc", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [166, "Jamaluddin Thaib, Dr. MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan Tinggi"], [167, "Murthalamuddin, S.Pd., M.SP.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [168, "Munawar AR, M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [169, "Arif Fadillah, S.I.Kom, M.M.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [170, "Samsul Bahri, Dr., S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [171, "A. Razak, S.Pd. M.SM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [172, "Muliadi Kurdi, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [173, "Mulkan Fadhli, M.T.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pendidikan dan Vokasi"], [174, "Saifullah Maysa, Dr., S.Ag., M.A.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [175, "Musradinur, Dr., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [176, "Saiful, Dr., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [177, "Arief Fadillah, S.I.Kom., M.Sos.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [178, "Muliadi Makmuman, Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [179, "Azmil Hasan Lubis, M.Pd.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [180, "Muhammad Al Akhyar Buchari, M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Sumberdaya Pendidikan dan Tenaga Kependidikan"], [181, "Marthunis, D.E.A., S.T.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [182, "H. Abdurahman Ahmad, Drs., M.M.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [183, "Isfannusir, Dr., S.Ag., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [184, "Nevi Hasnita, Dr., S.Ag., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [185, "Muammar Yulian, M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [186, "Amrullah Bustamam, Dr., S.H., LLM.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [187, "Furqan, Dr., MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengembangan Beasiswa"], [188, "Fakruddin Lahmuddin, S.Ag., M.Pd.", "Ketua", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [189, "T. Mardhatillah, S.HI., M.H.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [190, "Fahrur Rijal, Dr. MA.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [191, "Siti Zahara, S.Pd., M.Si.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [192, "Khalid Muddatstsir, Lc., M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [193, "Muhajirul Fadli, Dr., Lc., M.A.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [194, "Ainal Mardhiah, M.Ag.", "Anggota", "Departemen Pengembangan Pendidikan, SDM dan Kaderisasi — Divisi Pengebangan Pendidikan Dayah, Pesantren dan Masjid"], [195, "Sugito, SE., M.E.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi"], [196, "T. Murdani, Ph.D., M.Develop.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [197, "Azizon Nurza, Ir.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [198, "Azhar Idris, Ir.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [199, "Asrul Abbas, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [200, "Saifudin A. Malik, SKM", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [201, "Samsul Bahri, S.Ag., S.E., M.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [202, "Muhammad Iqbal, SE., MM.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pemberdayaan Ekonomi Umat dan Kewirausahaan/Koperasi"], [203, "Mawardi M. Nur, S.E., M.B.A.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [204, "Amri, Dr., S.E., M.Si.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [205, "Iskandar Nurdin, S.E., M.Si", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [206, "Hilmi, S.Ag., M.Pd.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [207, "Yusri Ahmad, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [208, "Ibnu Hasyim HR, Drs., M.M.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [209, "Zakaria A Gani, S.P.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Lembaga Keuangan dan Permodalan"], [210, "Nazamuddin, Prof., Dr., MA.", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [211, "Irfandi Djailani, Ph.D., M.B.A.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [212, "Muhammad Hambal, Prof. Dr, drh.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [213, "Muhammad Cut Bit, S.Pd., M.Pd.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [214, "Teuku Muhammad Zulfikar, Ir, ST, MT.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [215, "Muhammadar, Dr., S.T., MP.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [216, "Samsuardi, Dr., M.A.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agrobisnis dan Agroindustri"], [217, "Mustafa Sabri, Dr., Drh, M.P", "Ketua", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [218, "Abdullah, Dr., M.Si.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [219, "Monalisa, Dr., Sp. MP.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [220, "Muhammad Iqbal Lintang D, S.Pt.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [221, "Syarifah Yusna, S.H.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [222, "Fairus M. Nur Ibrahim, Dr., MA.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [223, "Sofyan Haris, S.E.", "Anggota", "Departemen Pengembangan Kewirausahaan dan Ekonomi — Divisi Pengembangan Agromaritim dan Sumber Daya Alam"], [224, "Misran Fuadi, Dr. S.Ag., M.Ap.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama"], [225, "Iskandar Ibrahim, Ph.D., MA.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [226, "M. Ridha, Dr., M.Ag.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [227, "Amir Khalis, Dr., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [228, "Tgk. Masrul Aidi Lc", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [229, "Hamdi Yusliani, Dr., S.Pd.I., M.A.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [230, "Salman Al Farisi, Dr., S.Ag., M.Pd.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [231, "Siti Zahra A Jalil, S.Pd., M.Si.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Syariat Islam dan Dakwah"], [232, "Muqni Affan, Dr. Lc., M.A.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [233, "Zahrol Fajri, S.H., M.H.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [234, "Fithriady, Ph.D., Lc., M.A.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [235, "Suraiya IT, Dr.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [236, "Almuzanni, S.Sos.I., M.Sos.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [237, "Hanif Dahlan, Lc., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [238, "Rusmadi, S.H.I.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Tarikh dan Peradaban Islam"], [239, "Mulia Rahman, Dr., S.Pd.I., MA.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [240, "Danil Akbar Taqwadin, Ph.D., BIA, MSc.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [241, "Iflan Nauval, dr. M.ScIH, Sp.GK(K)", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [242, "Muhammad Fadhil, S.T., M.T.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [243, "Said Usman, Dr., S.Pd., M.Kes.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [244, "Azhari, S.Sos.I., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [245, "Nasrullah Jailani, S.E., M.E.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Karakter Generasi Muda Melenial"], [246, "Tuanku Muhammad, S.Pd.I., M.Ag.", "Ketua", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [247, "Salman Abdul Muthalib, Prof., Dr., Lc., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [248, "Zulbaidi S.P., M.M.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [249, "Cut Meurah Yeni, dr. Spo.G.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [250, "Salmiah Jamil, Dra., M.Pd.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [251, "Cut Nur Nabilah Fildzah, S.T., M.Ling.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [252, "Mixsalmina, Ph.D., S.E., MA.", "Anggota", "Departemen Syariat Islam dan Moderasi Beragama — Divisi Pengembangan Sumberdaya Insani"], [253, "Muhammad Yasir Yusuf, Prof., Dr., MA.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi"], [254, "Teuku Reza Ferasyi, Prof., Ph.D. drh., M.Sc.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [255, "Mukhlisuddin Ilyas, Dr., M.Pd", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [256, "Nyak Umar, S.E., M.Si.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [257, "Emi Yasir, Dr., Lc., M.A.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [258, "M. Nur, S.Sos., M.I. Kom.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [259, "Afdhal Purnama, M.Sos.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [260, "Tathahira, M.Ed.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Penelitian dan Pengembangan IMTAQ dan IPTEK"], [261, "Nizamuddin, Dr., M.Info.Sc.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [262, "Hafidl Arsy, Ir., B.Eng.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [263, "Khairizzaman, Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [264, "Munawarsyah, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [265, "Riswandi, Ph.D., S.E., MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [266, "H. Sri Suyanta, Prof., Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [267, "Zulfahmi, Dr., S.Pd.I., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pelayanan Kemasyarakatan dan Penerapan IMTAQ dan IPTEK"], [268, "Saifullah Muhammad, Dr., S.T., M.Eng.", "Ketua", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [269, "Tgk. Bustamam Usman, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [270, "Husna Amin, Prof., Dr., M.Ag.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [271, "Darlis Azis, MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [272, "Syahrul Riza, Dr., MA.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [273, "Zulkarnaen, S.Pd, M.Pd.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [274, "Nurjani Abdullah Ir. M.H.", "Anggota", "Departemen Pengembangan IMTAQ-IPTEK dan Inovasi — Divisi Pengembangan Jaringan Kelembagaan IMTAQ dan IPTEK"], [275, "Kamaruzzaman Bustaman Ahmad, Prof., Dr., MA.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan"], [276, "Zahratul Idami, Prof., Dr., S.H., H.Mum.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [277, "Sulaiman Tripa, Prof. Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [278, "Azhari Yahya, Prof., Dr., S.H., MCL., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [279, "Muhammad Ya'kub AK, S.Ag., L.L.M., Ph.D.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [280, "Sri Walny Rahayu, Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [281, "Muhammad Fadhil, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [282, "Edi Yuhermansyah, LL.M.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Penyuluhan Hukum"], [283, "Muhammad Insa Ansari, Dr., S.H., M.H.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [284, "Haizir Sulaiman, S.H., M.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [285, "Muhammad Haikal Daudy, S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [286, "Muhammad Iqbal, S.Ag., M.H", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [287, "Lia Sautunnida, Ph.D., S.H., M.C.L.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [288, "T. Surya Reza, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [289, "Tasmiati EMSA, Dr., S.H., M.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pemasyarakatan HAM dan Advokasi"], [290, "Syarifuddin, Ph.D., M.Ag.", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [291, "H. M. Kamaruzzaman HKL, S.E.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [292, "Hamdani, Drs.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [293, "Fauzan Santa", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [294, "Muhammad Iqbal, Dr., M.Si.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [295, "Muhammad Aminullah, Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [296, "Ellin Nita Sari Lubis, S.H.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Pengkajian dan Pengembangan Kebudayaan Islam"], [297, "Bustami Abubakar, Dr. S.Hum .", "Ketua", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [298, "Muhajir Al Fairusy, Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [299, "Nur Chalis, Prof., Dr., MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [300, "D Keumalawati", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [301, "Jovial Pally Taran, MA.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [302, "Hermansyah, M.Th., M.A.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [303, "Ahmad Zaki Husaini, S.Hum.", "Anggota", "Departemen Hukum, HAM dan Pengembangan Kebudayaan — Divisi Apresiasi dan Dialog Kebudayaan"], [304, "Abd Mujahid Hamdan, DR., M.Sc.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi"], [305, "Irfannusir Rasman, S.E., S.Ag., M.Ikom.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [306, "Zainal Arifin, S.Ag.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [307, "Aryos Nivada, Dr., M.Hum.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [308, "Bukhari M. Ali", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [309, "Arkin, S.IP.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [310, "Rahmi Fajri", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [311, "Muchlis, S.Pd.I., M.Sos.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Komunikasi dan Media Massa"], [312, "Taufik Fuadi Abidin, Prof. Dr., S.Si., M.Tech.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [313, "Nazaruddin Musa, Ph.D.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [314, "Ghufran Ibnu Yasa, M.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [315, "Hendri Ahmadian, Dr. M.I.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [316, "Fayyad Zafran, S.T.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [317, "Khairan AR, M.Kom.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [318, "Davi Abdullah, S.T., M.Sn.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Digitalisasi dan AI"], [319, "Kahlil Muchtar, Dr., Ir., S.T., M.Eng.", "Ketua", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [320, "Dahlan Abdullah, Prof., Dr., Ir., M.Kom, IPU.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [321, "Abdullah, Prof., Dr., M.Pd.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [322, "Mukhsinuddin, Dr., M.M.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [323, "M. Isa Aliman, Drs.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [324, "Eka Saputra, S.Sos., M.Kom.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [325, "Sri Nengsih, Dr., M.Sc.", "Anggota", "Departemen Pengembangan Media, Komunikasi dan Teknologi Informasi — Divisi Pengembangan Inovasi"], [326, "Hendra Kurniawan, Dr., dr. M.Sc, Sp.P (K)", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat"], [327, "Munthadar M. Isa, dr, SpB, SpBA(K)", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [328, "Teuku Muhammad Iqbal Muttaqien, M.Med. Sc, Sp.KJ., dr.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [329, "Azwar, Dr.dr., SpMK, SpTHT-KL", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [330, "Muhammad Fuad dr, Sp,PD, KHOM", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [331, "Bambang Irawan, dr., M.Biomed.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [332, "Novina Rahmawati, DR. dr. M.Si. Med., Sp.THTBKL, Sub.Sp.N.O (K)", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [333, "Iskandar Zakaria, Dr.dr, Sp. Rad. Sp.THTBKL, Sub.Sp.N.O (K)", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesehatan Masyarakat"], [334, "Iskandarsyah Madjid, Dr., M.Sc.", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [335, "Rita Meutia, Dr., S.E., M.Si,", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [336, "Faisal Ilyas, S.E., M.M.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [337, "Radhiana Azmi, S.E., M.M.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [338, "Muhammad Jais, S.E., M.Sc. IBF.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [339, "Khairil Huda, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [340, "Cut Intan Arifah, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Lapangan Kerja dan UMKM"], [341, "Tati Meutia Asmara, S.KH, M.Si.", "Ketua", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [342, "Teuku Zulyadi, Ph.D., M.Kesos", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [343, "Khairan Husaini, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [344, "Juli Saidi, S.Sos.I.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [345, "Asmawati, Dr., M.Ag.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [346, "Maiza Duana, SKM., M.Kes.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [347, "Farah Fadhilah, S.E.", "Anggota", "Departemen Kesehatan dan Kesejahteraan Masyarakat — Divisi Kesejahteraan Masyarakat"], [348, "Kusmawati Hatta, Prof., Dr., M.Pd.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak"], [349, "Nashriah, Dr., MA.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [350, "Mustabsyirah M. Husein, Dra., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [351, "Rasyidah, Dr., M.Ag", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [352, "Ns. Rina Karmila, S.Kep., M.Kep.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [353, "Raiyan Fairozi, dr., S.Ked.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [354, "Taufik Adanur, Dr., MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [355, "Dicky Saputra, S.Pd., M.M.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan SDM Perempuan dan Anak"], [356, "Hj. Asmahan, Ph.D., S.Ag., M.H., Sc.ASL.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [357, "Muazzinah, B.Sc., MPA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [358, "Kasumi Sulaiman, Dra. MM", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [359, "Marlianita, S.H., M.Hum.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [360, "Ida Friatna, Dr., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [361, "Mirza Fanzikri", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [362, "Rasulun Iman, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Politik Perempuan"], [363, "Dahlia, S.Ag., M.Ag.", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [364, "Lindawati, S.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [365, "Zaiyana Fitri, S.T.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [366, "Agustin Hanapi, Dr., M.Ag.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [367, "Djusiah Jamaran", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [368, "Afrida, SE., M.Si.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [369, "Ramli, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Agama dan Sosial Perempuan"], [370, "Adzniar Araby, Ir", "Ketua", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [371, "Dora Darussalam, Dr., dr., Sp.A (K)", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [372, "Elfiana, S.H., M.Si.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [373, "Faizatul Faridy, M.Pd.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [374, "Rosnidarwati, Dr., S.Ag., MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [375, "Sri Andayani Binti Mahdi Yusuf, Ph.D., B.Ed., M.Ed.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [376, "Fadli, S.Ag, MA.", "Anggota", "Departemen Pemberdayaan Perempuan dan Perlindungan Anak — Divisi Pemberdayaan Anak dan Remaja"], [377, "Kombes Pol Carlie Syahputra Bustamam, S.I.K., M.H.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan"], [378, "Baginda, S.H., M.M.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [379, "Mansari, Dr., S.H., M.H.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [380, "Muhammad Zubir, S.H., M.H.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [381, "Fatimah Ibda, Ph.D., M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [382, "Muslimah, M.Ed.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [383, "Barmawi, Dr. S.Ag., M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [384, "Usfur Ridha, S.Psi., M.Psi.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Narkotika, Psikotropika dan Zat Adiktif (NAPZA)"], [385, "H. Teuku Adian Makmur Rizqullah, SP.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [386, "Samsul Kamal, Dr., M.Pd.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [387, "Nur Aida, Dr., Eng.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [388, "Aulia Rohendi, M.Sc.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [389, "Risna Rahmi, Ph.D.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [390, "Zya Deyna Meutia, Dr., M.T.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [391, "Jamaluddinsyah, M.Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Pelestarian Lingkungan Hidup"], [392, "Fauzi Umar, Ir., M.M.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [393, "Dirhamsyah, Prof. Dr., M.T., IPU.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [394, "Nurmalahayati, Ph.D., M.Sc.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [395, "Fadhli Ali, SE, M. Si.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [396, "Miftach Tjut Adek", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [397, "Teuku Nasri, SE.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [398, "Muhammad Hasan Bangka, S.SI, M.Si", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Mitigasi Bencana"], [399, "Nazli, Prof. Dr., S.Si., M.Si.", "Ketua", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [400, "T. M. Zulfikar, Dr., Ir., MP.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [401, "Suardi M. Nur, Ph.D.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [402, "Zubir Husen, Ir., S.E.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [403, "Edy Kurniawan, S.E.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [404, "Afdhalul Rajai Elfaridy, S.T., M.T.", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [405, "Chenni septarita, Dr., S.E., M.Si", "Anggota", "Departemen NAPZA, Lingkungan Hidup dan Energi Terbarukan — Divisi Energi Terbarukan"], [406, "Safriadi, Dr., S.Pd.I., M.Pd.", "Ketua", "Departemen Official MPW ICMI Aceh"], [407, "Muzawir Amir, S.Kom., M.Si.", "Anggota", "Departemen Official MPW ICMI Aceh"], [408, "Muhajir, M.T.", "Anggota", "Departemen Official MPW ICMI Aceh"], [409, "Ira Maghfirah, S.T.", "Anggota", "Departemen Official MPW ICMI Aceh"], [410, "Rini Elvina, S.E.", "Anggota", "Departemen Official MPW ICMI Aceh"], [411, "Iis Marsithah, Dr., S.Pd.I., M.Pd.", "Anggota", "Departemen Official MPW ICMI Aceh"], [412, "Syamira Balqis Jasafat, S.E.", "Anggota", "Departemen Official MPW ICMI Aceh"], [413, "Sofyan, Dr., M.Pd.", "Ketua", "KOORDINATOR WILAYAH I : Banda Aceh, Aceh Besar, Sabang, Pidie, Pidie Jaya"], [414, "H. Jamaluddin, S.T., M.M.", "Sekretaris", "KOORDINATOR WILAYAH I : Banda Aceh, Aceh Besar, Sabang, Pidie, Pidie Jaya"], [415, "Basri Prof. Dr., M.Pd.", "Ketua", "KOORDINATOR WILAYAH II : Bireuen, Aceh Utara Lhokseumawe, Aceh timur, Langsa, Aceh Tamiang"], [416, "Azhari, Dr. S.E., M.Si. AK., CA.", "Sekretaris", "KOORDINATOR WILAYAH II : Bireuen, Aceh Utara Lhokseumawe, Aceh timur, Langsa, Aceh Tamiang"], [417, "Ridwan Nurdin, Prof., Dr., MCL", "Ketua", "KOORDINATOR WILAYAH III : Bener Meriah, Aceh Tengah, Gayo Lues, Aceh Tenggara"], [418, "Tgk. Jamarin", "Sekretaris", "KOORDINATOR WILAYAH III : Bener Meriah, Aceh Tengah, Gayo Lues, Aceh Tenggara"], [419, "T. Raja Keumangan, Dr., S.H., M.H.", "Ketua", "KOORDINATOR WILAYAH IV : Aceh Jaya, Aceh Barat, Simeulue, Nagan Raya"], [420, "Edwarsyah, Dr., Ir., S.P., M.P.", "Sekretaris", "KOORDINATOR WILAYAH IV : Aceh Jaya, Aceh Barat, Simeulue, Nagan Raya"], [421, "H. M. Rasyid Bancin, Lc.", "Ketua", "KOORDINATOR WILAYAH V : Aceh Barat Daya, Aceh Selatan, Subulussalam, Aceh Singkil"], [422, "H. Marwan Z, Dr., M.M.", "Sekretaris", "KOORDINATOR WILAYAH V : Aceh Barat Daya, Aceh Selatan, Subulussalam, Aceh Singkil"]];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(nama) {
  var sh = ss_().getSheetByName(nama);
  if (!sh) sh = ss_().insertSheet(nama);
  return sh;
}
function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
// ---- Format tanggal tampilan Indonesia (WIB) ----
// Nilai tanggal di Spreadsheet sering terbaca sebagai Date; String(Date)
// menghasilkan "Fri Dec 25 2026 ... GMT+0700 (Waktu Indochina)".
// Semua tanggal untuk client diformat di sini: "Jumat, 25 Desember 2026"
// (+ " pukul 08.30 WIB" bila ada jamnya). Kunci internal yyyy-MM-dd
// untuk kehadiran/rekap TIDAK diubah.
var NAMA_HARI_ID = ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
var NAMA_BULAN_ID = ['Januari','Februari','Maret','April','Mei','Juni','Juli',
  'Agustus','September','Oktober','November','Desember'];
function keDate_(nilai) {
  if (nilai instanceof Date) return isNaN(nilai.getTime()) ? null : nilai;
  var teks = String(nilai || '').trim();
  if (!teks) return null;
  var m = teks.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) // tanggal/jam polos ditafsirkan Asia/Jakarta
    return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], (+(m[4] || 0)) - 7, +(m[5] || 0), +(m[6] || 0)));
  var d = new Date(teks); // mis. string GMT lama
  return isNaN(d.getTime()) ? null : d;
}
function formatTanggalWIB_(nilai) {
  if (nilai instanceof Date && nilai.getFullYear() < 1900)
    return formatTanggalWIB_(hariIni_() + ' ' + jamDariSel_(nilai));
  if (String(nilai || '').indexOf('1899') >= 0)
    return formatTanggalWIB_(hariIni_() + ' ' + jamDariSel_(nilai));
  var d = keDate_(nilai);
  if (!d) return String(nilai || '');
  var ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd').split('-');
  var hari = NAMA_HARI_ID[new Date(Date.UTC(+ymd[0], +ymd[1] - 1, +ymd[2])).getUTCDay()];
  var teks = hari + ', ' + Utilities.formatDate(d, TZ, 'd') + ' ' +
    NAMA_BULAN_ID[Number(Utilities.formatDate(d, TZ, 'M')) - 1] + ' ' +
    Utilities.formatDate(d, TZ, 'yyyy');
  var jam = Utilities.formatDate(d, TZ, 'HH.mm');
  if (jam !== '00.00') teks += ' pukul ' + jam + ' WIB';
  return teks;
}


// Sel waktu di Sheets terbaca sebagai Date 1899-12-30 (jam saja).
// Kembalikan jam dindingnya "HH:mm:ss", jangan String(Date) mentah
// ("Sat Dec 30 1899 07:38:12 GMT+0642") yang tampil ke peserta.
function jamDariSel_(nilai) {
  if (nilai instanceof Date) return Utilities.formatDate(nilai, TZ, 'HH:mm:ss');
  var m = String(nilai || '').match(/(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?/);
  if (!m) return String(nilai || '');
  return (m[1].length < 2 ? '0' : '') + m[1] + ':' + m[2] + ':' + (m[3] || '00');
}
function jamSekarang_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm:ss'); }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
function rows_(sh) {
  var v = sh.getDataRange().getValues();
  return v.length > 1 ? v.slice(1) : [];
}
// ---- Cache (real-time cepat saat banyak peserta bersamaan) ----
// Peserta & pengaturan jarang berubah: cache 5 menit, diinvalidasi
// saat admin mengubah data. Kehadiran selalu dibaca segar.
var CACHE_TTL = 300;
function cacheAmbil_(kunci) {
  try { var v = CacheService.getScriptCache().get(kunci); return v ? JSON.parse(v) : null; }
  catch (e) { return null; }
}
function cacheSimpan_(kunci, nilai, ttl) {
  try { CacheService.getScriptCache().put(kunci, JSON.stringify(nilai), ttl || CACHE_TTL); } catch (e) {}
}
function cacheHapus_() {
  try { CacheService.getScriptCache().removeAll(
    ['peserta','komisiJ','pengaturanAbsensi','pengaturanSertifikat','pengumuman','bahan']); } catch (e) {}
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
  // Komisi peserta ada di kolom J sheet Peserta (diisi manual panitia);
  // simpan dulu per id agar setup() ulang tidak menghapusnya.
  var komisiLama = {};
  if (p.getLastRow() > 1) {
    p.getRange(2,1,p.getLastRow()-1,10).getValues().forEach(function(r){
      if (r[9]) komisiLama[Number(r[0])] = String(r[9]).trim();
    });
  }
  p.clear();
  p.getRange(1,1,1,4).setValues([['id','nama','jabatan','unit']]);
  p.getRange(1,10).setValue('komisi');
  p.getRange(2,1,PESERTA_AWAL.length,4).setValues(PESERTA_AWAL);
  var kolomKomisi = PESERTA_AWAL.map(function(r){ return [komisiLama[Number(r[0])] || '']; });
  p.getRange(2,10,PESERTA_AWAL.length,1).setValues(kolomKomisi);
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
  sheetKartu_(); // KartuPeserta: kartu yang sudah didownload peserta/admin
  sheetKonfirmasi_(); // Konfirmasi: konfirmasi kehadiran sebelum hari-H
  sheetKehadiranKomisi_(); // KehadiranKomisi: absensi per komisi
  return 'Setup selesai: ' + PESERTA_AWAL.length + ' peserta dimuat.';
}

// Komisi dibaca LIVE dari kolom J sheet Peserta (bukan hardcode):
// peta id->komisi di-cache hanya 30 detik, jadi perubahan komisi
// peserta di sheet langsung tercermin maksimal 30 detik kemudian,
// tanpa menunggu cache peserta 5 menit.
function petaKomisiJ_() {
  var c = cacheAmbil_('komisiJ');
  if (c) return c;
  var peta = {};
  rows_(sheet_('Peserta')).forEach(function(r){
    peta[Number(r[0])] = String(r[9] || '').trim(); // kolom J
  });
  cacheSimpan_('komisiJ', peta, 30);
  return peta;
}
function daftarPeserta_() {
  var c = cacheAmbil_('peserta');
  var daftar;
  if (c) daftar = c;
  else {
    daftar = rows_(sheet_('Peserta')).map(function(r){
      return { id:Number(r[0]), nama:String(r[1]), jabatan:String(r[2]), unit:String(r[3]),
               komisi:String(r[9] || '').trim() }; // kolom J sheet Peserta
    });
    cacheSimpan_('peserta', daftar);
  }
  var peta = petaKomisiJ_();
  daftar.forEach(function(p){ p.komisi = peta[p.id] || ''; });
  return daftar;
}
function daftarPengumuman_() {
  var c = cacheAmbil_('pengumuman');
  if (c) return c;
  var daftar = rows_(sheet_('Pengumuman')).map(function(r){
    return { id:Number(r[0]), judul:String(r[1]), isi:String(r[2]), tanggal:formatTanggalWIB_(r[3]) };
  }).reverse();
  cacheSimpan_('pengumuman', daftar);
  return daftar;
}
function daftarBahan_() {
  var c = cacheAmbil_('bahan');
  if (c) return c;
  var daftar = rows_(sheet_('Bahan')).map(function(r){
    return { id:Number(r[0]), nama_file:String(r[1]), jenis:String(r[2]), url:String(r[3]), tanggal:formatTanggalWIB_(r[4]) };
  }).reverse();
  cacheSimpan_('bahan', daftar);
  return daftar;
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
      waktu: jamDariSel_(r[2]),
      status: normalisasiStatus_(r[3]) || 'Hadir', // data lama tanpa status = Hadir
      pewakil: String(r[4] || '')
    };
  });
  return map;
}

// ---- Konfirmasi Kehadiran (sebelum hari-H) ----
// Terpisah dari absensi hari-H: tidak mengubah angka absensi, kartu
// peserta, maupun sertifikat. Sekali per peserta (anti-dobel di server,
// di bawah LockService doPost). Sheet Konfirmasi(peserta_id,tanggal,waktu)
// dibuat otomatis saat pertama dipakai, jadi setup() ulang tidak wajib.
function sheetKonfirmasi_() {
  var sh = sheet_('Konfirmasi');
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,3).setValues([['peserta_id','tanggal','waktu']]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function petaKonfirmasi_() {
  var map = {};
  rows_(sheetKonfirmasi_()).forEach(function(r){
    var t = r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1]);
    map[Number(r[0])] = { tanggal:t, waktu:jamDariSel_(r[2]) };
  });
  return map;
}
function ringkasanKonfirmasi_(total) {
  var map = petaKonfirmasi_();
  var daftar = Object.keys(map).map(function(id){
    return [Number(id), map[id].tanggal, map[id].waktu];
  });
  return { sudah:daftar.length, belum:total - daftar.length, total:total, daftar:daftar };
}
// ---- Absensi Per Komisi ----
// Komisi peserta dari kolom J sheet Peserta (mis. Komisi I..IV); yang
// kolom J-nya kosong belum masuk komisi. Kehadiran komisi disimpan
// terpisah di sheet KehadiranKomisi(peserta_id,komisi,tanggal,waktu,
// status,pewakil) agar tidak mengubah absensi utama/konfirmasi/kartu/
// sertifikat. Aturan sama dengan absensi utama: mengikuti jadwal
// buka/tutup, Hadir/Diwakilkan (pewakil wajib), sekali per peserta,
// dan peserta yang sudah absensi utama tidak bisa absensi komisi lagi.
function sheetKehadiranKomisi_() {
  var sh = sheet_('KehadiranKomisi');
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,6).setValues([['peserta_id','komisi','tanggal','waktu','status','pewakil']]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function petaKehadiranKomisi_(tanggal) {
  var map = {};
  rows_(sheetKehadiranKomisi_()).forEach(function(r){
    var t = r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'yyyy-MM-dd') : String(r[2]);
    if (t === tanggal) map[Number(r[0])] = {
      komisi:String(r[1] || ''), waktu:jamDariSel_(r[3]),
      status: normalisasiStatus_(r[4]) || 'Hadir', pewakil:String(r[5] || '')
    };
  });
  return map;
}
function ringkasanKomisi_(peserta, tanggal) {
  var map = petaKehadiranKomisi_(tanggal);
  var per = {}, tanpaKomisi = 0;
  peserta.forEach(function(p){
    if (!p.komisi) { tanpaKomisi++; return; }
    if (!per[p.komisi]) per[p.komisi] = { komisi:p.komisi, hadir:0, diwakilkan:0, sudah:0, belum:0, total:0 };
    var k = per[p.komisi]; k.total++;
    var h = map[p.id];
    if (h) { k.sudah++; if (h.status === 'Diwakilkan') k.diwakilkan++; else k.hadir++; }
    else k.belum++;
  });
  var daftar = Object.keys(map).map(function(id){
    var h = map[id];
    return [Number(id), h.status, h.waktu, h.pewakil, h.komisi];
  });
  return { per_komisi:Object.keys(per).sort().map(function(n){ return per[n]; }),
           tanpa_komisi:tanpaKomisi, daftar:daftar };
}
function state_(tanggal) {
  tanggal = tanggal || hariIni_();
  var hadir = kehadiranTanggal_(tanggal);
  var konfirmasi = petaKonfirmasi_();
  var kehadiranKomisi = petaKehadiranKomisi_(tanggal);
  var peserta = daftarPeserta_().map(function(p){
    p.hadir = Object.prototype.hasOwnProperty.call(hadir, p.id);
    p.waktu = p.hadir ? hadir[p.id].waktu : '';
    p.status = p.hadir ? hadir[p.id].status : ''; // 'Hadir' | 'Diwakilkan' | ''
    p.pewakil = p.hadir ? hadir[p.id].pewakil : '';
    var hk = kehadiranKomisi[p.id];
    p.komisi_hadir = !!hk;
    p.status_komisi = hk ? hk.status : '';
    p.pewakil_komisi = hk ? hk.pewakil : '';
    p.waktu_komisi = hk ? hk.waktu : '';
    p.konfirmasi = Object.prototype.hasOwnProperty.call(konfirmasi, p.id);
    p.tanggal_konfirmasi = p.konfirmasi ? konfirmasi[p.id].tanggal : '';
    p.waktu_konfirmasi = p.konfirmasi ? konfirmasi[p.id].waktu : '';
    return p;
  });
  var sudah = peserta.filter(function(p){ return p.hadir; }).length;
  var jmlHadir = peserta.filter(function(p){ return p.status === 'Hadir'; }).length;
  var jmlDiwakilkan = peserta.filter(function(p){ return p.status === 'Diwakilkan'; }).length;
  return {
    ok:true, tanggal:tanggal, peserta:peserta,
    ringkasan:{ sudah:sudah, hadir:jmlHadir, diwakilkan:jmlDiwakilkan,
                belum:peserta.length - sudah, total:peserta.length },
    pengumuman: daftarPengumuman_(),
    bahan: daftarBahan_(),
    sertifikat: pengaturanSertifikat_(),
    absensi: statusAbsensi_(),
    konfirmasi: ringkasanKonfirmasi_(peserta.length),
    komisi: ringkasanKomisi_(peserta, tanggal),
    sekarang: new Date().toISOString()
  };
}

// Endpoint ringkas untuk polling real-time (5 detik): jauh lebih kecil
// dari state penuh — tanpa 422 nama/jabatan/unit, hanya id yang hadir.
// versi = sidik isi; client melewatkan render bila versi sama.
function ringkas_() {
  var tanggal = hariIni_();
  var hadirMap = kehadiranTanggal_(tanggal);
  var total = daftarPeserta_().length;
  var hadir = Object.keys(hadirMap).map(function(id){
    var h = hadirMap[id];
    return [Number(id), h.status, h.waktu, h.pewakil];
  });
  var jmlHadir = hadir.filter(function(h){ return h[1] === 'Hadir'; }).length;
  var isi = {
    ok:true, tanggal:tanggal,
    ringkasan:{ sudah:hadir.length, hadir:jmlHadir, diwakilkan:hadir.length - jmlHadir,
                belum:total - hadir.length, total:total },
    hadir:hadir,
    pengumuman:daftarPengumuman_(), bahan:daftarBahan_(),
    sertifikat:pengaturanSertifikat_(), absensi:statusAbsensi_(),
    konfirmasi:ringkasanKonfirmasi_(total),
    komisi:ringkasanKomisi_(daftarPeserta_(), tanggal)
  };
  var sidik = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(isi));
  isi.versi = sidik.map(function(b){ return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  isi.sekarang = new Date().toISOString();
  return isi;
}

function doGet(e) {
  try {
    var a = (e.parameter.action || 'state');
    if (a === 'ringkas') return json_(ringkas_());
    if (a === 'state' || a === 'rekap') return json_(state_(e.parameter.tanggal));
    return json_({ ok:false, error:'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok:false, error:String(err) }); }
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  // Lock hanya untuk aksi yang butuh anti-dobel/urut (absen, konfirmasi,
  // absen komisi, batal/reset kehadiran). Aksi admin lain (pengumuman,
  // bahan, pengaturan) dan upload Drive tanpa lock agar tidak ikut
  // gagal saat lock absensi sedang sibuk.
  var perluLock = ['absen','konfirmasi','absenKomisi','batalkan','reset_hari',
                   'konfirmasi_batalkan','konfirmasi_reset','komisi_batalkan','komisi_reset_hari']
                  .indexOf(body.action) >= 0;
  var lock = LockService.getScriptLock();
  var lockDidapat = false;
  if (perluLock) {
    // tryLock di dalam penanganan error: timeout harus kembali sebagai
    // JSON rapi, bukan halaman error HTML tanpa CORS (browser lalu
    // melaporkannya sebagai "Failed to fetch").
    try { lockDidapat = lock.tryLock(30000); } catch (eLock) { lockDidapat = false; }
    if (!lockDidapat)
      return json_({ ok:false, sibuk:true,
        error:'Server sedang sibuk, silakan coba lagi beberapa detik.' });
  }
  try {
    var a = body.action;
    if (a === 'absen') {
      var statusAbs = statusAbsensi_();
      if (!statusAbs.terbuka)
        return json_({ ok:false, absensi_tutup:true, error:statusAbs.pesan });
      var id = Number(body.peserta_id);
      var ada = daftarPeserta_().some(function(p){ return p.id === id; });
      if (!ada) return json_({ ok:false, error:'Nama tidak ada dalam daftar SK' });
      var vs = validasiStatusKehadiran_(body);
      if (vs.error) return json_({ ok:false, status:'status_tidak_valid', error:vs.error });
      var tgl = hariIni_();
      var prev = kehadiranTanggal_(tgl)[id];
      if (prev) return json_({ ok:false, sudah_hadir:true, status_kehadiran:prev.status, pewakil:prev.pewakil, waktu:prev.waktu,
        error:'Sudah melakukan absensi hari ini (' + labelStatus_(prev.status, prev.pewakil) + ') pukul ' + prev.waktu });
      var jam = jamSekarang_();
      sheet_('Kehadiran').appendRow([id, tgl, jam, vs.status, vs.pewakil]);
      return json_({ ok:true, tanggal:tgl, waktu:jam, status_kehadiran:vs.status, pewakil:vs.pewakil });
    }
    if (a === 'catatKartu') return json_(catatKartu_(body));
    if (a === 'konfirmasi') {
      var idK = Number(body.peserta_id);
      var adaK = daftarPeserta_().some(function(p){ return p.id === idK; });
      if (!adaK) return json_({ ok:false, error:'Nama tidak ada dalam daftar SK' });
      var prevK = petaKonfirmasi_()[idK];
      if (prevK) return json_({ ok:false, sudah_konfirmasi:true,
        tanggal_konfirmasi:prevK.tanggal, waktu_konfirmasi:prevK.waktu,
        error:'Nama ini sudah melakukan konfirmasi kehadiran.' });
      var tglK = hariIni_(), jamK = jamSekarang_();
      sheetKonfirmasi_().appendRow([idK, tglK, jamK]);
      return json_({ ok:true, tanggal_konfirmasi:tglK, waktu_konfirmasi:jamK });
    }
    if (a === 'absenKomisi') {
      var statusAbsK = statusAbsensi_();
      if (!statusAbsK.terbuka)
        return json_({ ok:false, absensi_tutup:true, error:statusAbsK.pesan });
      var idKom = Number(body.peserta_id);
      var pesertaKom = daftarPeserta_().filter(function(p){ return p.id === idKom; })[0];
      if (!pesertaKom) return json_({ ok:false, error:'Nama tidak ada dalam daftar SK' });
      if (!pesertaKom.komisi)
        return json_({ ok:false, error:'Nama ini belum masuk komisi (kolom komisi pada data peserta masih kosong).' });
      var vsK = validasiStatusKehadiran_(body);
      if (vsK.error) return json_({ ok:false, status:'status_tidak_valid', error:vsK.error });
      var tglKom = hariIni_();
      var prevUtama = kehadiranTanggal_(tglKom)[idKom];
      if (prevUtama) return json_({ ok:false, sudah_hadir:true, status_kehadiran:prevUtama.status,
        pewakil:prevUtama.pewakil, waktu:prevUtama.waktu,
        error:'Sudah melakukan absensi utama hari ini (' + labelStatus_(prevUtama.status, prevUtama.pewakil) +
              ') pukul ' + prevUtama.waktu + ', tidak dapat absensi komisi lagi.' });
      var prevKom = petaKehadiranKomisi_(tglKom)[idKom];
      if (prevKom) return json_({ ok:false, sudah_hadir_komisi:true, status_kehadiran:prevKom.status,
        pewakil:prevKom.pewakil, waktu:prevKom.waktu, komisi:prevKom.komisi,
        error:'Sudah melakukan absensi ' + prevKom.komisi + ' hari ini (' +
              labelStatus_(prevKom.status, prevKom.pewakil) + ') pukul ' + prevKom.waktu });
      var jamKom = jamSekarang_();
      sheetKehadiranKomisi_().appendRow([idKom, pesertaKom.komisi, tglKom, jamKom, vsK.status, vsK.pewakil]);
      return json_({ ok:true, tanggal:tglKom, waktu:jamKom, komisi:pesertaKom.komisi,
                     status_kehadiran:vsK.status, pewakil:vsK.pewakil });
    }
    // ---- Aksi admin: wajib token ----
    if (!cekAdmin_(body.token)) return json_({ ok:false, error:'Token admin salah' });
    if (a === 'admin_login') return json_({ ok:true });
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
      var judulPg = String(body.judul||'').trim(), isiPg = String(body.isi||'').trim();
      if (!judulPg || !isiPg) return json_({ ok:false, error:'Judul dan isi pengumuman wajib diisi.' });
      // Anti-dobel bila frontend mengulang kiriman yang sama (mis. respons
      // pertama hilang di jaringan): judul+isi persis sama dianggap sudah masuk.
      var sudahAda = daftarPengumuman_().some(function(p){
        return String(p.judul).trim() === judulPg && String(p.isi).trim() === isiPg; });
      if (sudahAda) return json_({ ok:true, sudah_ada:true });
      cacheHapus_(); sheet_('Pengumuman').appendRow([Date.now(), judulPg, isiPg, hariIni_()]);
      return json_({ ok:true });
    }
    if (a === 'pengumuman_ubah') { cacheHapus_();
      var sp = sheet_('Pengumuman'), vp = sp.getDataRange().getValues();
      for (var m = 1; m < vp.length; m++) if (Number(vp[m][0]) === Number(body.id)) {
        sp.getRange(m+1,2).setValue(String(body.judul||''));
        sp.getRange(m+1,3).setValue(String(body.isi||''));
      }
      return json_({ ok:true });
    }
    if (a === 'pengumuman_hapus') { cacheHapus_(); return json_(hapusBaris_('Pengumuman', body.id)); }
    if (a === 'bahan_tambah') {
      var url = String(body.url||'');
      if (!/^https?:\/\//.test(url)) return json_({ ok:false, error:'URL bahan tidak valid' });
      cacheHapus_(); sheet_('Bahan').appendRow([Date.now(), String(body.nama_file||''), String(body.jenis||''), url, hariIni_()]);
      return json_({ ok:true });
    }
    if (a === 'bahan_hapus') { cacheHapus_(); return json_(hapusBaris_('Bahan', body.id)); }
    if (a === 'uploadBahan') { var ub = uploadBahan_(body); cacheHapus_(); return json_(ub); }
    if (a === 'absensi_simpan') return json_(simpanAbsensi_(body));
    if (a === 'sertifikat_simpan') return json_(simpanSertifikat_(body));
    if (a === 'sertifikat_buka_tutup') return json_(bukaTutupSertifikat_(body));
    if (a === 'uploadTemplateSertifikat') return json_(uploadTemplateSertifikat_(body));
    if (a === 'daftarKartu') return json_({ ok:true, kartu: daftarKartu_() });
    if (a === 'konfirmasi_batalkan') { // admin: hapus konfirmasi 1 peserta
      var shK = sheetKonfirmasi_(), vK = shK.getDataRange().getValues();
      for (var n = vK.length - 1; n >= 1; n--)
        if (Number(vK[n][0]) === Number(body.peserta_id)) shK.deleteRow(n + 1);
      return json_({ ok:true });
    }
    if (a === 'konfirmasi_reset') { // admin: hapus semua konfirmasi
      var shR = sheetKonfirmasi_();
      if (shR.getLastRow() > 1) shR.deleteRows(2, shR.getLastRow() - 1);
      return json_({ ok:true });
    }
    if (a === 'komisi_batalkan') { // admin: hapus absensi komisi 1 peserta hari ini
      var shKom = sheetKehadiranKomisi_(), vKom = shKom.getDataRange().getValues();
      for (var q = vKom.length - 1; q >= 1; q--) {
        var tKom = vKom[q][2] instanceof Date ? Utilities.formatDate(vKom[q][2], TZ, 'yyyy-MM-dd') : String(vKom[q][2]);
        if (Number(vKom[q][0]) === Number(body.peserta_id) && tKom === (body.tanggal || hariIni_())) shKom.deleteRow(q + 1);
      }
      return json_({ ok:true });
    }
    if (a === 'komisi_reset_hari') { // admin: hapus semua absensi komisi pada tanggal
      var shKom2 = sheetKehadiranKomisi_(), vKom2 = shKom2.getDataRange().getValues(), tglKom2 = body.tanggal || hariIni_();
      for (var q2 = vKom2.length - 1; q2 >= 1; q2--) {
        var tKom2 = vKom2[q2][2] instanceof Date ? Utilities.formatDate(vKom2[q2][2], TZ, 'yyyy-MM-dd') : String(vKom2[q2][2]);
        if (tKom2 === tglKom2) shKom2.deleteRow(q2 + 1);
      }
      return json_({ ok:true });
    }
    return json_({ ok:false, error:'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok:false, error:String(err) }); }
  finally { if (lockDidapat) { try { lock.releaseLock(); } catch (eRel) {} } }
}

// ---- Kartu Peserta (tanda bukti kehadiran) ----
// Setiap download kartu (peserta setelah absensi, atau admin download
// ulang) tercatat 1 baris per peserta di sheet KartuPeserta; download
// berikutnya menaikkan jumlah_download + memperbarui waktu_download.
// Data kartu selalu diambil dari server (Peserta + Kehadiran hari ini,
// atau baris KartuPeserta tersimpan untuk download ulang admin), bukan
// dari kiriman client, jadi nama yang belum absensi tidak bisa tercatat.
var HEADER_KARTU = ['peserta_id','nama','jabatan','unit','status','pewakil',
  'waktu_absensi','waktu_download','jumlah_download'];
function sheetKartu_() {
  var sh = sheet_('KartuPeserta');
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,HEADER_KARTU.length).setValues([HEADER_KARTU]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function barisKartu_(r) {
  return { peserta_id:Number(r[0]), nama:String(r[1]), jabatan:String(r[2]),
    unit:String(r[3]), status:normalisasiStatus_(r[4]) || 'Hadir',
    pewakil:String(r[5] || ''), waktu_absensi:jamDariSel_(r[6]),
    waktu_download:formatTanggalWIB_(r[7]), jumlah_download:Number(r[8]) || 0 };
}
function daftarKartu_() {
  return rows_(sheetKartu_()).map(barisKartu_).reverse(); // terbaru di atas
}
function catatKartu_(body) {
  var id = Number(body.peserta_id);
  var peserta = daftarPeserta_().filter(function(p){ return p.id === id; })[0];
  if (!peserta) return { ok:false, error:'Nama tidak ada dalam daftar SK' };
  var sh = sheetKartu_(), v = sh.getDataRange().getValues(), barisAda = -1;
  for (var i = 1; i < v.length; i++)
    if (Number(v[i][0]) === id) { barisAda = i; break; }
  var hadir = kehadiranTanggal_(hariIni_())[id];
  if (!hadir && barisAda < 0)
    return { ok:false, belum_absensi:true,
      error:'Nama ini belum absensi, kartu peserta belum dapat didownload.' };
  // Sumber data: kehadiran hari ini bila ada; bila tidak (admin download
  // ulang di hari lain), pakai data tersimpan agar kartu sama persis.
  var data = hadir
    ? { nama:peserta.nama, jabatan:peserta.jabatan, unit:peserta.unit,
        status:hadir.status, pewakil:hadir.pewakil, waktu_absensi:hadir.waktu }
    : { nama:String(v[barisAda][1]), jabatan:String(v[barisAda][2]),
        unit:String(v[barisAda][3]), status:normalisasiStatus_(v[barisAda][4]) || 'Hadir',
        pewakil:String(v[barisAda][5] || ''), waktu_absensi:jamDariSel_(v[barisAda][6]) };
  var sekarang = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  if (barisAda >= 0) {
    var jumlah = (Number(v[barisAda][8]) || 0) + 1;
    sh.getRange(barisAda + 1, 1, 1, HEADER_KARTU.length).setValues([[
      id, data.nama, data.jabatan, data.unit, data.status, data.pewakil,
      data.waktu_absensi, sekarang, jumlah ]]);
    return { ok:true, peserta_id:id, jumlah_download:jumlah, waktu_download:sekarang };
  }
  sh.appendRow([id, data.nama, data.jabatan, data.unit, data.status,
    data.pewakil, data.waktu_absensi, sekarang, 1]);
  return { ok:true, peserta_id:id, jumlah_download:1, waktu_download:sekarang };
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
  cacheHapus_(); sheet_('Bahan').appendRow([Date.now(), nama, jenis, url, hariIni_()]);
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
  var c = cacheAmbil_('pengaturanSertifikat');
  if (c) return c;
  var out = { template_url:'', judul_kegiatan:'', tanggal_kegiatan:'', mulai:'', selesai:'', aktif:false };
  rows_(sheet_('Sertifikat')).forEach(function(r){
    var k = String(r[0]);
    if (k in out) {
      if (k === 'aktif') out[k] = (String(r[1]) === 'true' || r[1] === true);
      else if (r[1] instanceof Date) // sheet bisa mengubah teks jadi Date
        out[k] = Utilities.formatDate(r[1], TZ, k === 'tanggal_kegiatan' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm");
      else out[k] = String(r[1] || '');
    }
  });
  out.tanggal_kegiatan_tampil = out.tanggal_kegiatan ? formatTanggalWIB_(out.tanggal_kegiatan) : '';
  cacheSimpan_('pengaturanSertifikat', out);
  return out;
}
function setPengaturanSertifikat_(obj) {
  cacheHapus_();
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
// Tombol Buka/Tutup generator oleh admin: hanya mengubah kunci aktif
// di sheet Sertifikat, pengaturan lain (template/jadwal) tidak disentuh.
// Peserta hanya dapat generate bila aktif=true DAN dalam kurun waktu.
function bukaTutupSertifikat_(body) {
  setPengaturanSertifikat_({ aktif: body.aktif ? 'true' : 'false' });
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
  var c = cacheAmbil_('pengaturanAbsensi');
  if (c) return c;
  var out = { absensi_buka:'', absensi_tutup:'', absensi_aktif:true };
  rows_(sheet_('Pengaturan')).forEach(function(r){
    var k = String(r[0]);
    if (k === 'absensi_buka' || k === 'absensi_tutup') out[k] = String(r[1] || '');
    if (k === 'absensi_aktif') out.absensi_aktif = (String(r[1]) === 'true' || r[1] === true);
  });
  cacheSimpan_('pengaturanAbsensi', out);
  return out;
}
function setPengaturanAbsensi_(obj) {
  cacheHapus_();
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
  return formatTanggalWIB_(d);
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
