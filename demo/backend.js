/* Backend E-IASMKP (Kode.gs + Rubrik.gs) dibungkus sebagai fungsi pabrik untuk demo */
window.__gasFactory=function(S){const {console,Logger,SpreadsheetApp,PropertiesService,CacheService,LockService,Session,DriveApp,DocumentApp,ContentService,ScriptApp,MailApp,UrlFetchApp,HtmlService,Utilities}=S;
/* Rubrik penilaian 0–4 per butir — diekstrak dari Kepdirjen 185.K/37.04/DJB/2019 (varian IUJP). Dihasilkan oleh tools/extract_rubrik.py */
const SEED_RUBRIK = {
"I.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan kebijakan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan awal kondisi Keselamatan Pertambangan, namun belum memenuhi secara menyeluruh ketiga syarat penyusunan tinjauan awal dan belum melibatkan seluruh departemen/bagian dari Pekerja atau serikat Pekerja dalam penyusunan kebijakan.|2=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan awal kondisi Keselamatan Pertambangan dan telah memenuhi 3 (tiga) syarat penyusunan tinjauan awal, namun belum melibatkan seluruh departemen/bagian dari Pekerja atau serikat Pekerja dalam penyusunan kebijakan; atau b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan awal kondisi Keselamatan Pertambangan yang telah melibatkan seluruh departemen/bagian dari Pekerja atau serikat Pekerja dalam penyusunan kebijakan, namun belum memenuhi 3 (tiga) syarat penyusunan tinjauan awal.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan awal kondisi Keselamatan Pertambangan dan telah memenuhi 3 (tiga) syarat penyusunan tinjauan awal, serta telah melibatkan seluruh departemen/bagian dari Pekerja atau serikat Pekerja dalam penyusunan kebijakan, namun belum dilakukan evaluasi terhadap penyusunan kebijakan tersebut.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan awal kondisi Keselamatan Pertambangan dan telah memenuhi 3 (tiga) syarat penyusunan tinjauan awal, serta telah melibatkan seluruh departemen/bagian dari Pekerja atau serikat Pekerja dalam penyusunan kebijakan, dan telah dilakukan evaluasiterhadap penyusunan kebijakan tersebut. b. lsi Kebijakan",
"I.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki isi kebijakan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki isi kebijakan, dan belum terdapat visi, misi, dan tujuan, atau belum terdapat komitmen dalam melaksanakan Keselamatan Pertambangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki isi kebijakan yang terdapat visi, misi, dan tujuan, serta komitmen dalam melaksanakan Keselamatan Pertambangan, namun tidak ada isi kebijakan Keselamatan Pertambangan yang telah diturunkan menjadi program kerja Keselamatan Pertambangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki isi kebijakan yang terdapat visi, misi, dan tujuan, serta komitmen dalam melaksanakan Keselamatan Pertambangan, namun belum semua 1s1 kebijakan Keselamatan Pertambangan telah diturunkan menjadi program kerja Keselamatan Pertambangan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki isi kebijakan yang terdapat visi, misi, dan tujuan, serta komitmen dalam melaksanakan Keselamatan Pertambangan, dan semua isi kebijakan Keselamatan Pertambangan telah diturunkan menjadi program kerja Keselamatan Pertambangan.",
"I.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan kebijakan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan kebijakan secara tertulis, namun belum disahkan oleh pimpinan tertinggi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan kebijakan secara tertulis, dan telah disahkan oleh pimpinan tertinggi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP,namun belumbersifat dinamis.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan kebijakan secara tertulis, telah disahkan oleh pimpinan tertinggi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, dan bersifat dinamis, yaitu menyesuaikan perubahan yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP.",
"I.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi kebijakan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi kebijakan namun belum menggunakan bahasa yang dapat dipahami oleh Pekerja; dan belum menggunakan beberapa media seperti papan pengumuman, brosur, verbal dalam apel (briefing}, dan/atau media lainnya.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi kebijakan dengan kondisi: a) telah menggunakan bahasa yang dapat dipahami oleh Pekerja; namun belum menggunakan beberapa media seperti papan pengumuman, brosur, verbal dalam apel (briefing), dan/atau media lainnya, atau b) telah menggunakan beberapa media seperti papan pengumuman, brosur, verbal dalam apel (briefing), dan/atau media lainnya, namun belum menggunakan bahasa yang dapat dipahami oleh Pekerja.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi kebijakan dan telah menggunakan bahasa yang dapat dipahami oleh Pekerja; dan telah menggunakan beberapa media seperti papan pengumuman, brosur, verbal dalam apel (briefing}, dan/atau media lainnya, namun belum melakukan evaluasi ketersampaian informasi kepada seluruh departemen/bagian dari Pekerja.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi kebijakan dan telah menggunakan bahasa yang dapat dipahami oleh Pekerja; dan telah menggunakan beberapa media seperti papan pengumuman, brosur, verbal dalam apel (briefing), dan/atau media lainnya, serta telah melakukan evaluasi ketersampaian informasi kepada seluruh departemen/bagian dari Pekerja.",
"I.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan kebijakan oleh manajemen secara berkala.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan kebijakan secara berkala dengan menyesuaikan kondisi perubahan yang terjadi di dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (internal), namun belum menyesuaikan dengan perubahan yang terjadi di luar pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (eksternal) seperti ketentuan peraturan perundang-undangan dan standar.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan kebijakan secara berkala dengan menyesuaikan kondisi perubahan yang terjadi di dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (internal), dan telah menyesuaikan dengan perubahan yang terjadi di luar pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (eksternal) seperti ketentuan peraturan perundang-undangan dan standar.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan kebijakan secara berkala dengan menyesuaikan kondisi perubahan yang terjadi di dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (internal) dan di luar pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (eksternal) seperti ketentuan peraturan perundang-undangan dan standar, serta ditindaklanjuti kebijakan baru. sebagian hasil tinjauan kebijakan sebagai masukan dalam penyusunan|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan kebijakan secara berkala dengan menyesuaikan kondisi perubahan yang terjadi di dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (internal) dan di luar Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (eksternal) seperti ketentuan peraturan perundang-undangan dan standar, serta ditindaklanjuti kebijakan baru. seluruh basil tinjauan kebijakan sebagai masukan dalam penyusunan",
"II.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penelaahan awal dalam perencanaan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penelaahan awal dalam perencanaan, namun belum menentukan tingkat pencapaian kinerja Keselamatan Pertambangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penelaahan awal dalam perencanaan, dan telah menentukan tingkat pencapaian kinerja Keselamatan Pertambangan, namun tidak sesuai dengan kondisi.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penelaahan awal dalam perencanaan, menentukan tingkat pencapaian kinerja Keselamatan Pertambangan yang telah sesuai dengan kondisi, namun belum sinkron dengan program Keselamatan Pertambangan yang ditetapkan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penelaahan awal dalam perencanaan, menentukan tingkat pencapa1an kinerja Keselamatan Pertambangan yang telah sesuai dengan kondisi, dan telah sinkron dengan program Keselamatan Pertambangan yang ditetapkan.",
"II.2.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi dan konsultasi risiko.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi dan konsultasi risiko, namun baru dengan sebagian pemangku kepentingan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi dan konsultasi risiko dengan seluruh pemangku kepentingan, namun hasil dari komunikasi dan konsultasi risiko tidak menjadi bahan pertimbangan dalam Manajemen Risiko.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi dan konsultasi risiko dengan seluruh pemangku kepentingan, namun baru sebagian dari hasil dari komunikasi dan konsultasi risiko menjadi bahan pertimbangan dalam Manajemen Risiko.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan komunikasi dan konsultasi risiko dengan seluruh pemangku kepentingan, serta seluruh hasil dari komunikasi dan konsultasi risiko menjadi bahan pertimbangan dalam Manajemen Risiko.",
"II.2.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan konteks risiko.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan konteks risiko, namun baru mencakup faktor internal atau faktor eksternal.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan konteks risiko yang telah mencakup sebagian faktor internal dan sebagian faktor eksternal (belum seluruhnya).|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan konteks risiko yang telah mencakup seluruh faktor internal dan faktor eksternal.",
"II.2.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi bahaya.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi bahaya, namun belum seluruh bahaya diidentifikasi.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi bahaya, dan telah seluruh bahaya diidentifikasi.",
"II.2.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penilaian dan pengendalian risiko.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penilaian risiko atau pengendalian risiko, namun belum seluruh bahaya yang teridentifikasi telah dinilai atau belum dikendalikan sesuai dengan hirarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penilaian dan pengendalian risiko yang sesuai dengan hirarki pengendalian, namun implementasi pengendaliannya belum memadai.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengendalian risiko yang sesuai dengan hirarki pengendalian, dan pengendaliannya telah memadai. implementasi",
"II.2.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan peninjauan risiko.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan peninjauan risiko, namun belum secara periodik atau apabila terjadi kecelakaan atau kejadian berbahaya, Penyakit Akibat Kerja, perubahan dalam peralatan, instalasi, dan/atau proses serta kegiatan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, dan ada proses serta kegiatan baru dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum dilakukan pemantauan dan peninjauan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan peninjauan risiko secara periodik atau apabila terjadi kecelakaan atau kejadian berbahaya, Penyakit Akibat Kerja, perubahan dalam peralatan, instalasi, dan/atau proses serta kegiatan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, dan ada proses serta kegiatan baru dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP sudah dilakukan pemantauan dan peninjauan, namun hasilnya belum memadai.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan peninjauan risiko secara periodik atau apabila terjadi kecelakaan atau kejadian berbahaya, Penyakit Akibat Kerja, perubahan dalam peralatan, instalasi, dan/atau proses serta kegiatan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, dan ada proses serta kegiatan baru dalam pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP sudah dilakukan pemantauan dan peninjauan, serta hasilnya telah memadai.",
"II.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan kepatuhan ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan pemantauan terhadap ketentuan peraturan perundang-undangan dan persyaratan lainnya, namun belum melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang-undangan dan persyaratan perizinan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan pemantauan terhadap ketentuan peraturan perundang-undangan dan persyaratan lainnya, namun berdasarkan hasil evaluasi masih terdapat beberapa peraturan perundang-undangan dan/atau persyaratan perizinan dipatuhi.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan pemantauan terhadap ketentuan peraturan perundang-undangan dan persyaratan lainnya, dan berdasarkan evaluasi telah mematuhi ketentuan peraturan perundang-undangan dan persyaratan perizinan.",
"II.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan tujuan,sasaran, dan program.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan tujuan, sasaran, dan program, namun belum selaras dengan kebijakan, belum terukur, dan belum disahkan oleh Komite Keselamatan Pertambangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan tujuan, sasaran, dan program dengan kondisi: a) telah disahkan oleh Komite Keselamatan Pertambangan; b) sebagian besar tujuan, sasaran, program, yang ditetapkan belum selaras dengan kebijakan dan belum terukur; dan c) penyusunan program belum mempertimbangkan seluruh ketentuan penyusunan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan tujuan, sasaran, dan programdengan kondisi: a) telah disahkan oleh Komite Keselamatan Pertambangan; b) seluruh besar tujuan, sasaran, program, yang ditetapkan telah selaras dengan kebijakan dan telah terukur; dan c) penyusunan program belum seluruhnya mempertimbangkan seluruh ketentuan penyusunan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penetapan tujuan, sasaran, dan program dengan kondisi: a) telah disahkan oleh Komite Keselamatan Pertambangan; b) seluruh besar tujuan, sasaran, program, yang ditetapkan telah selaras dengan kebijakan dan telah terukur; dan c) penyusunan programtelah seluruhnya mempertimbangkan seluruh ketentuan penyusunan.",
"II.5": "0=Tidak ada bukti yang menunjukkan pemegang IUJP telah memiliki rencana kerja anggaran dan biaya aspek Keselamatan Pertambangan yang sesuai dengan persetujuan dari pemegang IUP, IUPK, atau IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian.|1=Terdapat bukti yang menunjukkan pemegang IUJP telah memiliki rencana kerja dan anggaran biaya Keselamatan Pertambangan, namun penyusunannya belum mempertimbangkan skala prioritas sasaran dan program Keselamatan Pertambangan dan kebutuhan untuk perbaikan dan peningkatan Keselamatan Pertambangan yang berkelanjutan, dan pemenuhan terhadap peraturan perundang-undangan dan persyaratan lainnya yang terkait dan belum sesuai dengan persetujuan dari pemegang IUP, IUPK, atau IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian.|2=Terdapat bukti yang menunjukkan pemegang IUJP telah memiliki rencana kerja dan anggaran biaya Keselamatan Pertambangan yang penyusunannya telah mempertimbangkan skala prioritas sasaran dan program Keselamatan Pertambangan dan kebutuhan untuk perbaikan dan peningkatan Keselamatan Pertambangan yang berkelanjutan, dan pemenuhan terhadap peraturan perundang-undangan dan persyaratan lainnya yang terkait, namun belum sesuai dengan persetujuan dari pemegang IUP, IUPK, atau IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian.|3=Terdapat bukti yang menunjukkan pemegang IUJP telah memiliki rencana kerja anggaran dan biaya aspek Keselamatan Pertambangan yang sesuai dengan persetujuan dari pemegang IUP, IUPK, atau IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian.",
"III.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memilikistruktur organisasi yang menggambarkan posisi KTT atau PTL, PJO, Pengawas Operasional, Pengawas Teknis, dan Pengelola Keselamatan Pertambangan, serta Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan menggunakan metode tambang bawah tanah, dan/atau Kepala Kapal Keruk dalam hal kegiatan penambangan mengoperasikan Kapal Keruk, sesuai dengan ketentuan peraturan perundang\u0002undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memilikistruktur organisasi yang menggambarkan posisi KTT atau PTL, PJO, Pengawas Operasional, Pengawas Teknis, dan Pengelola Keselamatan Pertambangan, serta Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan menggunakan metode tambang bawah tanah, dan/atau Kepala Kapal Keruk dalam hal kegiatan penambangan mengoperasikan Kapal Keruk, sesuai dengan ketentuan peraturan perundang\u0002undangan, namun belum terintegrasi dalam struktur organisasi Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memilikistruktur organisasi yang menggambarkan posisi KTT atau PTL, PJO, Pengawas Operasional, Pengawas Teknis, dan Pengelola Keselamatan Pertambangan, serta Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan menggunakan metode tambang bawah tanah, dan/atau Kepala Kapal Keruk dalam hal kegiatan penambangan mengoperasikan Kapal Keruk, sesuai dengan ketentuan peraturan perundang\u0002undangan, yang terintegrasi dalam struktur organisasi Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP, namun penyusunan struktur organisasi pengelolaan Keselamatan Pertambangan belum memenuhi ketentuan yang dipersyaratkan, dan belum dikomunikasikan kepada Pekerja dan pihak-pihak terkait.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memilikistruktur organisasi yang menggambarkan posisi KTT atau PTL, PJO, Pengawas Operasional, Pengawas Teknis, dan Pengelola Keselamatan Pertambangan, serta Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan menggunakan metode tambang bawah tanah, dan/atau Kepala Kapal Keruk dalam hal kegiatan penambangan mengoperasikan Kapal Keruk, sesuai dengan ketentuan peraturan perundang\u0002undangan, yang terintegrasi dalam struktur organisasi Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP, dengan kondisi: a) penyusunan struktur organisasi pengelolaan Keselamatan Pertambangan telah memenuhi ketentuan yang dipersyaratkan namun belum dikomunikasikan kepada seluruh Pekerja dan pihak-pihak terkait; atau b) telah dikomunikasikan kepada seluruh Pekerja dan pihak-pihak terkait namun penyusunan struktur organisasi belum memenuhi ketentuan yang dipersyaratkan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memilikistruktur organisasi yang menggambarkan posisi KTT atau PTL, PJO, Pengawas Operasional, Pengawas Teknis, dan Pengelola Keselamatan Pertambangan, serta Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan menggunakan metode tambang bawah tanah, dan/atau Kepala Kapal Keruk dalam hal kegiatan penambangan mengoperasikan Kapal Keruk, sesuai dengan ketentuan peraturan perundang\u0002undangan, yang terintegrasi dalam struktur organisasi Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahandan/atau Pemurnian, IPR, dan IUJP, dan penyusunan struktur organisasi pengelolaan Keselamatan Pertambangan telah memenuhi ketentuan yang dipersyaratkan dan telah dikomunikasikan kepada Pekerja dan pihak-pihak terkait. b. Penunjukan KTT atau PTL, Kepala Tambang Bawah Tanah, dan/atau KepalaKapal Keruk/lsap",
"III.2.1": "0=Tidak ada bukti yang menunjukkan telah terdapat KTT atau PTL yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT.|1=Terdapat bukti yang menunjukkan telah terdapat KTT atau PTL yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT, namun sertifikat KTT atau PTL tersebut belum sesuai dengan sertifikat kompetensi yang ditentukan dalam ketentuan peraturan perundang-undangan.|2=Terdapat bukti yang menunjukkan telah terdapat KTT atau PTL yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT, dan sertifikat KTT atau PTL tersebut telah sesuai dengan kompetensi yang ditentukan dalam ketentuan peraturan perundang-undangan.",
"III.2.2": "0=Tidak ada bukti yang menunjukkan telah terdapat Kepala Tambang Bawah Tanah dalam hal kegiatan penambangan dilakukan dengan menggunakan sistem dan metode tambang bawah tanah yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT.|1=Terdapat bukti yang menunjukkan telah terdapat Kepala Tambang Bawah Tanah yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT, namun sertifikat Kepala Tambang Bawah Tanah tersebut belum sesuai kompetensi yang menunjukkan kemampuan teknis, kualifikasi, serta pengalaman.|2=Terdapat bukti yang menunjukkan telah terdapat Kepala Tambang Bawah Tanah yang mendapatkan pengesahan dari KaIT atau Kepala Dinas ESDM atas nama KaIT, dan sertifikat Kepala Tambang Bawah Tanah tersebut telah sesuai dengan kompetensi yang ditentukandalam ketentuan peraturan perundang\u0002undangan terbaru. (d) N /A = kriteria audit tidak dapat diaplikasikan dengan kondisi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR",
"III.2.3": "0=Tidak ada bukti yang menunjukkan telah terdapat Kepala Kapal Keruk/Isap dalam hal terdapat pengoperasian kapal keruk/isap.|1=Terdapat bukti yang menunjukkan telah terdapat Kepala Kapal Keruk/lsap yang mendapatkan surat penunjukan dari KTT, dengan kondisi: (1) belum seluruh kapal keruk/isap memiliki Kepala Kapal Keruk/lsap yang mendapatkan surat penunjukan dari KTT, dengan sertifikat kompetensi yang menunjukkan kemampuan teknis, kualifikasi, serta pengalaman; atau (2) masih terdapat kapal keruk/isap Isap yang belum memiliki Kepala Kapal Keruk/Isap.|2=Terdapat bukti yang menunjukkan bahwa seluruh Kepala Kapal Keruk/lsap yang mendapatkan surat penunjukan dari KTT, dan memiliki sertifikat kompetensi yang menunjukkan kemampuan teknis, kualifikasi, serta pengalaman. d) N/A = kriteria audit tidak dapat diaplikasikan dengan kondisi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemumian, atau IPR",
"III.3": "0=Tidak ada bukti yang menunjukkan pemegang IUJP telah memiliki PJO yang mendapat pengesahan dari KTT atau PTL.|1=Terdapat bukti yang menunjukkan pemegang IUJP telah memiliki PJO, namun belum mendapatkan pengesahan dari KTT atau PTL, atau belum memenuhi kualifikasi persyaratan administratif dan persyaratan teknis sesuai kriteria peraturan perundang-undangan|2=Terdapat bukti yang menunjukkan pemegang IUJP telah memiliki PJO yang mendapatkan pengesahan dari KTT atau PTL, dan PJO tersebut telah memenuhi kualifikasi persyaratan administratif dan persyaratan teknis sesuai kriteria peraturan perundang-undangan.",
"III.4": "0=Tidak ada bukti yang menunjukkan KTT atau PTL telah membentuk dan menetapkan Bagian Keselamatan dan Kesehatan Kerja Pertambangan, Bagian Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan, dan/atau Bagian Keselamatan Operasi Pengolahan dan/atau Pemurnian.|1=Terdapat bukti yang menunjukkan KTT atau PTL telah membentuk Bagian Keselamatan dan Kesehatan Kerja Pertambangan, Bagian Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan, dan/atau Bagian Keselamatan Operasi Pengolahan dan/atau Pemurnian, dengan kondisi: a) belum dibentuk berdasarkan pertimbangan jumlah Pekerja serta sifat atau luasnyapekerjaan; b) belum berada langsung di bawah KTT atau PTL dalam struktur organisasi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR atau berada langsung di bawah PJO dalam struktur organisasi pemegang IUJP; atau c) tugas dan tanggung jawab belum mencakup seluruh ruang lingkup pengelolaan Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan sesuai ketentuan peraturan perundang\u0002undangan.|2=Terdapat bukti yang menunjukkan KTT atau PTL telah membentuk Bagian Keselamatan dan Kesehatan Kerja Pertambangan, Bagian Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan, dan/atau Bagian Keselamatan Operasi Pengolahan dan/atau Pemurnian, dengan kondisi: a) telah dibentuk berdasarkan pertimbangan jumlah Pekerja serta sifat atau luasnya pekerjaan dan berada langsung di bawah KTT atau PTL dalam struktur organ1sas1 pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau berada langsung di bawah PJO dalam struktur organisasi pemegang IUJP; b) tugas dan tanggung jawab belum mencakup seluruh ruang lingkup pengelolaan Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan sesuai ketentuan peraturan perundang\u0002undangan; dan/atau c) tugas dan tanggung jawab Bagian Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan belum sepenuhnya dijalankan.|3=Terdapat bukti yang menunjukkan KTT atau PTL telah membentuk Bagian Keselamatan dan Kesehatan Kerja Pertambangan, Bagian Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan, dan/atau Bagian Keselamatan Operasi Pengolahan dan/atau Pemurnian, dengan kondisi: a) telah dibentuk berdasarkan pertimbangan jumlah Pekerja serta sifat atau luasnya pekerjaan, berada langsung di bawah KTT atau PTL dalam struktur organisasi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau berada langsung di bawah PJO dalam struktur organisasi pemegang IUJP, serta tugas dan tanggung jawab telah mencakup seluruh ruang lingkup pengelolaan Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan sesuai ketentuan peraturan perundang-undangan; dan b) tugas dan tanggung jawab Bagian Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan belum sepenuhnya dijalankan.|4=Terdapat bukti yang menunjukkan KTT atau PTL telah membentuk Bagian Keselamatan dan Kesehatan Kerja Pertambangan, Bagian Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan, dan/atau Bagian Keselamatan Operasi Pengolahan dan/atau Pemurnian berdasarkan pertimbangan jumlah Pekerja serta sifat atau luasnya pekerjaan, berada langsung di bawah KTT atau PTL dalam struktur organisasi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau berada langsung di bawah PJO dalam struktur organisasi pemegang IUJP, tugas dan tanggung jawab telah mencakup seluruh ruang lingkup pengelolaan Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan sesuai dengan ketentuan peraturan perundang-undangan, serta tugas dan tanggung jawab Bagian Keselamatan dan Kesehatan Kerja Pertambangan dan Keselamatan Operasi Pertambangan telah dijalankan sepenuhnya.",
"III.5": "0=Tidak ada bukti yang menunjukkan KTT atau PTL telah mengangkat pengawas operasional dan pengawas teknis dengan Surat Penunjukan Pengawas Operasional atau Surat Pengesahan Pengawas Teknis.|1=Terdapat bukti yang menunjukkan: a) KTT atau PTL telah mengangkat sebagian pengawas operasional di lapangan dengan Surat Penunjukan Pengawas Operasional; atau b) KTT atau PTL telah mengangkat sebagian pengawas teknis di lapangan dengan Surat Pengesahan Pengawas Teknis.|2=Terdapat bukti yang menunjukkan: a) KTT atau PTL telah mengangkat seluruh pengawas operasional di lapangan dengan Surat Penunjukan Pengawas Operasional, namun masih terdapat sebagian pengawas operasional yang belum memiliki Kartu Pengawas Operasional yang disahkan oleh KaIT atau Kadis atas namaKaIT; dan b) KTT atau PTL telah mengangkat seluruh pengawas teknis di lapangan dengan Surat Pengesahan Pengawas Teknis.|3=Terdapat bukti yang menunjukkan: a) KTT atau PTL telah mengangkat seluruh pengawas operasional dan pengawas teknis di lapangan dengan Surat Penunjukan Pengawas Operasional atau Surat Pengesahan Pengawas Teknis dan seluruh pengawas operasional telah memiliki Kartu Pengawas Operasional yang disahkan oleh KaIT; dan b) pengawas operasional dan pengawasteknis sebagaimana dimaksud huruf a) belum menjalankan seluruh tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.|4=Terdapat bukti yang menunjukkan: a) KTT atau PTL telah mengangkat seluruh pengawas operasional dan pengawas teknis di lapangan dengan Surat Penunjukan Pengawas Operasional atau Surat Pengesahan Pengawas Teknis dan seluruh pengawas operasional telah memiliki Kartu Pengawas Operasional yang disahkan oleh KaIT; dan b) pengawas operasional dan pengawas teknis sebagaimana dimaksud huruf a) sudah menjalankan seluruh tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.",
"III.6": "0=Tidak ada bukti yang menunjukkan KTT atau PTL telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten, yang telah memilikisertifikasi sesuai standar kompetensi kerja yang berlaku yang ditetapkan oleh Pemerintah.|1=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten dengan kondisi: a) KTT atau PTL belum membuat Daftar Tenaga Teknis Pertambangan yang Berkompeten; b) sebagian Tenaga Teknis Pertambangan yang Berkompeten belum memiliki Surat Penunjukan dari KTT atau PTL; atau c) sebagian Tenaga Teknis Pertambangan yang Berkompeten tersebut belum memilikisertifikasi sesuai standar kompetensi kerja yang berlaku yang ditetapkan oleh pemerintah atau oleh KTT atau PTL bagi yang standar kompetensi kerjanya belum ditetapkan oleh Pemerintah.|2=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten dengan kondisi: a) KTT atau PTL sudah membuat Daftar Tenaga Teknis Pertambangan yang Berkompeten dan seluruh Tenaga Teknis Pertambangan yang Berkompeten telah memiliki Surat Penunjukan dari KTT atau PTL; dan b) sebagian Tenaga Teknis Pertambangan yang Berkompeten tersebut belum memiliki sertifikasi sesuai standar kompetensi kerja yang berlaku yang ditetapkan oleh pemerintah atau oleh KTT atau PTL bagi yang standar kompetensi kerjanya belum ditetapkan oleh Pemerintah.|3=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten dengan kondisi: a) KTT atau PTL sudah membuat Daftar Tenaga Teknis Pertambangan yang Berkompeten dan seluruh Tenaga Teknis Pertambangan yang Berkompeten telah memiliki Surat Penunjukan dari KTT atau PTL, serta memiliki sertifikasi sesuai standar kompetensi kerja yang berlaku yang ditetapkan oleh pemerintah atau oleh KTT atau PTL bagi yang standar kompetensi kerjanya belum ditetapkan oleh Pemerintah; dan b) belum seluruh Tenaga Teknis Pertambangan menjalankan tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.|4=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten dengan kondisi KTT atau PTL sudah membuat Daftar Tenaga Teknis Pertambangan yang Berkompeten dan seluruh Tenaga Teknis Pertambangan yang Berkompeten telah memiliki Surat Penunjukan dari KTT atau PTL, memiliki sertifikasi sesuai standar kompetensi kerja yang berlaku yang ditetapkan oleh pemerintah atau oleh KTT atau PTL bagi yang standarkompetensi kerjanya belum ditetapkan oleh Pemerintah, dan seluruh Tenaga Teknis Pertambangan yang Berkompeten sudah menjalankan tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.",
"III.7": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membentuk dan menetapkan Komite Keselamatan Pertambangan yang disahkan oleh KTT, PTL, atau PJO sesuai kewenangannya.|1=Terdapat bukti yang menunjukkan KTT, PTL, atau PJO telah membentuk dan menetapkan Komite Keselamatan Pertambangan, dengan kondisi: a) belum disahkan oleh KTT, PTL, atau PJO sesua.I kewenangannya; b) keanggotaannya belum terdapat seluruhnya perwakilan dari Bagian Keselamatan dan Kesehatan Kerja Pertambangan/Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan/Pengolahan dan/atau Pemurnian, bagian operasional Pertambangan, dan juga wakil dari Pekerja; dan c) belum seluruh anggota mendapatkan pendidikan dan pelatihan yang disyaratkan sesuai dengan kebutuhan.|2=Terdapat bukti yang menunjukkan KTT, PTL, atau PJO telah membentuk dan menetapkan Komite Keselamatan Pertambangan, dengan kondisi: a) telah disahkan oleh KTT, PTL, atau PJO sesuai kewenangannya; b) keanggotaannya belum terdapat seluruhnya perwakilan dari Bagian Keselamatan dan Kesehatan Kerja Pertambangan / Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan / Pengolahan dan/atau Pemurnian, bagian operasional Pertambangan, dan juga wakil dari Pekerja; dan c) belum seluruh anggota mendapatkan pendidikan dan pelatihan yang disyaratkan sesuai dengan kebutuhan.|3=Terdapat bukti yang menunjukkan KTT atau PTL telah membentuk dan menetapkan Komite Keselamatan Pertambangan, dengan kondisi: a) telah disahkan oleh KTT, PTL, atau PJO sesuai kewenangannya; b) keanggotaannya telah terdapat seluruhnya perwakilan dari Bagian Keselamatan dan Kesehatan Kerja Pertambangan/Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan/Pengolahan dan/atau Pemurnian, bagian operasional Pertambangan, dan juga wakil dari Pekerja; c) belum seluruh anggota mendapatkan pendidikan dan pelatihan yang disyaratkan sesuai dengan kebutuhan; dan d) belum sepenuhnya menjalankan tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.|4=Terdapat bukti yang menunjukkan KTT, PTL, atau PJO telah membentuk dan menetapkan Komite Keselamatan Pertambangan, dengan kondisi: a) telah disahkan oleh KTT, PTL, atau PJO sesuai kewenangannya; b) keanggotaannya telah terdapat seluruhnya perwakilan dari Bagian Keselamatan dan Kesehatan Kerja Pertambangan/Keselamatan dan Kesehatan Kerja Pengolahan dan/atau Pemurnian, Bagian Keselamatan Operasi Pertambangan/Pengolahan dan/atau Pemurnian, bagian operasional Pertambangan, dan juga wakil dari Pekerja; c) seluruh anggota mendapatkan pendidikan dan pelatihan yang disyaratkan sesuai dengan kebutuhan; dan d) telah sepenuhnya menjalankan tugas dan tanggung jawab sesuai ketentuan peraturan perundang-undangan.",
"III.8": "0=Tidak ada bukti yang menunjukkan KTT atau PTL telah menunjuk tim tanggap darurat yang dilaporkan kepada KaIT atau KepalaDinas atas nama KaIT.|1=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk tim tanggap darurat, dengan kondisi: a) belum dilaporkan kepada KaIT atau Kepala Dinas atas nama KaIT; b) belum memadai, belum mencakup seluruh area kerja, c) dan/atau belum selalu siaga setiap saat; belum memiliki keterampilan dan kompetensi yang diperlukan untuk memberikan layanan terhadap keadaan darurat; dan d) belum mendapat pendidikan dan pelatihan untuk menjaga dan meningkatkan keterampilan yang diperlukan.|2=Terdapat bukti yang menunjukkan KTT atau PTL tel ah menunjuk tim tanggap darurat, dengan kondisi: a) telah dilaporkan kepada KaIT atau Kepala Dinas atas nama KaIT; b) belum memadai, belum mencakup seluruh area kerja, dan/atau belum selalu siaga setiap saat; c) belum memiliki keterampilan dan kompetensi yang diperlukan untuk memberikan layanan terhadap keadaan darurat; dan d) belum mendapat pendidikan dan pelatihan untuk menjaga dan meningkatkan keterampilan yang diperlukan.|3=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk tim tanggap darurat, dengan kondisi: a) telah dilaporkan kepada KaIT atau Kepala Dinas atas nama KaIT; b) telah memadai,mencakup seluruh area kerja, dan selalu siaga setiap saat; c) telah memiliki keterampilan dan kompetensi yang diperlukan untuk memberikan layanan terhadap keadaan darurat; dan d) belum mendapat pendidikan dan pelatihan untuk menjaga dan meningkatkan keterampilan yang diperlukan.|4=Terdapat bukti yang menunjukkan KTT atau PTL telah menunjuk tim tanggap darurat, dengan kondisi: a) telah dilaporkan kepada KaIT atau Kepala Dinas atas nama KaIT; b) telah memadai,mencakup seluruh area kerja, dan selalu siaga setiap saat; c) telah memiliki keterampilan dan diperlukan untuk memberikan keadaan darurat; dan kompetensi yang layanan terhadap d) telah mendapat pendidikan dan pelatihan untuk menjaga dan meningkatkan keterampilan yang diperlukan.",
"III.9": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengatur sistem seleksi dan penempatan personel dalam aturan tertulis, memasukan persyaratan aspek Keselamatan Pertambangan di dalamnya, dan setiap personel memiliki tugas dan tanggung jawab yang jelas dan di dalamnya mencakup aspek Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengatur sistem seleksi dan penempatan personel dalam aturan tertulis, dengan kondisi: a) belum mempertimbangkan hasil identifikasi kompetensi kerja; b) belum memasukan persyaratan aspek Keselamatan Pertambangan di dalamnya; dan c) setiap personel belum memiliki tugas dan tanggung jawab yang jelas dan di dalamnya mencakup aspek Keselamatan Pertambangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengatur sistem seleksi dan penempatan personel dalam aturan tertulis, dengan kondisi: a) belum mempertimbangkan hasil identifikasi kompetensi kerja; b) belum memasukan persyaratan aspek Keselamatan Pertambangan di dalamnya; dan c) setiap personel telah memiliki tugas dan tanggung jawab yang jelas dan di dalamnya mencakup aspek Keselamatan Pertambangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengatur sistem seleksi dan penempatan personel dalam aturan tertulis, dengan kondisi: a) mempertimbangkan hasil identifikasi kompetensi kerja; b) memasukan persyaratan aspek Keselamatan Pertambangan di dalamnya; c) setiap personel telah memiliki tugas dan tanggung jawab yang jelas dan di dalamnya mencakup aspek Keselamatan Pertambangan; dan d) belum setiap personel memahami dan menjalankan tugas dan tanggung jawabnya yang mencakup aspek Keselamatan Pertambangan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengatur sistem seleksi dan penempatan personel secara tertulis, dengan kondisi: a) mempertimbangkan hasil identifikasi kompetensi kerja; b) memasukan persyaratan aspek Keselamatan Pertambangan di dalamnya; c) setiap personel telah memiliki tugas dan tanggung jawab yang jelas dan di dalamnya mencakup aspek Keselamatan Pertambangan; dan d) setiap personel memahami dan menjalankan tugas dan tanggung jawabnya yang mencakup aspek Keselamatan Pertambangan.",
"III.10.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyelenggarakan dan melaksanakan pendidikan dan pelatihan kepada setiap Pekerja, pengawas operasional, dan pengawasteknik.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyelenggarakan dan melaksanakan pendidikan dan pelatihan kepada setiap Pekerja, pengawas operasional, dan pengawasteknik, dengan kondisi: (1) pengumpulan data dan informasi yang mencakup identifikasi pekerjaan dan identifikasi Pekerja belum dilakukan atau belumdilakukan secara memadai; (2) penyusunan analisis kebutuhan pendidikan dan pelatihan ( training need analysis) belum dilakukan atau belum dilakukan secara memadai; (3) program pendidikan dan pelatihan belum direncanakan berdasarkan analisis kebutuhan pendidikan dan pelatihan ( training need analysis); (4) pelaksanaan monitoring dan evaluasi program pendidikan dan pelatihan belum dilakukan atau belum dilakukan secara memadai; dan (5) hasil monitoring dan evaluasi program pendidikan dan pelatihan belum ditindaklanjuti untuk menjamin perbaikan berkelanjutan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyelenggarakan dan melaksanakan pendidikan dan pelatihan kepada setiap Pekerja, pengawas operasional, dan pengawasteknik, dengan kondisi: (1) pengumpulan data dan informasi yang mencakup identifikasi pekerjaan dan identifikasi Pekerja telah dilakukan secara memadai; (2) penyusunan analisis kebutuhan pendidikan dan pelatihan (training need analysis) telah dilakukan secara memadai; (3) program pendidikan dan pelatihan telah direncanakan berdasarkan analisis kebutuhan pendidikan dan pelatihan ( training need anal ysis); (4) pelaksanaan monitoring dan evaluasi program pendidikan dan pelatihan telah dilakukan secara memadai; dan (5) hasil monitoring dan evaluasi program pendidikan dan pelatihan belum ditindaklanjuti untuk menjamin perbaikan berkelanjutan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyelenggarakan dan melaksanakan pendidikan dan pelatihan kepada setiap Pekerja, pengawas operasional, dan pengawasteknik, dengan kondisi: (1) pengumpulan data dan informasi yang mencakup identifikasi pekerjaan dan identifikasi Pekerja telah dilakukan secara memadai; (2) penyusunan analisis kebutuhan pendidikan dan pelatihan ( training need anal ysis) telah dilakukan secara memadai; (3) program pendidikan dan pelatihan telah direncanakan berdasarkan analisis kebutuhan pendidikan dan pelatihan (training need anal ysis); (4) pelaksanaan monitoring dan evaluasi program pendidikan dan pelatihan telah dilakukan secara memadai; (5) hasil monitoring dan evaluasi program pendidikan dan pelatihan telah ditindaklanjuti untuk menjamin perbaikan berkelanjutan; dan (6) program pendidikan dan pelatihan belum mencapai tingkat ketercapaian target, dan sasaran yang diharapkan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyelenggarakan dan melaksanakan pendidikan dan pelatihan kepada setiap Pekerja, pengawas operasional, dan pengawasteknik, dengan kondisi: (1) pengumpulan data dan informasi yang mencakup identifikasi pekerjaan dan identifikasi Pekerja telah dilakukan secara memadai; (2) penyusunan analisis kebutuhan pendidikan dan pelatihan ( training need anal ysis) telah dilakukan secara memadai; (3) program pendidikan dan pelatihan telah direncanakan berdasarkan analisis kebutuhan pendidikan dan pelatihan (training need analysis); (4) pelaksanaan monitoring dan evaluasi program pendidikan dan pelatihan telah dilakukan secara memadai; (5) hasil monitoring dan evaluasi program pendidikan dan pelatihan telah ditindaklanjuti untuk menjamin perbaikan berkelanjutan.; dan (6) program pendidikan dan pelatihan telah mencapai tingkat ketercapaian target, dan sasaran yang diharapkan.",
"III.10.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengidentifikasi dan mengembangkan standar kompetensi kerja Keselamatan Pertambangan sesuai kebutuhan, menggunakan hasil identifikasi kompetensi kerja digunakan sebagai dasar pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja, dan memastikan pengawas operasional memiliki kompetensi.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengidentifikasi standar kompetensi kerja Keselamatan Pertambangan, dengan kondisi: (1) belum seluruh Pekerja, pengawas operasional, dan pengawas teknik memiliki kompetensi yang sesuai dengan ketentuan peraturan perundangan, standar nasional, standar internasional, dan/atau standar kompetensi kerja Keselamatan Pertambangan yang dikembangkan oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP; (2) hasil identifikasi kompetensi kerja belum digunakan sebagai dasar penentuan program pendidikan dan pelatihan, dan pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja; (3) hasil identifikasi kompetensi kerja belum digunakan sebagai dasar pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja; dan (4) standar kompetensi kerja Keselamatan Pertambangan kebutuhan. belum dikembangkan sesuai|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengidentifikasi standar kompetensi kerja Keselamatan Pertambangan, dengan kondisi: (1) sebagian Pekerja, pengawas operasional, dan pengawas teknik memiliki kompetensi yang sesuai dengan ketentuan peraturan perundangan, standar nasional, standar internasional, dan/atau standar kompetensi kerja Keselamatan Pertarnbangan yang dikembangkan oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP; (2) hasil identifikasi kompetensi kerja te1ah digunakan sebagai dasar penentuan program pendidikan dan pelatihan; (3) hasil identifikasi kompetensi kerja belum digunakan sebagai dasar pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja; dan (4) standar kompetensi kerja Keselamatan Pertambangan belum dikembangkan sesuai kebutuhan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengidentifikasi standar kompetensi kerja Keselamatan Pertambangan, dengan kondisi: (1) seluruh Pekerja, pengawas operasional, dan pengawas teknik memiliki kompetensi yang sesuai dengan ketentuan peraturan perundangan, standar nasional, standar internasional, dan/atau standar kompetensi kerja Keselamatan Pertarnbangan yang dikembangkan oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP; (2) hasil identifikasi kompetensi kerja telah digunakan sebagai dasar penentuan program pendidikan dan pelatihan; (3) hasil identifikasi kompetensi kerja telah digunakan sebagai dasar pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja; dan (4) standar kompetensi kerja Keselamatan Pertambangan belum dikembangkan sesuai kebutuhan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengidentifikasi standar kompetensi kerja Keselamatan Pertambangan, dengan kondisi: (1) seluruh Pekerja, pengawas operasional, dan pengawas teknik memiliki kompetensi yang sesuai dengan ketentuan peraturan perundangan, standar nasional, standar internasional, dan/atau standar kompetensi kerja Keselamatan Pertambangan yang dikembangkan oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP memiliki kompetensi yang dipersyaratkan; (2) hasil identifikasi kompetensi kerja telah digunakan sebagai dasar penentuan program pendidikan dan pelatihan; (3) hasil identifikasi kompetensi kerja telah digunakan sebagai dasar pertimbangan dalam penerimaan, seleksi, promosi, dan penilaian kinerja; dan (4) standar kompetensi kerja Keselamatan Pertambangan telah dikembangkan sesuai kebutuhan.",
"III.11": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan menerapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak-pihak terkait.|1=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, dan menetapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menerapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; c) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan evaluasi penyampaian informasi kepada pihak-pihak terkait tersebut; d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan mekanisme untuk mengkomunikasikan apabila ada informasi kecelakaan tambang, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, Penyakit Akibat Kerja, kondisi darurat lainnya yang terjadi, dan hal-hal yang memiliki dampak terhadap keselamatan Pertambangan, baik di dalam Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP; dan e) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menerapkan mekanisme untuk mengkomunikasikan apabila ada informasi kecelakaan tambang, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, Penyakit Akibat Kerja, kondisi darurat lainnya yang terjadi, dan hal-hal yang memiliki dampak terhadap keselamatan Pertambangan, baik di dalam Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP.|2=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, dan menetapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menerapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; c) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan mekanisme untuk mengkomunikasikan apabila ada informasi kecelakaan tambang, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, Penyakit Akibat Kerja, kondisi darurat lainnya yang terjadi, dan hal-hal yang memiliki dampak terhadap keselamatan Pertambangan, baik di dalam Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP dan d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan evaluasi penyampaian informasi kepada pihak-pihak terkait tersebut.|3=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, dan menetapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menerapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; c) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menerapkan mekanisme untuk mengkomunikasikan apabila ada informasi kecelakaan tambang, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, Penyakit Akibat Kerja, kondisi darurat lainnya yang terjadi, dan hal-hal yang memiliki dampak terhadap keselamatan Pertambangan, baik di dalam Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP; d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi penyampaian informasi kepada pihak-pihak terkait tersebut; dan e) informasi yang disampaikan belum ditindaklanjuti oleh pihak-pihak terkait yang dapat dikontrol oleh KTT atau PTL.|4=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, dan menetapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menerapkan mekanisme untuk mengkomunikasikan hal-hal yang memiliki dampak terhadap Keselamatan Pertambangan kepada pihak\u0002pihak terkait; c) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan mekanisme untuk mengkomunikasikan apabila ada informasi kecelakaan tambang, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, Penyakit Akibat Kerja, kondisi darurat lainnya yang terjadi, dan hal-hal yang memiliki dampak terhadap keselamatan Pertambangan, baik di dalam Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP; d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi penyampaian informasi kepada pihak-pihak terkait tersebut; dan e) informasi yang disampaikan telah ditindaklanjuti oleh pihak-pihak terkait yang dapat dikontrol oleh KTT atau PTL.",
"III.12.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku tambang.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku tambang yang tersedia di Kantor KTT atau PTL, dengan kondisi: (1) buku tambang belum dapat dibaca dan dipelajari oleh Pekerja; (2) KTT atau PTL belum melaksanakan larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang; atau (3) KTT atau PTL belum mencatat hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku tambang yang tersedia di Kantor KTT atau PTL, dengan kondisi: (1) buku tambang dapat dibaca dan dipelajari oleh Pekerja; (2) KTT atau PTL telah melaksanakan larangan, perintah, dan petunjuk Tambang dalam buku tambang; atau sebagian Inspektur (3) KTT atau PTL telah mencatat sebagian hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku tambang yang tersedia di Kantor KTT atau PTL, dengan kondisi: (1) buku tambang dapat dibaca dan dipelajari oleh Pekerja; (2) KTT atau PTL belum memastikan bahwa Pekerja memahami isi dari buku tambang; (3) KTT atau PTL telah melaksanakan larangan, perintah, dan petunjuk Tambang dalam buku tambang; atau seluruh Inspektur (4) KTT atau PTL telah mencatat seluruh hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku tambang yang tersedia di Kantor KTT atau PTL, dengan kondisi: (1) buku tambang dapat dibaca dan dipelajari oleh Pekerja; (2) KTT atau PTL belum memastikan bahwa Pekerja memahami isi dari buku tambang; (3) KTT atau PTL telah melaksanakan seluruh larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang; atau (4) KTT atau PTL telah mencatat seluruh hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.",
"III.12.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku daftar kecelakaan tambang.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku daftar kecelakaan tambang, namun KTT atau PTL belum mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati (jika ada) dalam buku daftar kecelakaan tambang.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku daftar kecelakaan tambang, namun KTT atau PTL belum seluruhnya mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah memiliki buku daftar kecelakaan tambang, dan KTT atau PTL telah mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.",
"III.12.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah melakukan pelaporan aspek Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah melakukan pelaporan aspek Keselamatan Pertambangan, dengan kondisi: 1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP belum menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT; 2) pelaporan belum sesuai format yang ditetapkan ketentuan peraturan perundang-undangan; dan 3) penyampaian laporan tidak memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang-undangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah melakukan pelaporan aspek Keselamatan Pertambangan, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT; (2) pelaporan telah sesuai format yang ditetapkan ketentuan peraturan perundang-undangan;dan (3) penyampaian laporan belum memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang-undangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus telah melakukan pelaporan aspek Keselamatan Pertambangan, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyampaikan seluruh laporan tertulis aspek KeselamatanPertambangan kepada KaIT; (2) pelaporan telah sesuai format yang ditetapkan ketentuan peraturan perundang-undangan; dan (3) penyampaian laporan belum memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang-undangan.",
"III.12.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja secara khusus oleh KTT atau PTL sesuai format khusus yang ditentukan oleh KaIT|1=Terdapat bukti yangmenunjukkan: (1) KTT atau PTL telah mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja secara khusus; dan (2) dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja belum menggunakan format khusus yang ditentukan oleh KaIT.|2=Terdapat bukti yang menunjukkan: (1) KTT atau PI'L telah mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja secara khusus;dan (2) dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja telah menggunakan format khusus yang ditentukan oleh KaIT.|3=Terdapat bukti yang menunjukkan: (1) KTT atau PI'L telah mendokumentasikan seluruh Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja secara khusus; dan (2) dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja telah menggunakan format khusus yang ditentukan oleh KaIT.",
"III.12.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan, memantau, dan/atau melaporkan dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang-undangan serta persyaratan lainnya.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan sebagian dokumen kelayakan sarana, prasarana, dan instalasi Pertambangan; sertifikat dan laporan kompetensi tenaga kerja; lisensi antara lain Kartu Izin Meledakkan, Kartu Pekerja Peledakan, Kartu Pengawas Operasional, dan/atau surat 12m mengoperasikan unit yang dikeluarkan oleh KTT, PTL, atau orang yang ditunjuk oleh KTT atau PTL; pengesahan KTT, PTL, wakil KTT, wakil PTL, dan/atau Kepala Tambang Bawah Tanah; dan izin kerja khusus antara lain Izin Kerja Ruang Terbatas, Izin Kerja di Ketinggian, Izin Kerja Panas, Izin Kerja Terpapar Radioaktif; dan (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan pemantauan dan pelaporan pemenuhan kompetensi sesuai ketentuan peraturan perundang-undangan serta persyaratan lainnya.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan seluruh dokumen kelayakan sarana, prasarana, dan instalasi Pertambangan; sertifikat dan laporan kompetensi tenaga kerja; lisensi antara lain Kartu Meledakkan, Kartu Pekerja Peledakan, Izin Kartu Pengawas Operasional, dan/atau surat izin mengoperasikan unit yang dikeluarkan oleh KTT, PTL, atau orang yang ditunjuk oleh KTT atau PTL; pengesahan KTT, PTL, wakil KTT, wakil PTL, dan/atau Kepala Tambang Bawah Tanah; dan izin kerja khusus antara lain Izin Kerja Ruang Terbatas, Izin Kerja di Ketinggian, Izin Kerja Panas, Izin Kerja Terpapar Radioaktif; dan (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan pemantauan dan pelaporan pemenuhan kompetensi sesuai ketentuan peraturan perundang-undangan serta persyaratan lainnya.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan seluruh dokumen kelayakan sarana, prasarana, dan instalasi Pertambangan; sertifikat dan laporan kompetensi tenaga kerja; lisensi antara lain Kartu Izin Meledakkan, Kartu Pekerja Peledakan, Kartu Pengawas Operasional, dan/atau surat izin mengoperasikan unit yang dikeluarkan oleh KTT, PTL, atau orang yang ditunjuk oleh KTT atau PTL; pengesahan KTT, PTL, wakil KIT, wakil PTL, dan/atau Kepala Tambang Bawah Tanah; dan izin kerja khusus antara lain Izin Kerja Ruang Terbatas, Izin Kerja di Ketinggian, Izin Kerja Panas, Izin Kerja Terpapar Radioaktif; dan (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan pelaporan pemenuhan kompetensi sesuai ketentuan peraturan perundang-undangan serta persyaratan lainnya.",
"III.13": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan, penerapan, dan pendokumentasian partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan mekanisme partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, namun belum menerapkan dan mendokumentasikan partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan, penerapan, dan pendokumentasian partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, namun belum melibatkan seluruh departemen/bagian dari Pekerja maupun pihak lain yang terkait di dalam penerapan dan pengembangan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan, penerapan, dan pendokumentasian partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan telah melibatkan seluruh departemen/bagian dari Pekerja maupun pihak lain yang terkait di dalam penerapan dan pengembangan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyusunan, penerapan, dan pendokumentasian partisipasi, konsultasi, motivasi, dan kesadaran penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan telah melibatkan seluruh departemen/bagian dari Pekerja maupun pihak lain yang terkait di dalam penerapan dan pengembangan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian. Proses dari partisipasi, konsultasi, motivasi, dan kesadaran dengan seluruh Pekerja dan pihak lain yang terkait menjadi masukan dalam peningkatan penerapan Keselamatan Pertambangan.",
"IV.1.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, menerapkan, mendokumentasikan, dan mengevaluasi prosedur operasi/kerjadengan mempertimbangkan hasil pemetaan behavior based safety.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur operasi/kerja yang terdokumentasikan, dengan kondisi: (1) prosedur telah disahkan oleh KTT atau PTL untuk Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR, atau PJO untuk Pemegang IUJP dan diberi nomor, (2) prosedur belum untuk setiap pekerjaan, (3) penyusunan prosedur belum mempertimbangkan hasil pemetaan behavior based safety, (4) prosedur belum dikomunikasikan kepada pihak\u0002pihak terkait, (5) prosedur belum dievaluasi dan ditinjau ulang secara berkala dan apabila terjadi kecelakaan, perubahan peralatan, perubahan proses, dan/atau perubahan bahan, (6) belum secara konsisten diterapkan oleh seluruh Pekerja dalam melaksanakan pekerjaannya.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur operasif kerja yang terdokumentasikan, dengan kondisi: (1) prosedur telah disahkan oleh KTT atau PTL untuk Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR, atau PJO untuk Pemegang IUJP dan diberi nomor, (2) prosedurtelah terdapat untuk setiap pekerjaan, (3) penyusunan prosedur telah mempertimbangkan hasil pemetaan behavior based safety, (4) prosedur telah dikomunikasikan kepada pihak\u0002pihak terkait, (5) prosedur belum dievaluasi dan ditinjau ulang secara berkala dan apabila terjadi kecelakaan, perubahan peralatan, perubahan proses, dan/atau perubahan bahan, (6) belum secara konsisten diterapkan oleh seluruh Pekerja dalam melaksanakan pekerjaannya.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur operasif kerja yang terdokumentasikan, dengan kondisi: (1) prosedur telah disahkan oleh KTT atau PTL untuk Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR, atau PJO untuk Pemegang IUJP dan diberi nomor, (2) prosedurtelah terdapat untuk setiap pekerjaan, (3) penyusunan prosedur telah mempertimbangkan hasil pemetaan behavior based safety, (4) prosedur telah dikomunikasikan kepada pihak\u0002pihak terkait, (5) prosedur telah dievaluasi dan ditinjau ulang secara berkala dan apabila terjadi kecelakaan, perubahan peralatan, perubahan proses, dan/atau perubahan bahan, (6) belum secara konsisten diterapkan oleh seluruh Pekerja dalam melaksanakan pekerjaannya.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur operasif kerja yang terdokumentasikan, dengan kondisi: (1) prosedur telah disahkan oleh KTT atau PTL untuk Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR, atau PJO untuk Pemegang IUJP dan diberi nomor, (2) prosedurtelah terdapat untuk setiap pekerjaan, (3) penyusunan prosedur telah mempertimbangkan hasil pemetaan behavior based safety, (4) prosedur telah dikomunikasikan kepada pihak\u0002pihak terkait, (5) prosedur telah dievaluasi dan ditinjau ulang secara berkala dan apabila terjadi kecelakaan, perubahan peralatan, perubahan proses, dan/atau perubahan bahan, (6) telah secara konsisten diterapkan oleh seluruh Pekerja dalam melaksanakan pekerjaannya.",
"IV.1.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, menerapkan, mendokumentasikan, dan mengevaluasi izin kerja khusus dengan mempertimbangkan hasil pemetaan behavior based safety.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan izin kerja khusus yang terdokumentasikan, dengan kondisi: (1) penyusunan izin kerja khusus belum mempertimbangkan hasil pemetaan behavior based safety, (2) izin kerja khusus belum dievaluasi secara berkala, (3) izin kerja khusus belum secara konsisten diterapkan oleh seluruh Pekerja.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan Izin Kerja Khusus yang terdokumentasikan, dengan kondisi: (1) penyusunan izin kerja khusus telah mempertimbangkan hasil pemetaan behavior based safety, (2) izin kerja khusus belum dievaluasi secara berkala, (3) 12m kerja khusus belum secara konsisten diterapkan oleh seluruh Pekerja.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan izin kerja khusus yang terdokumentasikan, dengan kondisi: (1) penyusunan izin kerja khusus telah mempertimbangkan hasil pemetaan behavior based safety, (2) izin kerja khusus telah dievaluasisecara berkala, (3) izin kerja khusus telah secara konsisten diterapkan oleh seluruh Pekerja.",
"IV.1.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, menerapkan, mendokumentasikan, dan mengevaluasi pengelolaan Alat Pelindung Diri/Alat Keselamatan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menilai kebutuhan Alat Pelindung Diri/Alat Keselamatan yang sesuai dengan jenis pekerjaan dan bahaya yang timbul, menentukan dan menyediakan Alat Pelindung Diri/Alat Keselamatan denganjumlah yang memadai secara cuma-Cuma; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melaksanakan pelatihan untuk Pekerja yang terkait dengan fungsi, manfaat, penggunaan, dan perawatan Alat Pelindung Diri/Alat Keselamatan; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan evaluasi kepatuhan terhadap penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menilai kebutuhan Alat Pelindung Diri/Alat Keselamatan yang sesuai dengan jenis pekerjaan dan bahaya yang timbul, menentukan dan menyediakan Alat Pelindung Diri/Alat Keselamatan denganjumlah yang memadai secara cuma-cuma; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pelatihan untuk Pekerja yang terkait dengan fungsi, manfaat, penggunaan, dan perawatan Alat Pelindung Diri/Alat Keselamatan; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan evaluasi kepatuhan terhadap penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menilai kebutuhan Alat Pelindung Diri/Alat Keselamatan yang sesuai dengan jenis pekerjaan dan bahaya yang timbul, menentukan dan menyediakan Alat Pelindung Diri/Alat Keselamatan denganjumlah yang memadaisecara cuma-cuma; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pelatihan untuk Pekerja yang terkait dengan fungsi, manfaat, penggunaan, dan perawatan Alat Pelindung Diri/Alat Keselamatan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi kepatuhan terhadap penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan; dan (4) berdasarkan hasil evaluasi kepatuhan ditemukan bahwa belum seluruh Pekerja patuh dalam penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menilai kebutuhan Alat Pelindung Diri/Alat Keselamatan yang sesuai dengan jenis pekerjaan dan bahaya yang timbul, menentukan dan menyediakan Alat Pelindung Diri/Alat Keselamatan dengan jumlah yang memadai secara cuma-cuma; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pelatihan untuk Pekerja yang terkait dengan fungsi, manfaat, penggunaan, dan perawatan Alat Pelindung Diri/Alat Keselamatan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi kepatuhan terhadap penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan; dan (4) berdasarkan hasil evaluasi kepatuhan ditemukan bahwa seluruh Pekerja telah patuh dalam penggunaan dan perawatan Alat Pelindung Diri/Alat Keselamatan.",
"IV.2.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya debu sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya debu dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenaipengelolaan bahaya debu; (2) antisipasi dan pengenalan bahaya debu dan karakteristiknya termasuk jenis, bentuk, dan ukurannya telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait debu belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya debu dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya debu; (2) antisipasi dan pengenalan bahaya debu dan karakteristiknya termasuk jenis, bentuk, dan ukurannya telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya debu dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenaipengelolaan bahaya debu; (2) antisipasi dan pengenalan bahaya debu dan karakteristiknya termasuk jenis, bentuk, dan ukurannya telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait debu sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan debu dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya debu; (2) antisipasi dan pengenalan bahaya debu dan karakteristiknya termasuk jenis, bentuk, dan ukurannya telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait debu sesuai hirarki pengendalian. f) NIA = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kebisingan sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kebisingan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kebisingan; (2) antisipasi dan pengenalan bahaya kebisingan pada setiap area kerja telah dilakukan, (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait kebisingan belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kebisingan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kebisingan; (2) antisipasi dan pengenalan bahaya kebisingan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait kebisingan sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kebisingan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengena1 pengelolaan bahaya kebisingan; (2) antisipasi dan pengenalan bahaya kebisingan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait kebisingan sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kebisingan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kebisingan; (2) antisipasi dan pengenalan bahaya kebisingan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait kebisingan sesuai hirarki pengendalian untuk memenuhi Nilai Ambang Batas, paling sedikit mencakup: (a) tindakan untuk menghilangkan atau mengurangi kebisingan sampai pada batas yang dapat diterima; (b) pelaksanaan hearing conservation program; (c) pembatasan jam kerja pekerja yang disesuaikan dengan tingkat kebisingan yang ada pada tempat kerja; (d) pemasangan rambu yang menginformasikan tingkat kebisingan dan instruksi pengendaliannya; (e) pembuatan peraturan Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP dalam upaya mengelola kebisingan di setiap area kerja; dan (f) penyediaan alat pelindung diri yang sesuai dengan tingkat kebisingan di area kerja. D NIA = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengendalian getaran sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya getaran dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya getaran; (2) antisipasi dan pengenalan bahaya getaran baik pada getaran seluruh tubuh (whole body vibration) maupun getaran tangan dan lengan (hand-arm vibration) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait getaran belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya getaran dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya getaran; (2) antisipasi dan pengenalan bahaya getaran baik pada getaran seluruh tubuh (whole body vibration) maupun getaran tangan dan lengan (hand-arm vibration) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait getaran sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya getaran dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya getaran; (2) antisipasi dan pengenalan bahaya getaran baik pada getaran seluruh tubuh (whole body vibration) maupun getaran tangan dan lengan (hand-arm vibration) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait getaran sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya terkait getaran dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya getaran; (2) antisipasi dan pengenalan bahaya getaran baik pada getaran seluruh tubuh (whole body vibration) maupun getaran tangan dan lengan (hand-arm vibration) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi)telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko kebisingan sesuai hirarki pengendalian, paling sedikit mencakup: (a) tindakan untuk mengurangi getaran sampai pada batas yang dapat diterima; (b) pengaturan pembatasan jam kerja Pekerja yang disesuaikan dengan tingkat getaran pada lengan dan tangan atau seluruh tubuh Pekerja; dan (c) penyediaan alat pelindung diri. f) N /A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya pencahayaan sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya pencahayaan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengena1 pengelolaan bahaya pencahayaan; (2) antisipasi dan pengenalan bahaya pencahayaan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait pencahayaan belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya pencahayaan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya pencahayaan; (2) antisipasi dan pengenalan bahaya pencahayaan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait pencahayaan sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya pencahayaan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya pencahayaan; (2) antisipasi dan pengenalan bahaya pencahayaan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait pencahayaan sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya pencahayaan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengena1 pengelolaan bahaya pencahayaan; (2) antisipasi dan pengenalan bahaya pencahayaan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait pencahayaan sesuai hirarki pengendalian dengan menyesuaikan pencahayaan terhadap persyaratan pencahayaan lingkungan kerja sesuai area kerja dan aktivitas pekerjaan. f) N/A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kuantitas dan kualitas udara kerja sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kuantitas dan kualitas udara kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kuantitas dan kualitas udara kerja; (2) antisipasi dan pengenalan bahaya terkait kuantitas dan kualitas udara kerja pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait kuantitas dan kualitas udara kerja belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kuantitas dan kualitas udara kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kuantitas dan kualitas udara kerja; (2) antisipasi dan pengenalan bahaya terkait kuantitas dan kualitas udara kerja pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi)telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait kuantitas dan kualitas udara kerja sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kuantitas dan kualitas udara kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kuantitas dan kualitas udara kerja; (2) antisipasi dan pengenalan bahaya terkait kuantitas dan kualitas udara kerja pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait kuantitas dan kualitas udara kerja sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya kuantitas dan kualitas udara kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya kuantitas dan kualitas udara kerja; (2) antisipasi dan pengenalan bahaya terkait kuantitas dan kualitas udara kerja pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait kuantitas dan kualitas udara kerja sesuai hirarki pengendalian, paling sedikit mencakup: (a) penyesuaian kuantitas dan kualitas udara kerja terhadap persyaratan kuantitas dan kualitas udara kerja; (b) penyediaan ventilasi yang memadai; (c) pemasangan rambu peringatan bahaya; (d) pembuatan peraturan Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP dalam upaya mengelola kuantitas dan kualitas udara kerja; dan (e) penyediaan alat pelindung diri yang sesuai dengan kuantitas dan kualitas udara kerja di area kerja f) NIA = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.6": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya iklim kerja sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya iklim kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya iklim kerja; (2) antisipasi dan pengenalan bahaya terkait iklim kerja dengan indikator Index Suhu Basah dan Bola (ISBB) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait iklim kerja belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya iklim kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya iklim kerja; (2) antisipasi dan pengenalan bahaya terkait iklim kerja dengan indikator Index Suhu Basah dan Bola (ISBB) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait iklim kerja sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya iklim kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya iklim kerja; (2) antisipasi dan pengenalan bahaya terkait iklim kerja dengan indikator Index Suhu Basah dan Bola (ISBB) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait iklim kerja sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya iklim kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya iklim kerja; (2) antisipasi dan pengenalan bahaya terkait iklim kerja dengan indikator Index Suhu Basah dan Bola (ISBB) pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait iklim kerja sesuai hirarki pengendalian, paling sedikit mencakup: (a) penyesuaian iklim kerja di setiap area kerja yang iklim dengan syarat ketentuan peraturan perundang-undangan atau standar yang diakui; (b) penyediaan sarana dan prasarana untuk mengendalikan iklim kerja di setiap area kerja; (c) pengaturan siklus kerja sesuai dengan kondisi iklim kerja di setiap area kerja; (d) pembuatan peraturan Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP dalam upaya mengelola iklim kerja; dan (e) penyediaan alat pelindung diri yang sesuru dengan kondisi iklim kerja di area kerja. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.7": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya radiasi sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya radiasi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya radiasi; (2) antisipasi dan pengenalan bahaya terkait radiasi yang mencakup radiasi alamiah dan buatan, serta radiasi pengion dan non-pengion pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait radiasi belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya radiasi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya radiasi; (2) antisipasi dan pengenalan bahaya terkait radiasi yang mencakup radiasi alamiah dan buatan, serta radiasi pengion dan non-pengion pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait radiasi sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya radiasi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya radiasi; (2) antisipasi dan pengenalan bahaya terkait radiasi yang mencakup radiasi alamiah dan buatan, serta radiasi pengion dan non-pengion pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait radiasi sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan bahaya radiasi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan bahaya radiasi; (2) antisipasi dan pengenalan bahaya terkait radiasi yang mencakup radiasi alamiah dan buatan, serta radiasi pengion dan non-pengion pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait radiasi sesuai hirarki pengendalian. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.8": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor kimia sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor kimia dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor kimia; (2) antisipasi dan pengenalan bahaya terkait penggunaan bahan kimia, baik sebagai bahan kimia itu sendiri, reaksi yang terjadi pada saat digunakan, maupun produk antara, akhir, dan sampingan yang dihasilkan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan, (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait faktor kimia belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor kimia dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor kimia; (2) antisipasi dan pengenalan bahaya terkait penggunaan bahan kimia, baik sebagai bahan kimia itu sendiri, reaksi yang terjadi pada saat digunakan, maupun produk antara, akhir, dan sampingan yang dihasilkan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait faktor kimia sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor kimia dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor kimia; (2) antisipasi dan pengenalan bahaya terkait penggunaan bahan kimia, baik sebagai bahan kimia itu sendiri, reaksi yang terjadi pada saat digunakan, maupun produk antara, akhir, dan sampingan yang dihasilkan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait faktor kimia sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor kimia dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor kimia; (2) antisipasi dan pengenalan bahaya terkait penggunaan bahan kimia, baik sebagai bahan kimia itu sendiri, reaksi yang terjadi pada saat digunakan, maupun produk antara, akhir, dan sampingan yang dihasilkan pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait faktor kimia sesuai hirarki pengendalian. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.9": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor biologi sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor biologi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor biologi; (2) antisipasi dan pengenalan bahaya terkait faktor biologi, baik yang berasal dari mikro organisme maupun makro organisme pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) belum dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) belum menggunakan alat pemeriksaan yang terbukti telah dikalibrasi dan dipelihara sesuai prosedur; dan (6) pengendalian risiko terkait faktor biologi belum dilakukan mengacu kepada hierarki pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor biologi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor biologi; (2) antisipasi dan pengenalan bahaya terkait faktor biologi, baik yang berasal dari mikro organisme maupun makro organisme pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4 pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) hasil pengukuran dan penilaian (evaluasi) belum ditindaklanjuti untuk pengendalian risiko terkait faktor biologi sesuai hirarki pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor biologi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor biologi; (2) antisipasi dan pengenalan bahaya terkait faktor biologi, baik yang berasal dari mikro organisme maupun makro organisme pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) sebagian hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait faktor biologi sesuai hirarki pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan faktor biologi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan faktor biologi; (2) antisipasi dan pengenalan bahaya terkait faktor biologi, baik yang berasal dari mikro organisme maupun makro organisme pada setiap area kerja telah dilakukan; (3) pengukuran dan penilaian (evaluasi) telah dilakukan secara berkala yang terdokumentasikan; (4) pengukuran dan penilaian (evaluasi) telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten yang mengacu kepada ketentuan peraturan perundang-undangan; (5) pengukuran dan penilaian (evaluasi) telah menggunakan alat pemeriksaan yang terbukti telah dikalibrasidan dipelihara sesuai prosedur; dan (6) seluruh hasil pengukuran dan penilaian (evaluasi) telah ditindaklanjuti untuk pengendalian risiko terkait faktor biologi sesuai hirarki pengendalian. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP (tidak ada dalam program pengelolaan lingkungan kerja sebagaimana yang telah disetujui dalam Rencana Kerja dan Anggaran Belanja (RKAB) Tahun berjalan)",
"IV.2.10": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kebersihan lingkungan kerja sesuai prosedur yang ditetapkan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kebersihan lingkungan kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pelaksanaan kebersihan lingkungan kerja; (2) antisipasi dan pengenalan bahaya akibat pengelolaan kebersihan lingkungan kerja yang kurang optimal pada setiap area kerja telah dilakukan; (3) pemantauan dan evaluasi kebersihan lingkungan kerja belum dilakukan secara berkala yang terdokumentasikan; (4) hasil evaluasi kebersihan lingkungan kerja belum ditindaklanjuti dengan melakukan pengendalian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kebersihan lingkungan kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengena1 pelaksanaan kebersihan lingkungan kerja; (2) antisipasi dan pengenalan bahaya akibat pengelolaan kebersihan lingkungan kerja yang kurang optimal pada setiap area kerja telah dilakukan; (3) pemantauan dan evaluasi kebersihan lingkungan kerja telah dilakukan secara berkala yang terdokumentasikan; dan (4) hasil evaluasi kebersihan lingkungan kerja belum ditindaklanjuti dengan melakukan pengendalian.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kebersihan lingkungan kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pelaksanaan kebersihan lingkungan kerja; (2) antisipasi dan pengenalan bahaya akibat pengelolaan kebersihan lingkungan kerja yang kurang optimal pada setiap area kerja telah dilakukan; (3) pemantauan dan evaluasi kebersihan lingkungan kerja telah dilakukan secara berkala yang terdokumentasikan; dan (4) sebagian hasil evaluasi kebersihan lingkungan kerja telah ditindaklanjuti dengan melakukan pengendalian.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kebersihan lingkungan kerja dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pelaksanaan kebersihan lingkungan kerja; (2) antisipasi dan pengenalan bahaya akibat pengelolaan kebersihan lingkungan kerja yang kurang optimal pada setiap area kerja telah dilakukan; (3) pemantauan dan evaluasi kebersihan lingkungan kerja telah dilakukan secara berkala yang terdokumentasikan; dan (4) seluruh hasil evaluasi kebersihan lingkungan kerja telah ditindaklanjuti dengan melakukan pengendalian.",
"IV.3.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pemeriksaan kesehatan awal, pemeriksaan kesehatan berkala, pemeriksaan kesehatan khusus, dan pemeriksaan kesehatan akhir untuk Pekerja sesuai peraturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pemeriksaan kesehatan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pemeriksaan kesehatan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP baru melaksanakan sebagian dari empat jenis pemeriksaan kesehatan (pemeriksaan kesehatan awal, pemeriksaan kesehatan berkala, pemeriksaan kesehatan khusus, dan pemeriksaan kesehatan akhir) untuk Pekerja sesuai peraturan perundang\u0002undangan; dan (3) pemeriksaan kesehatan belum mengacu kepada pedoman pemeriksaan dan penilaian kelayakan kesehatan kerja yang disusun oleh dokter perusahaan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pemeriksaan kesehatan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pemeriksaan kesehatan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan seluruh jenis pemeriksaan kesehatan (pemeriksaan kesehatan awal, pemeriksaan kesehatan berkala, pemeriksaan kesehatan khusus, dan pemeriksaan kesehatan akhir) untuk Pekerja sesuai peraturan perundang\u0002undangan; (3) pemeriksaan kesehatan telah mengacu kepada pedoman pemeriksaan dan penilaian kelayakan kesehatan kerja yang disusun oleh dokter perusahaan; dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menindaklanjuti seluruh hasil pemeriksaan kesehatan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pemeriksaan kesehatan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pemeriksaan kesehatan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan seluruh pemeriksaan kesehatan (pemeriksaan kesehatan awal, pemeriksaan kesehatan berkala, pemeriksaan kesehatan khusus, dan pemeriksaan kesehatan akhir) untuk Pekerja sesuai peraturan perundang\u0002undangan; (3) pemeriksaan kesehatan telah mengacu kepada pedoman pemeriksaan dan penilaian kelayakan kesehatan kerja yang disusun oleh dokter perusahaan; (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menindaklanjuti seluruh hasil pemeriksaan kesehatan; dan (5) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat dan mendokumentasikan serta mengevaluasi catatan kesehatan Pekerja.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pemeriksaan kesehatan dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pemeriksaan kesehatan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan seluruh pemeriksaan kesehatan (pemeriksaan kesehatan awal, pemeriksaan kesehatan berkala, pemeriksaan kesehatan khusus, dan pemeriksaan kesehatan akhir) untuk Pekerja sesuai peraturan perundang\u0002undangan; (3) pemeriksaan kesehatan telah mengacu kepada pedoman pemeriksaan dan penilaian kelayakan kesehatan kerja yang disusun oleh dokter perusahaan; (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menindaklanjuti seluruh hasil pemeriksaan kesehatan; dan (5) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat dan mendokumentasikan serta mengevaluasi catatan kesehatan Pekerja.",
"IV.3.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan tenaga kesehatan kerja Pertambangan serta sarana dan prasarana pelayanan sesuai dengan ketentuan peraturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pelayanan kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pelayanan kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan tenaga kesehatan kerja Pertambangan, namun belum sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan sarana dan prasarana pelayanan kesehatan kerja, namun belum sesuai dengan ketentuan peraturan perundang-undangan; dan (4) kualifikasi pelayanan kesehatan kerja belum ditetapkan berdasarkan tingkat keterisoliran lokasi tambang dan ketentuan peraturan perundangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pelayanan kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pelayanan kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan Tenaga Kesehatan Kerja Pertambangan yang sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan sarana dan prasarana pelayanan kesehatan kerja yang sesuai dengan ketentuan peraturan perundang-undangan; dan (4) kualifikasi pelayanan kesehatan kerja telah ditetapkan berdasarkan tingkat keterisoliran lokasi tambang dan ketentuan peraturan perundangan.",
"IV.3.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan petugas, fasilitas, dan peralatan serta mengadakan pelatihan untuk pertolongan pertama pada kecelakaan sesuai dengan ketentuan peraturan perundangundangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pengelolaan pertolongan pertama pada kecelakaan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pertolongan pertama pada kecelakaan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan petugas yang memiliki kompetensi, fasilitas, dan peralatan untuk melakukan pertolongan pertama pada kecelakaan pada setiap kelompok kerja, namun belum sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengadakan pelatihan untuk pertolongan pertama pada kecelakaan, namun belum sesuai dengan ketentuan peraturan perundang-undangan; dan (4) kotak P3K belum dikelola sesuai dengan ketentuan peraturan perundangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan pengelolaan pertolongan pertama pada kecelakaan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pertolongan pertama pada kecelakaan; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan petugas yang memiliki kompetensi, fasilitas, dan peralatan untuk melakukan pertolongan pertama pada kecelakaan pada setiap kelompok kerja sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengadakan pelatihan untuk pertolongan pertama pada kecelakaan sesuai dengan ketentuan peraturan perundang-undangan; dan (4) kotak P3K telah dikelola sesuai dengan ketentuan peraturan perundangan.",
"IV.3.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kelelahan kerja Pekerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kelelahan kerja Pekerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan kelelahan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan identifikasi, evaluasi, dan pengendalian faktor yang dapat menimbulkan kelelahan Pekerja secara memadai; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum memberikan pelatihan dan sosialisasi kepada semua Pekerja tentang pengetahuan pengelolaan dan pencegahan kelelahan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kelelahan kerja Pekerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan kelelahan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi, evaluasi, dan pengendalian faktor yang dapat menimbulkan kelelahan Pekerja, namun hasilnya belum memadai; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memberikan pelatihan dan/atau sosialisasi kepada semua Pekerja tentang pengetahuan pengelolaan dan pencegahan kelelahan, namun materi pelatihan dan/atau sosialisasi baru bersifat umum.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan kelelahan kerja Pekerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan kelelahan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi, evaluasi, dan pengendalian faktor yang dapat menimbulkan kelelahan Pekerja, dan hasilnya telah memadai; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP telah memberikan pelatihan dan/atau sosialisasi pengetahuan kepada semua pengelolaan Pekerja tentang dan pencegahan kelelahan secara rinci.",
"IV.3.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan Pekerja yang bekerja pada tempat yang memiliki risiko kesehatan tinggi.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan Pekerja yang bekerja pada tempat yang memiliki risiko kesehatan tinggi, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan Pekerja yang bekerja pada tempat yang memiliki risiko kesehatan tinggi; (2) risiko belum dikendalikan secara memadai; dan (3) Pekerja terkait belum memahami cara kerja aman dan konsekuensi bekerja di area tersebut.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan Pekerja yang bekerja pada tempat yang memiliki risiko kesehatan tinggi, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan Pekerja yang bekerja pada tempat yang memiliki risiko kesehatan tinggi; (2) risiko telah dikendalikan secara memadai;dan (3) Pekerja terkait telah memahami cara kerja aman dan konsekuensi bekerja di area tersebut.",
"IV.3.6": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memelihara dan menjaga rekaman data kesehatan kerja Pertambangan sesuai dengan ketentuan peraturan perundang-undangan, serta menganalisis dan mengevaluasi rekaman data kesehatan kerja Pertambangan sebagai bahan untuk perbaikan kinerja kesehatan kerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan rekaman data kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan rekaman data kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memelihara dan menjaga rekaman data kesehatan kerja Pertambangan, namun belum sesuai dengan ketentuan peraturan perundang\u0002undangan;dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menganalisis dan mengevaluasi rekaman data kesehatan kerja Pertambangan sebagai bahan untuk perbaikan kinerja kesehatan kerja.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan rekaman data kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan rekaman data kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memelihara dan menjaga rekaman data kesehatan kerja Pertambangan sesuai dengan ketentuan peraturan perundang-undangan; dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menganalisis dan mengevaluasi rekaman data kesehatan kerja Pertambangan sebagai bahan untuk perbaikan kinerja kesehatan kerja.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan rekaman data kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan rekaman data kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memelihara dan menjaga rekaman data kesehatan kerja Pertambangan sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menganalisis dan mengevaluasi rekaman data kesehatan kerja Pertambangan sebagai bahan untuk perbaikan kinerja kesehatan kerja; dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat statistik kinerja kesehatan kerja dengan menggunakan 2 (dua) indikator yaitu indikator proses (leading indicator) dan indikator hasil akhir (lagging indicator).|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan rekaman data kesehatan kerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan rekaman data kesehatan kerja; (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memelihara dan menjaga rekaman data kesehatan kerja Pertambangan sesuai dengan ketentuan peraturan perundang-undangan; (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menganalisis dan mengevaluasi rekaman data kesehatan kerja Pertambangan sebagai bahan untuk perbaikan kinerja kesehatan kerja; dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat statistik kinerja kesehatan kerja dengan menggunakan 2 (dua) indikator yaitu indikator proses (leading indicator) dan indikator hasil akhir ( lagging indicator).",
"IV.3.7": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan fasilitas untuk menunjang tercapainya higienitas, serta melakukan pengelolaan sanitasi di area kerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan higiene dan sanitasi, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan higiene dan sanitasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan fasilitas untuk menunjang tercapainya higienitas namun belum memadai, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan sanitasi di area kerja namun belum memadai.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan higiene dan sanitasi, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan higiene dan sanitasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan fasilitas untuk menunjang tercapainya higienitas sesuai dengan ketentuan peraturan perundang-undangan, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan sanitasi di area kerja paling sedikit meliputi pengelolaan tempat sampah, toilet dan wastafel, kebersihan lantai dan bangunan, dan ruang ganti pakaian dan kamar mandi sesuai dengan ketentuan peraturan perundang-undangan.",
"IV.3.8": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan ergonomi dengan mengelola kesesuaian antara pekerjaan, lingkungan kerja, peralatan, dan Pekerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan ergonomi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan ergonomi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan identifikasi dan penilaian risiko ergonomi, serta pengendalian berdasarkan hasil ergorwmic risk assessment, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menyediakan prosedur kerja, sarana, prasarana, instalasi, dan peralatan yang sesuai dengan kemampuan, kondisi, dan postur Pekerja.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan ergonomi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan ergonomi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan penilaian risiko ergonomi, serta pengendalian berdasarkan hasil ergonomic risk assessment, namun hasil pengendalian risiko ergonomic belum memadai, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan sebagian prosedur kerja, sarana, prasarana, instalasi, dan peralatan yang sesuai dengan kemampuan, kondisi, dan postur Pekerja.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan ergonomi dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan ergonomi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan identifikasi dan penilaian risiko ergonomi, serta pengendalian berdasarkan hasil ergorwmic risk assessment, dan hasil pengendalian risiko ergonomic telah memadai, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyediakan seluruh prosedur kerja, sarana, prasarana, instalasi, dan peralatan yang sesuai dengan kemampuan, kondisi, dan postur Pekerja.",
"IV.3.9": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan makanan, minuman, dan gizi Pekerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan makanan, minuman, dan gizi Pekerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan makanan, minuman, dan gizi Pekerja, dan (2) penyediaan makanan dan minuman belum sepenuhnya memenuhi syarat keamanan, kecukupan, dan higienitas sesuai dengan ketentuan yang berlaku serta mempertimbangkan aspek keseimbangan gizi Pekerja.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan makanan, minuman, dan gizi Pekerja, dengan kondisi: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan makanan, minuman, dan gizi Pekerja, dan (2) penyediaan makanan dan mmuman telah memenuhi syarat keamanan, kecukupan, dan higienitas sesuai dengan ketentuan yang berlaku serta mempertimbangkan aspek keseimbangan gizi Pekerja.",
"IV.3.10": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan diagnosis Penyakit Akibat Kerja oleh dokter perusahaan melalui serangkaian tahapan pemeriksaan klinis, kondisi Pekerja, serta lingkungan kerja.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur diagnosis dan pemeriksaan penyakit akibat kerja (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan diagnosis Penyakit Akibat Kerja oleh dokter perusahaan melalui serangkaian tahapan pemeriksaan klinis, kondisi Pekerja, serta lingkungan kerja (3) KTT atau PTL belum melaporkan kepada KaIT atau Kepala Dinas atas nama KaIT sesuai dengan kewenangannya.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur diagnosis dan pemeriksaan penyakit akibat kerja (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan diagnosis Penyakit Akibat Kerja oleh dokter perusahaan melalui serangkaian tahapan pemeriksaan klinis, kondisi Pekerja, serta lingkungan kerja (3) KTT atau PTL telah melaporkan kepada KaIT atau Kepala Dinas atas nama KaIT sesuai dengan kewenangannya, namun belum menggunakan formulir yang ditentukan dan belum pada batas waktu pelaporan yang ditetapkan.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur diagnosis dan pemeriksaan penyakit akibat kerja (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan diagnosis Penyakit Akibat Kerja oleh dokter perusahaan melalui serangkaian tahapan pemeriksaan klinis, kondisi Pekerja, serta lingkungan kerja (3) KTT atau PTL telah melaporkan kepada KaIT atau Kepala Dinas atas nama KaIT sesuai dengan kewenangannya dengan menggunakan formulir yang ditentukan dan belum pada batas waktu pelaporan yang ditetapkan. (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum melakukan upaya kuratif dan rehabilitasi terhadap Pekerja yang didiagnosis menderita Penyakit Akibat Kerja.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur diagnosis dan pemeriksaan penyakit akibat kerja (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan diagnosis Penyakit Akibat Kerja oleh dokter perusahaan melalui serangkaian tahapan pemeriksaan klinis, kondisi Pekerja,serta lingkungan kerja (3) KTT atau PTL telah melaporkan kepada KaIT/Kepala Dinas atas nama KaIT sesuai dengan kewenangannya dengan menggunakan formulir yang ditentukan dan belum pada batas waktu pelaporan yang ditetapkan. (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan upaya kuratif dan rehabilitasi terhadap Pekerja yang didiagnosis menderita Penyakit Akibat Kerja. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.",
"IV.4.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat sistem dan melaksanakan pemeliharaan/ perawatan sarana, prasarana, instalasi, dan peralatan Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan sistem dan pelaksanaan pemeliharaan/ perawatan sarana, prasarana, instalasi, dan peralatan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat program, jadwal, dan prosedur pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan sistem dan pelaksanaan pemeliharaan/ perawatan sarana, prasarana, instalasi, dan peralatan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan, namun pelaksanaannya belum sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan sistem dan pelaksanaan pemeliharaan/ perawatan sarana, prasarana, instalasi, dan peralatan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan, namun pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan berdasarkan pemeliharaan atau hasil identifikasi perawatan jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengelolaan sistem dan pelaksanaan pemeliharaan/ perawatan sarana, prasarana, instalasi, dan peralatan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan, dan pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pemeliharaan atau perawatan berdasarkan hasil identifikasi jenis dan karakteristik sarana, prasarana, instalasi, dan peralatan Pertambangan telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.",
"IV.4.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menerapkan pengamanan instalasi.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengamanan instalasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar instalasi Pertambangan dan dan kebutuhan pengaman atas instalasi, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat program, jadwal, dan prosedur pengamanan, pemasangan, dan pemeliharaan pengamanan instalasi.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengamanan instalasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar instalasi Pertambangan dan dan kebutuhan pengaman atas instalasi, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pengamanan, pemasangan, dan pemeliharaan pengamanan instalasi, namun pelaksanaannya belum sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengamanan instalasi belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP telah menyusun dan menetapkan prosedur pengamanan instalasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar instalasi Pertambangan dan dan kebutuhan pengaman atas instalasi, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pengamanan, pemasangan, dan pemeliharaan pengamanan instalasi, dan pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengamanan instalasi belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengamanan instalasi, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar instalasi Pertambangan dan dan kebutuhan pengaman atas instalasi, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pengamanan, pemasangan, dan pemeliharaan pengamanan instalasi, dan pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengamanan instalasi telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.",
"IV.4.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat program, jadwal, dan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat program, jadwal, dan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, namun pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, namun pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan belum dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat daftar sarana, prasarana, instalasi, dan peralatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat program, jadwal, dan prosedur pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan, dan pelaksanaannya telah sesuai program, jadwal, dan prosedur yang ditetapkan, dan (4) pelaksanaan pengujian kelayakan sarana, prasarana, instalasi, dan peralatan Pertambangan telah dilakukan oleh Tenaga Teknis Pertambangan yang Berkompeten.",
"IV.4.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi untuk menyusun dan menetapkan prosedur, membuat program dan jadwal, serta melaksanakan pengujian kelayakan, pengamanan, dan pemeliharaan terhadap sarana, prasarana, instalasi dan peralatan Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi untuk menyusun dan menetapkan prosedur, membuat program dan jadwal, serta melaksanakan pengujian kelayakan, pengamanan, dan pemeliharaan terhadap sarana, prasarana, instalasi dan peralatan Pertambangan, (2) jumlah Tenaga Teknis Pertambangan yang Berkompeten belum memadai, (3) bukti kerja Tenaga Teknis Pertambangan yang Berkompeten untuk seluruh kegiatan pengelolaan KeselamatanOperasi tersebut belumditemukan.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi untuk menyusun dan menetapkan prosedur, membuat program dan jadwal, serta melaksanakan pengujian kelayakan, pengamanan, dan pemeliharaan terhadap sarana, prasarana, instalasi dan peralatan Pertambangan, (2) jumlah Tenaga Teknis Pertambangan yang Berkompeten telah memadai, (3) bukti kerja Tenaga Teknis Pertambangan yang Berkompeten belum memadai untuk seluruh kegiatan pengelolaan Keselamatan Operasi, dan (4) pelaksanaan program oleh Tenaga Teknis Pertambangan yang Berkompeten belum sesuai jadwal, dan prosedur yang ditetapkan|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi untuk menyusun dan menetapkan prosedur, membuat program dan jadwal, serta melaksanakan pengujian kelayakan, pengamanan, dan pemeliharaan terhadap sarana, prasarana, instalasi dan peralatan Pertambangan, (2) jumlah Tenaga Teknis Pertambangan yang Berkompeten telah memadai, (3) bukti kerja Tenaga Teknis Pertambangan yang Berkompeten telah memadai untuk seluruh kegiatan pengelolaan Keselamatan Operasi, dan (4) pelaksanaan program oleh Tenaga Teknis Pertambangan yang Berkompeten belum sesuai jadwal, dan prosedur yang ditetapkan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menunjuk Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi untuk menyusun dan menetapkan prosedur, membuat program dan jadwal, serta melaksanakan pengujian kelayakan, pengamanan, dan pemeliharaan terhadap sarana, prasarana, instalasi dan peralatan Pertambangan, (2) jumlah Tenaga Teknis Pertambangan yang Berkompeten telah memadai, (3) bukti kerja Tenaga Teknis Pertambangan yang Berkompeten telah memadai untuk seluruh kegiatan pengelolaan Keselamatan Operasi, dan (4) pelaksanaan program oleh Tenaga Teknis Pertambangan yang Berkompeten telah sesuai jadwal, dan prosedur yang ditetapkan",
"IV.4.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis dilakukan pada saat awal kegiatan atau sebelum dimulainya kegiatan Pertambangan dan apabila terjadi perubahan atau modifikasi terhadap proses, sarana, prasarana, instalasi, dan peralatan Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur evaluasi laporan hasil kajian teknis Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis dilakukan pada saat awal kegiatan atau sebelum dimulainya kegiatan Pertambangan, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum membuat kajian teknis apabila terjadi perubahan atau modifikasi terhadap proses, sarana, prasarana, instalasi, dan peralatan Pertambangan.|2=Terdapat bukti yangmenunjukkan (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur evaluasi laporan hasil kajian teknis Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis dilakukan pada saat awal kegiatan atau sebelum dimulainya kegiatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis apabila terjadi perubahan atau modifikasi terhadap proses, sarana, prasarana, instalasi, dan peralatan Pertambangan, dan (4) hasil kajian teknis belum memadai dan belum disampaikan kepada KaITIKepala Dinas atas nama KaIT.|3=Terdapat bukti yang menunjukkan (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur evaluasi laporan hasil kajian teknis Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis dilakukan pada saat awal kegiatan atau sebelum dimulainya kegiatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis apabila terjadi perubahan atau modifikasi terhadap proses, sarana, prasarana, instalasi, dan peralatan Pertambangan, dan (4) hasil kajian teknis telah disampaikan kepada KaIT/Kepala Dinas atas nama KaIT, namun belum memadai.|4=Terdapat bukti yang menunjukkan (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun dan menetapkan prosedur evaluasi laporan hasil kajian teknis Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis dilakukan pada saat awal kegiatan atau sebelum dimulainya kegiatan Pertambangan, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah membuat kajian teknis apabila terjadi perubahan atau modifikasi terhadap proses, sarana, prasarana, instalasi, dan peralatan Pertambangan, dan (4) hasil kajian teknis telah memadai dan telah disampaikan kepada KaITIKepala Dinas atas nama KaIT.",
"IV.5.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melakukan pengelolaan Gudang Bahan Peledak sesuai peraturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah memiliki perizinan gudang bahan peledak yang masih berlaku, namun penjagaan, penyediaan fasilitas keselamatan dan keamanan, dan pemeriksaan penangkal petir gudang bahan peledak belum memadai.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah memiliki perizinan gudang bahan peledak yang masih berlaku, dan dilakukan penjagaan selama 24 (dua puluh empat) jam secara terus menerus, disediakan fasilitas keselamatan dan keamanan, serta dilakukan pemeriksaan penangkal petir gudang bahan peledak paling sedikit sekali dalam 6 (enam) bulan atau setelah terjadi petir yang hebat. d) NIA = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, dan IUJP",
"IV.5.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melakukan penyimpanan bahan peledak sesuaiperaturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur penyimpanan bahan peledak, namun prosedur tersebut belum dijalankan dengan baik dengan baik yang ditunjukan dengan belum sesuainya penyimpanan dengan persetujuan dan perizinan, belum memadainya pengelolaan administrasi, belum ditunjuknya petugas administrasi dan petugas gudang, dan belum dilakukan pemeriksaan isi gudang paling sedikit satu kali dalam seminggu.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur penyimpanan bahan peledak, dan penyimpanan telah sesuai dengan persetujuan dan penzman, pengelolaan administrasi telah memadai, pemeriksaan isi gudang telah dilakukan paling sedikit satu kali dalam seminggu, dan petugas administrasi dan petugas gudang telah ditunjuk, namun belum memiliki Kartu Pekerja Peledakan yang sesuai.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur penyimpanan bahan peledak, dan penyimpanan telah sesuai dengan persetujuan dan perizinan, pengelolaan administrasi telah memadai, pemeriksaan isi gudang telah dilakukan paling sedikit satu kali dalam seminggu, dan petugas administrasi dan petugas gudang telah ditunjuk dan memiliki Kartu Pekerja Peledakan yang sesuai, namun belum melaporkan jumlah penggunaan dan persedian bahan peledak secara berkala kepada KaIT.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur penyimpanan bahan peledak, dan penyimpanan telah sesuai dengan persetujuan dan perizinan, pengelolaan administrasi telah memadai, pemeriksaan isi gudang telah dilakukan paling sedikit satu kali dalam seminggu, dan petugas administrasi dan petugas gudang telah ditunjuk dan memiliki Kartu Pekerja Peledakan yang sesuai, serta telah melaporkan jumlah penggunaan dan persedian bahan peledak secara berkala kepada KaIT. f) N/A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, dan IUJP",
"IV.5.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melakukan pengangkutan bahan peledak sesuai peraturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pengangkutan bahan peledak, namun belum dilakukan penetapan, pengamanan, kelayakan peralatan dan kendaraan untuk mengangkut, memindahkan, dan mengirim bahan peledak maupun yang berhubungan dengan pekerjaan peledakan, serta kompetensi Pekerja yang yang menangani pengangkutan, pemindahan, dan pengiriman bahan peledak belum sesuai dengan ketentuan peraturan perundang-undangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pengangkutan bahan peledak, telah melakukan penetapan, pengamanan, kelayakan peralatan dan kendaraan untuk mengangkut, memindahkan, dan mengirim bahan peledak maupun yang berhubungan dengan pekerjaan peledakan, namun hasilnya belum memadai, dan kompetensi Pekerja yang menangani pengangkutan, pemindahan, dan pengiriman bahan peledak belum seluruhnya sesuai dengan peraturan perundang-undangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pengangkutan bahan peledak, telah melakukan penetapan, pengamanan, kelayakan peralatan dan kendaraan untuk mengangkut, memindahkan, dan mengirim bahan peledak maupun yang berhubungan dengan pekerjaan peledakan, hasilnya telah memadai, namun kompetensi Pekerja yang yang menangani pengangkutan, pemindahan, dan pengiriman bahan peledak yang seluruhnya sesuai dengan peraturan perundang-undangan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pengangkutan bahan peledak, telah melakukan penetapan, pengamanan, kelayakan peralatan dan kendaraan untuk mengangkut, memindahkan, dan mengirim bahan peledak maupun yang berhubungan dengan pekerjaan peledakan, hasilnya telah memadai dan telah memiliki kompetensi Pekerja yang yang menangani pengangkutan, pemindahan, dan pengiriman bahan peledak yang seluruhnya sesuai dengan peraturan perundang-undangan. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, dan IUJP",
"IV.5.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melaksanakan pekerjaan peledakan sesuai peraturan perundang-undangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pekerjaan peledakan yang mencakup penanganan dan pengamanan peledakan mangkir, namun peralatan dan bahan yang digunakan belum sesuai, penyimpanan, pemeriksaan dan pemeliharaan peralatan belum memadai, dokumentasi hasil pemeriksaan peralatan peledakan belum memadai, dan Pekerja peledakan belum memiliki Kartu Izin Meledakkan/ Kartu Pekerja Peledakan yang sesuai.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pekerjaan peledakan yang mencakup penanganan dan pengamanan peledakan mangkir, telah menggunakan peralatan dan bahan yang digunakan yang sesuai, telah menyimpan, memeriksa dan memelihara, namun belum mendokumentasikan pemeliharaan peralatan secara memadai, dan Pekerja peledakan belum memiliki Kartu Izin Meledakkan/ Kartu Pekerja Peledakan yang sesuai.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pekerjaan peledakan yang mencakup penanganan dan pengamanan peledakan mangkir, telah menggunakan peralatan dan bahan yang digunakan yang sesuai, telah menyimpan, memeriksa dan memelihara, serta mendokumentasikan pemeliharaan peralatan secara memadai, namun Pekerja peledakan belum memiliki Kartu Izin Meledakkan/ Kartu Pekerja Peledakan yang sesuai.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP memiliki prosedur pekerjaan peledakan yang mencakup penanganan dan pengamanan peledakan mangkir, telah menggunakan peralatan dan bahan yang digunakan yang sesuai, telah menyimpan, memeriksa dan memelihara, serta mendokumentasikan pemeliharaan peralatan secara memadai, serta Pekerja peledakan telah memiliki Kartu Izin Meledakkan/ Kartu Pekerja Peledakan yang sesuai. f) N/A= kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, dan IUJP.",
"IV.6.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi dengan mempertimbangkan aspek Keselamatan Pertambangan pada tahap perancangan dan rekayasa terhadap sarana, prasarana, instalasi, peralatan Pertambangan, dan penambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi dengan mempertimbangkan aspek Keselamatan Pertambangan pada tahap perancangan dan rekayasa terhadap sarana, prasarana, instalasi, peralatan Pertambangan, dan penambangan, namun prosedur tersebut belum mencakup mengenai petugas yang memiliki kompetensi untuk melakukan verifikasi dan orang yang bertanggungjawab memberikan persetujuan, serta prosedur belum dilaksanakan dengan baik.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi dengan mempertimbangkan aspek Keselamatan Pertambangan pada tahap perancangan dan rekayasa terhadap sarana, prasarana, instalasi, peralatan Pertambangan, dan penambangan, yang telah mencakup mengenai petugas yang memiliki kompetensi untuk melakukan verifikasi dan orang yang bertanggungjawab memberikan persetujuan, namun prosedur tersebut belum dilaksanakan dengan baik.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi dengan mempertimbangkan aspek Keselamatan Pertambangan pada tahap perancangan dan rekayasa terhadap sarana, prasarana, instalasi, peralatan Pertambangan, dan penambangan, yang telah mencakup mengenai petugas yang memiliki kompetensi untuk melakukan verifikasi dan orang yang bertanggungjawab memberikan persetujuan, dan prosedur tersebut telah dilaksanakan dengan baik.",
"IV.6.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang mengatur perubahan dan modifikasi perancangan dan rekayasa.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang mengatur perubahan dan modifikasi perancangan dan rekayasa yang mempunyai risiko Keselamatan Pertambangan dan/atau mempunyai implikasi terhadap ketentuan peraturan perundang\u0002undangan diidentifikasi, didokumentasi, ditinjau ulang, dan disetujui oleh orang yang berwenang, namun prosedur tersebut belum mencakup mengenai petugas yang memiliki kompetensi untuk melakukan identifikasi dan tinjauan ulang, serta prosedur belum dilaksanakan dengan baik.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang mengatur perubahan dan modifikasi perancangan dan rekayasa yang mempunyai risiko Keselamatan Pertambangan dan/atau mempunyai implikasi terhadap ketentuan peraturan perundang\u0002undangan diidentifikasi, didokumentasi, ditinjau ulang, dan disetujui oleh orang yang berwenang, yang telah mencakup mengenai petugas yang memiliki kompetensi untuk melakukan identifikasi dan tinjauan ulang, namun prosedur tersebut belum dilaksanakan dengan baik.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang mengatur perubahan dan modifikasi perancangan dan rekayasa yang mempunyai risiko Keselamatan Pertambangan dan/atau mempunyai implikasi terhadap ketentuan peraturan perundang\u0002undangan diidentifikasi, didokumentasi, ditinjau ulang, dan disetujui oleh orang yang berwenang, yang telah mencakup mengenai petugas yang memiliki kompetensi untuk melakukan identifikasi dan tinjauan ulang, dan prosedur tersebut telah dilaksanakan dengan baik.",
"IV.7": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur pembelian yang terdokumentasi untuk menjamin bahwa spesifikasi teknik, persyaratan Keselamatan Pertambangan, serta ketentuan peraturan perundang-undangan menjadi pertimbangan utama dalam setiap keputusan untuk membeli sarana Pertambangan, bahan kimia, dan/atau jasa.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur pembelian yang terdokumentasi untuk menjamin bahwa spesifikasi teknik, persyaratan Keselamatan Pertambangan, serta ketentuan peraturan perundang-undangan menjadi pertimbangan utama dalam setiap keputusan untuk membeli sarana Pertambangan, bahan kimia, dan/ atau jasa, namun prosedur tersebut belum mencakup penetapan spesifikasi pembelian, proses seleksi pembelian, dan proses verifikasi kesesuaian, serta belum dilaksanakan dengan baik.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur pembelian yang terdokumentasi untuk menjamin bahwa spesifikasi teknik, persyaratan Keselamatan Pertambangan, serta ketentuan peraturan perundang-undangan menjadi pertimbangan utama dalam setiap keputusan untuk membeli sarana Pertambangan, bahan kimia, dan/atau jasa, yang telah mencakup penetapan spesifikasi pembelian, proses seleksi pembelian, dan proses verifikasi kesesuaian, namun prosedur tersebut belum dilaksanakan dengan baik.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur pembelian yang terdokumentasi untuk menjamin bahwa spesifikasi teknik, persyaratan Keselamatan Pertambangan, serta ketentuan peraturan perundang-undangan menjadi pertimbangan utama dalam setiap keputusan untuk membeli sarana Pertambangan, bahan kimia, dan/ atau jasa, yang telah mencakup penetapan spesifikasi pembelian, proses seleksi pembelian, dan proses verifikasi kesesuaian, dan prosedur tersebut telah dilaksanakan dengan baik, namun pada saat sarana Pertambangan, bahan kimia, dan/atau jasa diterima di ternpat kerja, namun pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum memberikan penjelasan kepada semua pihak terkait yang akan menggunakan sarana Pertambangan, bahan kimia, dan/atau jasa tersebut, terkait dengan identifikasi, penilaian, dan pengendalian risiko.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur pembelian yang terdokumentasi untuk menjamin bahwa spesifikasi teknik, persyaratan Keselamatan Pertambangan, serta ketentuan peraturan perundang-undangan menjadi pertimbangan utama dalam setiap keputusan untuk membeli sarana Pertambangan, bahan kimia, dan/atau jasa, yang telah mencakup penetapan spesifikasi pembelian, proses seleksi pembelian, dan proses verifikasi kesesuaian, dan prosedur tersebut telah dilaksanakan dengan baik, serta pada saat sarana Pertarnbangan, bahan kimia, dan/atau jasa diterima di tempat kerja, dan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memberikan penjelasan kepada semua pihak terkait yang akan menggunakan sarana Pertambangan, bahan kimia, dan/atau jasa tersebut, terkait dengan identifikasi, penilaian, dan pengendalian risiko.",
"IV.8.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai persyaratan, seleksi, dan penetapan perusahaan jasa Pertambangan untuk menjamin setiap perusahaan jasa Pertambangan memenuhi persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP.|1=Terdapat bukti yangmenunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai persyaratan, seleksi, dan penetapan perusahaan jasa Pertambangan untuk menjamin setiap perusahaan jasa Pertambangan memenuhi persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP, atau (2) kontrak kerja belum sepenuhnya memuat komitmen perusahaan jasa Pertambangan untuk mematuhi persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai persyaratan, seleksi, dan penetapan perusahaan jasa Pertambangan untuk menjamin setiap perusahaan jasa Pertambangan memenuhi persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP, dan (2) kontrak kerja telah sepenuhnya memuat komitmen perusahaan jasa Pertambangan untuk mematuhi persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP. d) NIA kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP karena tidak memiliki perusahaan jasa Pertambangan.",
"IV.8.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai tanggung jawab, pemantauan, dan pelaporan perusahaan jasa Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolaban dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai tanggung jawab, pemantauan, dan pelaporan perusahaan jasa Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum memastikan perusahaan jasa Pertambangan memiliki Pekerja yang memiliki bukti-bukti kompetensi sesuai dengan kebutuhan untuk melaksanakan pekerjaan yang ada dalam kontrak kerja, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolaban dan/atau Pemurnian, atau IUJP belum memastikan perusahaan jasa Pertambangan menggunakan seluruh sarana, prasarana, dan peralatan Pertambangan yang memiliki bukti-bukti kelayakan sesuai persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP, dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum menetapkan kewajiban kepada perusahaan jasa Pertambangan untuk melaporkan kepada KTT, PTL atau PJO mengenai pelaksanaan program Keselamatan Pertambangan secara berkala serta mengenai setiap nearmiss, kerusakan properti, kejadian berbahaya, cidera, dan sakit akibat kerja kepada KTT, PTL atau PJO.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai tanggung jawab, pemantauan, dan pelaporan perusahaan jasa Pertambangan, (2) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah memastikan perusahaan jasa Pertambangan memiliki Pekerja yang memiliki bukti-bukti kompetensi sesuai dengan kebutuhan untuk melaksanakan pekerjaan yang ada dalam kontrak kerja, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah memastikan perusahaan jasa Pertambangan menggunakan seluruh sarana, prasarana, dan peralatan Pertambangan yang memiliki bukti-bukti kelayakan sesuru persyaratan Keselamatan Pertambangan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP, dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan kewajiban kepada perusahaan jasa Pertambangan untuk melaporkan kepada KTT atau PTL mengenai pelaksanaan program Keselamatan Pertambangan secara berkala serta mengenai setiap nearmiss, kerusakan properti, kejadian berbahaya, cidera, dan sakit akibat kerja kepada KTT, PTL atau PJO. d) N/A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP karena tidak memiliki perusahaan jasa Pertambangan.",
"IV.8.3": "0=Tidak ada bukti yang menunjukkan pemegang pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai evaluasi perusahaan jasa Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai evaluasi perusahaan jasa Pertambangan, namun pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum melakukan evaluasi sesuai prosedur tersebut, dan belum memberikan umpan balik hasil evaluasi tersebut.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai evaluasi perusahaan jasa Pertambangan, dan pemegang pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melakukan evaluasi sesuai prosedur tersebut, serta memberikan umpan balik hasil evaluasi tersebut. d) NIA = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP karena tidak memiliki perusahaan jasa Pertambangan.",
"IV.9": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pengelolaan keadaan darurat.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan keadaan darurat, namun prosedur tersebut belum mencakup identifikasi dan penilaian potensi keadaan darurat, pencegahan keadaan darurat, kesiapsiagaan keadaan darurat, respon keadaan darurat, dan pemulihan keadaan darurat.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan keadaan darurat, dan telah mencakup identifikasi dan penilaian potensi keadaan darurat, pencegahan keadaan darurat, kesiapsiagaan keadaan darurat, respon keadaan darurat, dan pemulihan keadaan darurat, namun prosedur tersebut belum dilaksanakan dengan baik.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai pengelolaan keadaan darurat, dan telah mencakup identifikasi dan penilaian potensi keadaan darurat, pencegahan keadaan darurat, kesiapsiagaan keadaan darurat, respon keadaan darurat, dan pemulihan keadaan darurat, dan prosedur tersebut telah dilaksanakan dengan baik.",
"IV.10": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan penyediaan dan penyiapan pertolongan pertama pada kecelakaan|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai penyediaan dan penyiapan pertolongan pertama pada kecelakaan, namun prosedur tersebut belum mencakup petugas P3K, kotak P3K, isi kotak P3K, dan pencatatan penggunaan isi kotak P3K.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai penyediaan dan penyiapan pertolongan pertama pada kecelakaan yang telah mencakup petugas P3K, kotak P3K, isi kotak P3K, dan pencatatan penggunaan isi kotak P3K, namun prosedur tersebut belum dilaksanakan dengan baik.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan prosedur yang terdokumentasi mengenai penyediaan dan penyiapan pertolongan pertama pada kecelakaan yang telah mencakup petugas P3K, kotak P3K, isi kotak P3K, dan pencatatan penggunaan isi kotak P3K, dan prosedur tersebut telah dilaksanakan dengan baik.",
"IV.11": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengkomunikasikan keselamatan di luar pekerjaan kepada semua Pekerja dan keluarganya.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengkomunikasikan keselamatan di luar pekerjaan kepada semua Pekerja dan keluarganya, namun materi promosi dan kegiatan keselamatan di luar pekerjaan belum sepenuhnya didokumentasikan dan belum dilakukan di seluruh departemen/bagian dari Pekerja.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengkomunikasikan keselamatan di luar pekerjaan kepada semua Pekerja dan keluarganya, dan materi promosi dan kegiatan keselamatan di luar pekerjaan telah didokumentasikan, namun belum dilakukan di seluruh departemen/bagian dari Pekerja.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mengkomunikasikan keselamatan di luar pekerjaan kepada semua Pekerja dan keluarganya, dan materi promosi dan kegiatan keselamatan di luar pekerjaan telah didokumentasikan, dan telah dilakukan di seluruh departemen/bagian dari Pekerja.",
"V.1.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan, (2) prosedur tersebut belum memadai (belum menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai), dan (3) pelaksanaan pemantauan dan pengukuran tujuan, sasaran, dan program Keselamatan Pertambangan belum seluruhnya dilaksanakan sesuai prosedur.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan, (2) prosedur tersebut telah menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, dan (3) pelaksanaan pemantauan dan pengukuran tujuan, sasaran, dan program Keselamatan Pertambangan belum seluruhnya dilaksanakan sesuai prosedur.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan, (2) prosedur tersebut telah menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (3) pelaksanaan pemantauan dan pengukuran tujuan, sasaran, dan program Keselamatan Pertambangan telah seluruhnya dilaksanakan sesuai prosedur, dan (4) hasil pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan belum seluruhnya didokumentasikan, dievaluasi, dan dibuat rencana pelaksanaan perbaikan atau tindak lanjutnya.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan, (2) prosedur tersebut telah menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (3) pelaksanaan pemantauan dan pengukuran tujuan, sasaran, dan program Keselamatan Pertambangan telah seluruhnya dilaksanakan sesuai prosedur, dan (4) hasil pemantauan dan pengukuran pencapaian tujuan, sasaran, dan program Keselamatan Pertambangan telah seluruhnya didokumentasikan, dievaluasi, dan dibuat rencana pelaksanaan perbaikan atau tindak lanjutnya.",
"V.1.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan pengukuran kinerja pengelolaan lingkungan kerja oleh petugas higiene industri yang ditetapkan Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan lingkungan kerja yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan lingkungan kerja belum dilaksanakan sesuai prosedur, (3) pemantauan dan pengukuran pengelolaan lingkungan kerja belum dilaksanakan oleh petugas higiene industri, dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan lingkungan kerja yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai. (2) pemantauan, pengukuran, dan evaluasi pengelolaan lingkungan kerja telah dilaksanakan sesuai prosedur. (3) pemantauan dan pengukuran pengelolaan lingkungan kerja telah dilaksanakan oleh petugas higiene industri. (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan lingkungan kerja yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai. (2) pemantauan, pengukuran, dan evaluasi pengelolaan lingkungan kerja telah dilaksanakan sesuai prosedur. (3) pemantauan dan pengukuran pengelolaan lingkungan kerja telah dilaksanakan oleh petugas higiene industri. (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi. (5) sebagian tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan lingkungan kerja yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai. (2) pemantauan, pengukuran, dan evaluasi pengelolaan lingkungan kerja telah dilaksanakan sesuai prosedur. (3) pemantauan dan pengukuran pengelolaan lingkungan kerja telah dilaksanakan oleh petugas higiene industri. (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi. (5) seluruh tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.",
"V.1.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan pengukuran kinerja pengelolaan kesehatan kerja Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan kesehatan kerja Pertambangan, (2) pemantauan, pengukuran, dan evaluasi pengelolaan kesehatan kerja belum dilaksanakan sesuai prosedur, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan kesehatan kerja Pertambangan, (2) pemantauan, pengukuran, dan evaluasi pengelolaan kesehatan kerja Pertambangan telah dilaksanakan sesuai prosedur, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan kesehatan kerja Pertambangan, (2) pemantauan, pengukuran, dan evaluasi pengelolaan kesehatan kerja Pertambangan telah dilaksanakan sesuai prosedur, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi, dan (4) sebagian tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan kesehatan kerja Pertambangan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan kesehatan kerja Pertambangan telah dilaksanakan sesuai prosedur, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi, dan (4) seluruh tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.",
"V.1.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan pemantauan dan pengukuran kinerja pengelolaan Keselamatan Operasi Pertambangan oleh Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan Keselamatan Operasi Pertambangan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan Keselamatan Operasi Pertambangan belum dilaksanakan sesuai prosedur, (3) pemantauan dan pengukuran pengelolaan Keselamatan Operasi Pertambangan belum dilaksanakan oleh Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi, dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan Keselamatan Operasi Pertambangan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan Keselamatan Operasi Pertambangan telah dilaksanakan sesuai prosedur, (3) pemantauan dan pengukuran pengelolaan Keselamatan Operasi Pertambangan telah dilaksanakan oleh Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi, dan (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan Keselamatan Operasi Pertambangan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan Keselamatan Operasi Pertambangan telah dilaksanakan sesuai prosedur, (3) pemantauan dan pengukuran pengelolaan Keselamatan Operasi Pertambangan telah dilaksanakan oleh Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi, (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian,IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi, dan (5) sebagian tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan Keselamatan Operasi Pertambangan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan Keselamatan Operasi Pertambangan telah dilaksanakan sesuai prosedur, (3) pemantauan dan pengukuran pengelolaan keselamatan operasi Pertambangan telah dilaksanakan oleh Tenaga Teknis Pertambangan yang Berkompeten di bidang Keselamatan Operasi, (4) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi, dan (5) seluruh tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.",
"V.1.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah melakukan pemantauan dan pengukuran kinerja pengelolaan bahan peledak dan peledakan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan bahan peledak dan peledakan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan bahan peledak dan peledakan belum dilaksanakan sesuai prosedur, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan bahan peledak dan peledakan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan bahan peledak dan peledakan telah dilaksanakan sesuai prosedur, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP belum menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan bahan peledak dan peledakan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan bahan peledak dan peledakan telah dilaksanakan sesuai prosedur, (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi, dan (4) sebagian tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pemantauan, pengukuran kinerja, evaluasi, dan tindak lanjut pengelolaan bahan peledak dan peledakan yang menjelaskan metode, frekuensi, ruang lingkup, dan peralatan yang sesuai, (2) pemantauan, pengukuran, dan evaluasi pengelolaan bahan peledak dan peledakan telah dilaksanakan sesuai prosedur, dan (3) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IUJP telah menetapkan rencana tindak lanjut dan perbaikan berdasarkan hasil evaluasi. (4) seluruh tindak lanjut dan perbaikan berdasarkan hasil evaluasi telah dilaksanakan. f) N / A = kriteria audit tidak dapat diaplikasikan dengan proses yang ada di Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP",
"V.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan inspeksi pelaksanaan Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan, b) prosedur inspeksi Keselamatan Pertambangan belum memadai (belum menjelaskan tujuan, jenis, pelaksana, objek, jadwal dan frekuensi, lembar periksa, peralatan, metode atau tata cara, pelaksanaan, klasifikasi bahaya, laporan, tindak lanjut, evaluasi, dan dokumentasi yang sesuai), dan c) berdasarkan evaluasi, pelaksanaan inspeksi Keselamatan Pertambangan belum dilaksanakan sesuai prosedur.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan, b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan yang menjelaskan tujuan, jenis, pelaksana, objek, jadwal dan frekuensi, lembar periksa, peralatan, metode atau tata cara, pelaksanaan, klasifikasi bahaya, laporan, tindak lanjut, evaluasi, dan dokumentasi yang sesuai, dan c) berdasarkan evaluasi, pelaksanaan inspeksi KeselamatanPertambangan belum dilaksanakan sesuai prosedur.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan, b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan yang menjelaskan tujuan, jenis, pelaksana, objek, jadwal dan frekuensi, lembar periksa, peralatan, metode atau tata cara, pelaksanaan, klasifikasi bahaya, laporan, tindak lanjut, evaluasi, dan dokumentasi yang sesuai), c) berdasarkan evaluasi, pelaksanaan inspeksi Keselamatan Pertambangan telah sebagian dilaksanakan sesuai prosedur, dan d) hasil inspeksi Keselamatan Pertambangan belum seluruhnya didokumentasikan dan dibuat rencana pelaksanaan perbaikan atau tindak lanjutnya.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan, b) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur inspeksi Keselamatan Pertambangan yang menjelaskan tujuan, jenis, pelaksana, objek, jadwal dan frekuensi, lembar periksa, peralatan, metode atau tata cara, pelaksanaan, klasifikasi bahaya, laporan, tindak lanjut, evaluasi, dan dokumentasi yang sesuai), c) berdasarkan evaluasi, pelaksanaan inspeksi Keselamatan Pertambangan telah dilaksanakan sesuai prosedur, d) hasil inspeksi Keselamatan seluruhnya didokumentasikan Pertambangan telah dan dibuat rencana pelaksanaan perbaikan atau tindak lanjutnya, dan e) rencana perbaikan atas hasil inspeksi Keselamatan Pertambangan tersebut telah dilaksanakan.",
"V.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang-undangan dan persyaratan lainnya yang terkait.|1=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait, b) prosedur tersebut belum memadai, c) pelaksanaan evaluasi tersebut belum dilaksanakan sesuai prosedur, dan d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menyusun rencana dan pelaksanaan tindak lanjut berdasarkan hasil evaluasi.|2=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait, b) prosedur tersebut telah memadai, c) pelaksanaan evaluasi tersebut belum dilaksanakan sesuai prosedur, dan d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP belum menyusun rencana dan pelaksanaan tindak lanjut berdasarkan hasil evaluasi.|3=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait, b) prosedur tersebut telah memadai, c) pelaksanaan evaluasi tersebut telah dilaksanakan sesuai prosedur, d) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun rencana dan pelaksanaan tindak lanjut berdasarkan hasil evaluasi, dan e) sebagian rencana pelaksanaan perbaikan atau tindak lanjut hasil perbaikan telah ditindaklanjuti.|4=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk melakukan evaluasi kepatuhan terhadap ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait, b) prosedur tersebut telah memadai, c) pelaksanaan evaluasi tersebut telah dilaksanakan sesuai prosedur, d) Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun rencana dan pelaksanaan tindak lanjut berdasarkan hasil evaluasi, dan e) seluruh rencana pelaksanaan perbaikan atau tindak lanjut hasil perbaikan telah ditindaklanjuti.",
"V.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dan menindaklanjuti hasillaporan dari penyelidikan kecelakaan, Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan PenyakitAkibat Kerja.|1=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur penyelidikan kecelakaan, Bejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, b) prosedur tersebut belum memadai, c) pelaksanaan penyelidikan kecelakaan, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja belum dilaksanakan sesuai prosedur, dan d) pelaksanaan tersebut belum seluruhnya didokumentasikan, dikomunikasikan dan dibuat rencana pelaksanaan tindakan koreksi serta pemantauan tindak lanjutnya.|2=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur penyelidikan kecelakaan, Bejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, b) prosedur tersebut telah meliputi pelaporan awal, pengamanan lokasi dan barang bukti di tempat kejadian, pembentukan tim penyelidikan, tahapan penyelidikan, tahap pemantauan dan tahap evaluasi penyelidikan kecelakaan atau KejadianBerbahaya, c) pelaksanaan penyelidikan kecelakaan, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja belum sepenuhnya dilaksanakan sesuai prosedur, dan d) pelaksanaan tersebut belum seluruhnya didokumentasikan, dikomunikasikan dan dibuat rencana pelaksanaan tindakan koreksi serta pemantauan tindak lanjutnya.|3=Terdapat bukti yang menunjukkan: a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur penyelidikan kecelakaan, Bejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit AkibatKerja, b) prosedur tersebut telah meliputi pelaporan awal, pengamanan lokasi dan barang bukti di tempat kejadian, pembentukan tim penyelidikan, tahapan penyelidikan, tahap pemantauan dan tahap evaluasi penyelidikan kecelakaan atau Kejadian Berbahaya, c) pelaksanaan penyelidikan kecelakaan, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja telah dilaksanakan sesuai prosedur, dan d) pelaksanaan tersebut belum seluruhnya didokumentasikan, dikomunikasikan rencana pelaksanaan tindakan pemantauan tindak lanjutnya.|4=Terdapat bukti yang menunjukkan: dan dibuat koreksi serta a) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur penyelidikan kecelakaan, Bejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, b) prosedur tersebut telah meliputi pelaporan awal, pengamanan lokasi dan barang bukti di ternpat kejadian, pembentukan tim penyelidikan, tahapan penyelidikan, tahap pemantauan dan tahap evaluasi penyelidikan kecelakaan atau KejadianBerbahaya, c) pelaksanaan penyelidikan kecelakaan, kejadian berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja telah dilaksanakan sesuai prosedur, d) pelaksanaan tersebut telah seluruhnya didokumentasikan, dikomunikasikan edukasi, dan sebagai bentuk e) tindakan koreksi telah seluruhnya dilaksanakan.",
"V.5.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku tambang.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku tambang, dengan kondisi: (1) evaluasi belum seluruhnya mencakup pelaksanaan perintah, larangan, petunjuk, serta pemberitahuan dari KaIT dan Inspektur Tambang, pendaftaran\u0002pendaftaran yang dipersyaratkan dalam ketentuan peraturan perundang-undangan, (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum melaksanakan larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang, dan/atau KTT atau PTL belum mencatat hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku tambang, dengan kondisi: (1) evaluasi telah mencakup pelaksanaan perintah, larangan, petunjuk, serta pemberitahuan dari KaIT dan Inspektur Tambang, pendaftaran-pendaftaran yang dipersyaratkan dalam ketentuan peraturan perundang-undangan, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum melaksanakan larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang, dan/atau KTT atau PTL belum mencatat hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku tambang, dengan kondisi: (1) evaluasi telah mencakup pelaksanaan perintah, larangan, petunjuk, serta pemberitahuan dari KaIT dan Inspektur Tambang, pendaftaran-pendaftaran yang dipersyaratkan dalam ketentuan peraturan perundang-undangan, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PrL belum melaksanakan larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang, dan/atau KTT atau PTL belum mencatat hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku tambang, dengan kondisi: (1) evaluasi telah mencakup pelaksanaan perintah, larangan, petunjuk, serta pemberitahuan dari KaIT dan Inspektur Tambang, pendaftaran-pendaftaran yang dipersyaratkan dalam ketentuan peraturan perundang-undangan, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL telah melaksanakan larangan, perintah, dan petunjuk Inspektur Tambang dalam buku tambang, dan/atau KTT atau PTL telah mencatat hal-hal yang diwajibkan untuk didaftarkan di buku tambang berdasarkan ketentuan peraturan perundangan.",
"V.5.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku daftar kecelakaan tambang.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku daftar kecelakaan tambang, dengan kondisi: (1) evaluasi belum mencakup nomor urut kecelakaan tambang untuk 1 (satu) korban dengan 1 (satu) penomoran; waktu, hari, dan jam kecelakaan; tempat kecelakaan; nama, jenis kelamin, dan umur dari korban kecelakaan; jabatan dan berapa lama dipegang oleh orang yang mendapat kecelakaan; sifat kecelakaan; pekerjaan yang sedang dilakukan pada saat kecelakaan; saksi-saksi kecelakaan; uraian tentang kecelakaan dan sebab-sebabnya yang dibuat dan ditandatangani oleh KTT atau PTL atau orang yang ditunjuk; dan waktu dilaporkan kepada KaIT, (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum seluruhnya mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku daftar kecelakaan tambang, dengan kondisi: (1) evaluasi telah mencakup nomor urut kecelakaan tambang untuk 1 (satu) korban dengan 1 (satu) penomoran; waktu, hari, dan jam kecelakaan; tempat kecelakaan; nama, jenis kelamin, dan umur dari korban kecelakaan; jabatan dan berapa lama dipegang oleh orang yang mendapat kecelakaan; sifat kecelakaan; pekerjaan yang sedang dilakukan pada saat kecelakaan; saksi-saksi kecelakaan; urman tentang kecelakaan dan sebab-sebabnya yang dibuat dan ditandatangani oleh KTT atau PTL atau orang yang ditunjuk; dan waktu dilaporkan kepada KaIT, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, da (4) berdasarkan hasil evaluasi, KTT atau PTL belum seluruhnya mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku daftar kecelakaan tambang, dengan kondisi: (1) evaluasi telah mencakup nomor urut kecelakaan tambang untuk 1 (satu) korban dengan 1 (satu) penomoran; waktu, hari, dan jam kecelakaan; tempat kecelakaan; nama, jenis kelamin, dan umur dari korban kecelakaan; jabatan dan berapa lama dipegang oleh orang yang mendapat kecelakaan; sifat kecelakaan; pekerjaan yang sedang dilakukan pada saat kecelakaan; saksi-saksi kecelakaan; uraian tentang kecelakaan dan sebab-sebabnya yang dibuat dan ditandatangani oleh KTT atau PTL atau orang yang ditunjuk; dan waktu dilaporkan kepada KaIT, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum seluruhnya mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pengelolaan buku daftar kecelakaan tambang, dengan kondisi: (1) evaluasi telah mencakup nomor urut kecelakaan tambang untuk 1 (satu) korban dengan 1 (satu) penomoran; waktu, hari, dan jam kecelakaan; tempat kecelakaan; nama, jenis kelamin, dan umur dari korban kecelakaan; jabatan dan berapa lama dipegang oleh orang yang mendapat kecelakaan; sifat kecelakaan; pekerjaan yang sedang dilakukan pada saat kecelakaan; saksi-saksi kecelakaan; uraian tentang kecelakaan dan sebab-sebabnya yang dibuat dan ditandatangani oleh KTT atau PTL atau orang yang ditunjuk; dan waktu dilaporkan kepada KaIT, (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, (4) berdasarkan hasil evaluasi, KTT atau PTL telah mendaftarkan setiap kecelakaan tambang yang berakibat cidera ringan, berat, dan mati Uika ada) dalam buku daftar kecelakaan tambang.",
"V.5.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi pelaporan Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi pelaporan Keselamatan Pertambangan, dengan kondisi: (1) evaluasi belum mencakup ketepatan waktu penyampaian laporan, kesesuaian isi laporan, dan isi laporan. (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT, pelaporan belum sesuai format yang ditetapkan ketentuan peraturan perundang-undangan, dan penyampaian laporan tidak memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang\u0002undangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pelaporan Keselamatan Pertambangan, dengan kondisi: (1) evaluasi telah mencakup ketepatan waktu penyampaian laporan, kesesuaian isi laporan, dan isi laporan. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT, pelaporan belum sesuai format yang ditetapkan ketentuan peraturan perundang-undangan, dan penyampaian laporan tidak memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang\u0002undangan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pelaporan Keselamatan Pertambangan, dengan kondisi: (1) evaluasi telah mencakup ketepatan waktu penyampaian laporan, kesesuaian isi laporan, dan isi laporan. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT, pelaporan belum sesuai format yang ditetapkan ketentuan peraturan perundang-undangan, dan penyampaian laporan tidak memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang\u0002undangan|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR telah melakukan evaluasi pelaporan Keselamatan Pertambangan, dengan kondisi: (1) evaluasi telah mencakup ketepatan waktu penyampaian laporan, kesesuaian isi laporan, dan isi laporan. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL telah menyampaikan seluruh laporan tertulis aspek Keselamatan Pertambangan kepada KaIT, pelaporan telah sesuai format yang ditetapkan ketentuan peraturan perundang-undangan, dan penyampaian laporan telah memenuhi tata waktu yang ditetapkan sesuai ketentuan peraturan perundang\u0002undangan",
"V.5.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, dengan kondisi: (1) evaluasi belum mencakup kesesuaian isi, kesesuaian format, hasil analisis terhadap penyebab kejadian, dan pelaksanaan tindak lanjut. (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KIT, PTL, atau PJO belum mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja dengan menggunakan format khusus yang ditentukan oleh KaIT.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, dengan kondisi: (1) evaluasi telah mencakup kesesuaian isi, kesesuaian format, hasil analisis terhadap penyebab kejadian, dan pelaksanaan tindak lanjut. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi belum ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT, PTL, atau PJO belum mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja dengan menggunakan format khusus yang ditentukan oleh KaIT|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, dengan kondisi: (1) evaluasi telah mencakup kesesuaian isi, kesesuaian format, hasil analisis terhadap penyebab kejadian, dan pelaksanaan tindak lanjut. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KIT, PTL, atau PJO belum mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja dengan menggunakan format khusus yang ditentukan oleh KaIT.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja, dengan kondisi: (1) evaluasi telah mencakup kesesuaian isi, kesesuaian format, hasil analisis terhadap penyebab kejadian, dan pelaksanaan tindak lanjut. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, (3) hasil evaluasi telah ditindaklanjuti, dan (4) berdasarkan hasil evaluasi, KTT atau PTL belum mendokumentasikan sebagian Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan Penyakit Akibat Kerja telah menggunakan format khusus yang ditentukan oleh KaIT.",
"V.5.5": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang\u0002undangan serta persyaratan lainnya.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang\u0002undangan serta persyaratan lainnya, dengan kondisi: (1) evaluasi belum mencakup tingkat pemenuhan persyaratan dan pelaksanaan tindak lanjut. (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, dan (3) hasil evaluasi belum ditindaklanjuti sepenuhnya|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang\u0002undangan serta persyaratan lainnya, dengan kondisi: (1) evaluasi telah mencakup tingkat pemenuhan persyaratan dan pelaksanaan tindak lanjut. (2) evaluasi belum dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, dan (3) hasil evaluasi belum ditindaklanjuti sepenuhnya.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang\u0002undangan serta persyaratan lainnya, dengan kondisi: (1) evaluasi telah mencakup tingkat pemenuhan persyaratan dan pelaksanaan tindak lanjut. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, dan (3) hasil evaluasi belum ditindaklanjutisepenuhnya|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan evaluasi dokumen dan laporan pemenuhan kompetensi sesuai ketentuan peraturan perundang\u0002undangan serta persyaratan lainnya, dengan kondisi: (1) evaluasi telah mencakup tingkat pemenuhan persyaratan dan pelaksanaan tindak lanjut. (2) evaluasi telah dilakukan paling sedikit 1 (satu) kali dalam jangka waktu 6 (enam) bulan, dan (3) hasil evaluasi telah ditindaklanjuti sepenuhnya",
"V.6": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian paling sedikit 1 (satu) kali dalam jangka waktu 1 (satu) tahun.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) prosedur pelaksanaan audit internal belum memadai, dan (2) pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian belum dilaksanakan sesuai prosedur.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) prosedur pelaksanaan audit internal telah meliputi ruang lingkup, frekuensi, metodologi, kompetensi auditor, tanggung jawab dan persyaratan pelaksanaan audit, serta pelaporan hasil audit, dan (2) pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian belum dilaksanakan sesuai prosedur.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) prosedur pelaksanaan audit internal telah meliputi ruang lingkup, frekuensi, metodologi, kompetensi auditor, tanggung jawab dan persyaratan pelaksanaan audit, serta pelaporan hasil audit, (2) pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian telah dilaksanakan sesuai prosedur, dan (3) hasil audit belum seluruhnya didokumentasikan dan dibuat rencana pelaksanaan tindak lanjutnya.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) prosedur pelaksanaan audit internal telah meliputi ruang lingkup, frekuensi, metodologi, kompetensi auditor, tanggung jawab dan persyaratan pelaksanaan audit, serta pelaporan hasil audit, (2) pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian telah dilaksanakan sesuai prosedur, dan (3) hasil audit telah seluruhnya didokumentasikan dan dibuat rencana pelaksanaan tindak lanjutnya, dan rencana tersebut telah dilaksanakan.",
"V.7": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki rencana perbaikan dan tindak lanjut ketidaksesuaian terhadap standar kerja, praktik kerja, prosedur kerja, persyaratan dalam ketentuan peraturan perundang-undangan, dan persyaratan-persyaratan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian yang dapat menyebabkan cidera atau penyakit, kerusakan sarana, prasarana, instalasi, dan peralatan Pertambangan, dan/atau kerusakan lingkungan kerja Pertambangan.|1=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk menindaklanjuti ketidaksesuaian, namun prosedur tersebut belum memadai, dan (2) pelaksanaan perencanaan perbaikan dan tindak lanjut tersebut belum dilaksanakan sesuai prosedur.|2=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk menindaklanjuti ketidaksesuaian yang telah mencakup identifikasi dan perbaikan ketidaksesuaian, analisis penyebab ketidaksesuaian, evaluasi kebutuhan tindakan untuk mencegah ketidaksesuaian, catatan dan komunikasi hasil tindakan perbaikan dan pencegahan, dan evaluasi efektifitas tindakan perbaikan dan pencegahan, dan (2) pelaksanaan perencanaan perbaikan dan tindak lanjut tersebut belum dilaksanakan sesuai prosedur.|3=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk menindaklanjuti ketidaksesuaian yang telah mencakup identifikasi dan ketidaksesuaian, analisis perbaikan penyebab ketidaksesuaian, evaluasi kebutuhan tindakan untuk mencegah ketidaksesuaian, catatan dan komunikasi hasil tindakan perbaikan dan pencegahan, dan evaluasi efektifitas tindakan perbaikan dan pencegahan, (2) pelaksanaan perencanaan perbaikan dan tindak lanjut telah dilaksanakan sesuai prosedur, dan (3) perbaikan dan tindak lanjut belum seluruhnya didokumentasikan dan dilaksanakan sesuai perencanaan.|4=Terdapat bukti yang menunjukkan: (1) pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah memiliki prosedur untuk menindaklanjuti ketidaksesuaian yang telah mencakup identifikasi dan perbaikan ketidaksesuaian, analisis penyebab ketidaksesuaian, evaluasi kebutuhan tindakan untuk mencegah ketidaksesuaian, catatan dan komunikasi hasil tindakan perbaikan dan pencegahan, dan evaluasi efektifitas tindakan perbaikan dan pencegahan, (2) pelaksanaan perencanaan perbaikan dan tindak lanjut telah dilaksanakan sesuai prosedur, dan (3) perbaikan dan tindak lanjut telah seluruhnya didokumentasikan dan dilaksanakan sesuai perencanaan.",
"VI.1": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan manual SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan manual SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) manual SMKP belum mencakup ruang lingkup SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, prosedur terdokumentasi yang ditetapkan untuk SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan uraian dari interaksi antara elemen-elemen dalam SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dan acuan dokumen dari elemen terkait; dan (2) manual SMKP belum disahkan oleh manajemen Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan manual SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) manual SMKP telah mencakup ruang lingkup SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, prosedur terdokumentasi yang ditetapkan untuk SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan uraian dari interaksi antara elemen-elemen dalam SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dan acuan dokumen dari elemen terkait; (2) manual SMKP telah disahkan oleh manajemen Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP; (3) manual SMKP belum disosialisasikan kepada seluruh departemen/bagian dari Pekerja; dan (4) manual SMKP belum secara konsisten digunakan dalam penyusunan dokumen level selanjutnya.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan manual SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) manual SMKP telah mencakup ruang lingkup SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, prosedur terdokumentasi yang ditetapkan untuk SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan uraian dari interaksi antara elemen-elemen dalam SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dan acuan dokumen dari elemen terkait; (2) manual SMKP telah disahkan oleh manajemen Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP; (3) manual SMKP telah disosialisasikan kepada seluruh departemenjbagian dari Pekerja; dan (4) manual SMKP belum secara konsisten digunakan dalam penyusunan dokumen level selanjutnya.|4=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan manual SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) manual SMKP telah mencakup ruang lingkup SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, prosedur terdokumentasi yang ditetapkan untuk SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dan uraian dari interaksi antara elemen-elemen dalam SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dan acuan dokumen dari elemen terkait; (2) manual SMKP telah disahkan oleh manajemen Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP; (3) manual SMKP telah disosialisasikan kepada seluruh departemen/bagian dari Pekerja; dan (4) manual SMKP telah secara konsisten digunakan dalam penyusunan dokumen level selanjutnya.",
"VI.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, menerapkan, dan mendokumentasikan prosedur pengendalian dokumen Keselamatan Pertambangan oleh personel yang ditunjuk oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian dokumen Keselamatan Pertambangan, dengan kondisi: (1) prosedur pengendalian dokumen belum memadai; dan (2) prosedur pengendalian dokumen belum diterapkan secara konsisten oleh personel yang ditunjuk oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian dokumen Keselamatan Pertambangan, dengan kondisi: (1) prosedur pengendalian dokumen telah meliputi persetujuan pengeluaranjpenerbitan dan pengendalian dokumen, perubahan dan modifikasi dokumen, dan identifikasi dan pengelolaan dokumen yang berasal dari luar yang terkait; dan (2) prosedur pengendalian dokumen belum diterapkan secara konsisten oleh personel yang ditunjuk oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian dokumen Keselamatan Pertambangan, dengan kondisi: (1) prosedur pengendalian dokumen telah meliputi persetujuan pengeluaranjpenerbitan dan pengendalian dokumen, perubahan dan modifikasi dokumen, dan identifikasi dan pengelolaan dokumen yang berasal dari luar yang terkait, dan (2) prosedur pengendalian dokumen telah diterapkan secara konsisten oleh personel yang ditunjuk oleh Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP.",
"VI.3": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, menerapkan, dan mendokumentasikan prosedur pengendalian rekaman Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian rekaman Keselamatan Pertambangan, dengan kondisi: 1) prosedur pengendalian rekaman belum memadai; 2) prosedur pengendalian rekaman belum diterapkan secara konsisten; dan 3) rekaman Keselamatan Pertambangan belum didokumentasikan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian rekaman Keselamatan Pertambangan, dengan kondisi: (1) prosedur pengendalian rekaman telah meliputi proses identifikasi, penyimpanan, perlindungan, akses, penentuan masa simpan, dan pemusnahan rekaman; (2) prosedur pengendalian rekaman belum diterapkan secara konsisten; dan (3) rekaman Keselamatan Pertambangan belum didokumentasikan.|3=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menyusun, menetapkan, dan mendokumentasikan prosedur pengendalian rekaman Keselamatan Pertambangan, dengan kondisi: (1) prosedur pengendalian rekaman telah meliputi proses identifikasi, penyimpanan, perlindungan, akses, penentuan masa simpan, dan pemusnahan rekaman; (2) prosedur pengendalian rekaman telah diterapkan secara konsisten; dan (3) rekaman Keselamatan Pertambangan telah didokumentasikan dengan konsisten sehingga tetap dapat dibaca, diidentifikasi,dan ditelusuri.",
"VI.4": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan jenis dokumen dan rekaman sesuai dengan elemen-elemen SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan jenis dokumen dan rekaman, namun belum mencakup seluruh elemen-elemen SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menetapkan jenis dokumen dan rekaman yang telah mencakup seluruh elemen-elemen SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.",
"VII.1": "0=Tidak ada bukti yang menunjukkan manajemen tertinggi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan manajemen terhadap penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian secara terencana dan berkala paling sedikit 1 (satu) tahun sekali yang hasilnya didokumentasikan.|1=Terdapat bukti yang menunjukkan manajemen pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan manajemen terhadap penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) tidak dilakukan oleh pimpinan tertinggi; dan (2) tidak dilakukan secara terencana dan berkala.|2=Terdapat bukti yang menunjukkan manajemen Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan manajemen terhadap penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) tidak dilakukan oleh pimpinan tertinggi; dan (2) dilakukan secara terencana dan berkala.|3=Terdapat bukti yang menunjukkan manajemen pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan manajemen terhadap penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) dilakukan oleh pimpinan tertinggi; dan (2) tidak dilakukan secara terencana dan berkala.|4=Terdapat bukti yang menunjukkan manajemen pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melakukan tinjauan manajemen terhadap penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian, dengan kondisi: (1) dilakukan oleh pimpinan tertinggi; dan (2) dilakukan secara terencana dan berkala paling sedikit 1 (satu) tahun sekali dan hasilnya didokumentasikan.",
"VII.2": "0=Tidak ada bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan catatan hasil tinjauan manajemen.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan catatan hasil tinjauan manajemen, namun masukan tinjauan manajemen berdasarkan catatan tersebut belum memadai.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah mendokumentasikan catatan hasil tinjauan manajemen, dan masukan tinjauan manajemen berdasarkan catatan tersebut telah memadai (mencakup masukan mengenai kebijakan Keselamatan Pertambangan, hasil audit penerapan SMKP Minerba, daftar risiko, hasil evaluasi kepatuhan terhadap ketentuan peraturan perundang\u0002undangan dan persyaratan lainnya yang terkait, tindak lanjut terhadap tinjauan manajeman sebelumnya, hasil dari partisipasi dan konsultasi, komunikasi yang berhubungan dengan pihak eksternal terkait, termasuk keluhan-keluhan, tingkat pencapaian kinerja Keselamatan Pertambangan termasuk tuj uan, sasaran, dan program, status penyelidikan kecelakaan, Kejadian Berbahaya, kejadian akibat tenaga kerja, dan Penyakit Akibat Kerja, tindakan perbaikan, dan pencegahan, perubahan yang terjadi, termasuk peraturan perundang\u0002undangan dan struktur organisasi Keselamatan Pertambangan, dan rekomendasi peningkatan Keselamatan Pertambangan.",
"VII.3": "0=Tidak ada bukti yang menunjukkan keluaran dari tinjauan manajemen Keselamatan Pertambangan telah menghasilkan keputusan dan tindakan yang berhubungan dengan efektifitas sistem manajemen dan kegiatanfprosesnya, peningkatan kinerja Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan keluaran dari tinjauan manajemen Keselamatan Pertambangan telah menghasilkan keputusan dan tindakan yang berhubungan dengan efektifitas sistem manajemen dan kegiatanfprosesnya, peningkatan kinerja Keselamatan Pertambangan, namun belum sepenuhnya mempertimbangkan kebijakan Keselamatan Pertambangan, kinerja Keselamatan Pertambangan, sumber daya, dan elemen-elemen lain SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.|2=Terdapat bukti yang menunjukkan keluaran dari tinjauan manajemen Keselamatan Pertambangan telah menghasilkan keputusan dan tindakan yang berhubungan dengan efektifitas sistem manajemen dan kegiatan/ prosesnya, peningkatan kinerja Keselamatan Pertambangan, dan telah sepenuhnya mempertimbangkan kebijakan Keselamatan Pertambangan, kinerja Keselamatan Pertambangan, sumber daya, dan elemen-elemen lain SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian.",
"VII.4": "0=Tidak ada bukti yang menunjukkan perusahan telah melakukan pencatatan, pendokumentasian, pelaporan hasil tinjauan manajemen kepada pihak-pihak yang berkepentingan dan belum dilakukan komunikasi kepada yang memerlukannya.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah dilakukan pencatatan, pendokumentasian, pelaporan hasil tinjauan manajemen kepada pihak-pihak yang berkepentingan, namun belum dilakukan komunikasi kepada yang memerlukannya.|2=Terdapat bukti yang menunjukkan telah dilakukan pencatatan, pendokumentasian, pelaporan hasil tinjauan manajemen kepada pihak-pihak yang berkepentingan dan telah dilakukan komunikasi kepada yang memerlukannya.",
"VII.5": "0=Tidak ada bukti yang menunjukkan perusahan telah melaksanakan peningkatan kinerja dalam hal terjadi perubahan peraturan perundang-undangan, adanya tuntutan dari pemangku kepentingan, adanya perubahan bisnis pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, terjadi perubahan struktur organisasi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, adanya perkembangan pemanfaatan teknologi, kemampuan rekayasa, rancang bangun, pengembangan, dan penerapan teknologi Pertambangan, adanya hasil kajian kecelakaan, Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan/atau Penyakit Akibat Kerja di tempat kerja, adanya pelaporan; dan/atau adanya masukan dari pekerja.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah melaksanakan peningkatan kinerja dalam hal terjadi perubahan peraturan perundang-undangan, adanya tuntutan dari pemangku kepentingan, adanya perubahan bisnis pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, dan IUJP, terjadi perubahan struktur organisasi pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP, adanya perkembangan pemanfaatan teknologi, kemampuan rekayasa, rancang bangun, pengembangan, dan penerapan teknologi Pertambangan, adanya hasil kajian kecelakaan, Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja, dan/atau Penyakit Akibat Kerja di tempat kerja, adanya pelaporan; dan/atau adanya masukan dari pekerja.",
"VII.6": "0=Tidak ada bukti yang menunjukkan perusahan menggunakan tinjauan hasil dari tindak lanjut perbaikan sebagai dasar dalam penentuan kebijakan atas proses peningkatan kinerja Keselamatan Pertambangan.|1=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menggunakan sebagian dari tinjauan hasil dari tindak lanjut perbaikan sebagai dasar dalarn penentuan kebijakan atas proses peningkatan kinerja Keselamatan Pertambangan.|2=Terdapat bukti yang menunjukkan pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP telah menggunakan seluruh dari tinjauan hasil dari tindak lanjut perbaikan sebagai dasar dalarn penentuan kebijakan atas proses peningkatan kinerja Keselamatan Pertambangan. E. Pelaporan SMKP Minerba atau SMKP khusus pada pengolahan dan/atau pemurnian Hasil pelaksanaan audit internal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dilaporkan paling lambat 30 (tiga puluh hari) setelah triwulan keempat. Hasil pelaksanaan audit eksternal penerapan SMKP Minerba atau SMKP khusus pada Pengolahan dan/atau Pemurnian dilaporkan paling lambat 14 (empat belas) hari kerja setelah audit dilaksanakan. Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR dalam menyusun laporan dengan sistematika sebagai berikut: 1. halaman judul 2. latar belakang; 3. gambaran umum Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, atau IPR; 4. lingkup audit; 5. pelaksanaan audit dan tim auditor; 6. ringkasan laporan dan penilaian audit; dan f. lampiran-lampiran. Pemegang IUP, IUPK, IUP Operasi Produksi khusus untuk Pengolahan dan/atau Pemurnian, IPR, atau IUJP dalam menyusun laporan"
};
const SEED_MAKS = {"I.1": 4, "I.2": 4, "I.3": 3, "I.4": 4, "I.5": 4, "II.1": 4, "II.2.1": 4, "II.2.2": 3, "II.2.3": 2, "II.2.4": 3, "II.2.5": 3, "II.3": 3, "II.4": 4, "II.5": 3, "III.1": 4, "III.2.1": 2, "III.2.2": 2, "III.2.3": 2, "III.3": 2, "III.4": 4, "III.5": 4, "III.6": 4, "III.7": 4, "III.8": 4, "III.9": 4, "III.10.1": 4, "III.10.2": 4, "III.11": 4, "III.12.1": 4, "III.12.2": 3, "III.12.3": 3, "III.12.4": 3, "III.12.5": 3, "III.13": 4, "IV.1.1": 4, "IV.1.2": 3, "IV.1.3": 4, "IV.2.1": 4, "IV.2.2": 4, "IV.2.3": 4, "IV.2.4": 4, "IV.2.5": 4, "IV.2.6": 4, "IV.2.7": 4, "IV.2.8": 4, "IV.2.9": 4, "IV.2.10": 4, "IV.3.1": 4, "IV.3.2": 2, "IV.3.3": 2, "IV.3.4": 3, "IV.3.5": 2, "IV.3.6": 4, "IV.3.7": 2, "IV.3.8": 3, "IV.3.9": 2, "IV.3.10": 4, "IV.4.1": 4, "IV.4.2": 4, "IV.4.3": 4, "IV.4.4": 4, "IV.4.5": 4, "IV.5.1": 2, "IV.5.2": 4, "IV.5.3": 4, "IV.5.4": 4, "IV.6.1": 3, "IV.6.2": 3, "IV.7": 4, "IV.8.1": 2, "IV.8.2": 2, "IV.8.3": 2, "IV.9": 3, "IV.10": 3, "IV.11": 3, "V.1.1": 4, "V.1.2": 4, "V.1.3": 4, "V.1.4": 4, "V.1.5": 4, "V.2": 4, "V.3": 4, "V.4": 4, "V.5.1": 4, "V.5.2": 4, "V.5.3": 4, "V.5.4": 4, "V.5.5": 4, "V.6": 4, "V.7": 4, "VI.1": 4, "VI.2": 3, "VI.3": 3, "VI.4": 2, "VII.1": 4, "VII.2": 2, "VII.3": 2, "VII.4": 2, "VII.5": 1, "VII.6": 2};

/**
 * ============================================================================
 *  CONTOH MINERAL SMKP AUDIT MANAGEMENT SYSTEM  (E-IASMKP)  —  Kode.gs  (Backend)
 *  Acuan: Kepdirjen Minerba No. 185.K/37.04/DJB/2019 (SMKP Minerba)
 *
 *  Arsitektur : SPA murni (doGet tunggal, tanpa ?page=), aman di dalam iframe.
 *  Database   : Google Sheets (dibuat otomatis oleh setupAppEnvironment).
 *  Berkas     : Google Drive (bukti audit & laporan).
 *  Performa   : CacheService per-tabel (dengan invalidasi), baca/tulis batch,
 *               satu panggilan bootstrap, antrean simpan idempoten dari klien.
 *  Rahasia    : ID Spreadsheet/Folder & hash sandi HANYA di Script Properties.
 * ============================================================================
 */

const APP_NAME = 'CONTOH MINERAL SMKP Audit Management System';
const APP_VER  = '2.1.0';
const TZ       = 'Asia/Jakarta';
const ROOT_FOLDER_NAME = 'E-IASMKP CONTOH MINERAL';

const R = { ADMIN: 'ADMIN', LEAD: 'LEAD', AUDITOR: 'AUDITOR', AUDITEE: 'AUDITEE', PJO: 'PJO' };
const ROLE_LABEL = { ADMIN: 'Admin HSE/SMKP', LEAD: 'Lead Auditor', AUDITOR: 'Auditor Internal', AUDITEE: 'Auditee / PIC', PJO: 'PJO / Manajemen' };

/** Parameter regulasi (Kepdirjen 185.K/37.04/DJB/2019) — dikunci, hanya Admin + konfirmasi. */
const PARAM_DEFAULT = [
  ['AMBANG_MAYOR_SKOR',   '50', 1, 'Skor sub-elemen < 50% dari nilai maksimum → temuan Mayor (Kepdirjen)'],
  ['AMBANG_MAYOR_LOKASI', '30', 1, 'Temuan Minor pada satu sub-elemen di > 30% lokasi → Mayor (Kepdirjen)'],
  ['KATA_KRITIKAL',       'golden rule, aturan baku', 0, 'Kata kunci pada uraian/acuan temuan yang diusulkan sebagai Kritikal (pisahkan dengan koma)'],
  ['TENGGAT_HARI',        '30', 1, 'Batas waktu penyampaian LAPORAN (hari kalender) sejak penutupan audit. Tenggat PICA ditetapkan auditor per temuan.'],
  ['NAMA_PERUSAHAAN',     'PT CONTOH MINERAL', 0, 'Nama perusahaan pada laporan'],
  ['ALAMAT_PERUSAHAAN',   '', 0, 'Alamat perusahaan'],
  ['NO_IUJP',             '', 0, 'Nomor Izin Usaha Jasa Pertambangan (IUJP)'],
  ['PJO_NAMA',            '', 0, 'Nama Penanggung Jawab Operasional (PJO)'],
  ['KOTA_LAPORAN',        '', 0, 'Kota penerbitan laporan'],
  ['NAMA_HEADER',         '', 0, 'Nama pada header aplikasi (kosong = pakai Nama perusahaan)'],
  ['TEKS_HEADER',         'SMKP System', 0, 'Teks kecil di bawah nama pada header aplikasi'],
  ['TAG_HEADER',          '185/2019', 0, 'Label kecil di samping teks header (kosongkan bila tidak perlu)'],
  ['SUB_LOGIN',           'Jasa Pertambangan (IUJP)', 0, 'Teks di bawah nama pada halaman masuk'],
  ['LOGO_ID',             '', 0, 'ID berkas logo (diisi otomatis saat logo diunggah)'],
  ['URL_FRONTEND',        '', 0, 'URL GitHub Pages aplikasi (dipakai untuk tautan verifikasi dokumen), mis. https://akun.github.io/e-iasmkp/'],
  ['NAMA_SITE',           '', 0, 'Nama site / klien tempat audit, mis. PT Kaltim Prima Coal'],
  ['ALAMAT_SITE',         '', 0, 'Alamat site office (kosong = sama dengan alamat perusahaan)'],
  ['JUMLAH_PEKERJA',      '', 0, 'Jumlah tenaga kerja di site (angka)'],
  ['PERIODE_TINJAUAN',    '', 0, 'Periode tinjauan audit, mis. 28 Desember 2024 sampai dengan 7 Desember 2025'],
  ['PENGESAH_INTERNAL',   '', 0, 'Diketahui oleh (internal) — satu baris per orang: Nama | Jabatan'],
  ['PENGESAH_EKSTERNAL',  '', 0, 'Diketahui oleh (pihak klien) — satu baris per orang: Nama | Jabatan'],
  ['DISTRIBUSI',          '', 0, 'Distribusi laporan — satu baris per penerima'],
  ['TEMPLATE_DOCX_ID',    '', 0, 'ID berkas template laporan .docx (diisi otomatis saat Anda mengunggah template)'],
  ['TEMPLATE_DOC_ID',     '', 0, 'Opsional: ID Google Docs template laporan (placeholder {{NAMA}}, {{TAHUN}}, {{SKOR}}, {{KODE_VERIFIKASI}} … — jalankan Pindai Placeholder)']
];

/** Skema tabel. h=header; num=kolom numerik; key=kunci unik; sisanya disimpan sebagai teks. */
const SCHEMA = {
  M_Elemen:      { h: ['Kode','Nama','Bobot','Deskripsi','Urutan'], num: ['Bobot','Urutan'], key: 'Kode', ttl: 3600 },
  M_Kriteria:    { h: ['Kode','Elemen','Level','Induk','Nama','NilaiMaks','NA','Unit','Rubrik','Referensi','Versi','Aktif','Urutan'], num: ['NilaiMaks','NA','Unit','Aktif','Urutan'], key: 'Kode', ttl: 3600 },
  Audit:         { h: ['ID','Nama','Tahun','Jenis','Status','TglMulai','TglSelesai','LingkupLokasi','JumlahLokasi','LeadAuditor','TglPembukaan','TglPenutupan','CatatanKunci','LaporanDocUrl','LaporanPdfUrl','LaporanDocxUrl','LaporanTS','DibuatOleh','TglDibuat','DihapusPada','DihapusOleh'], num: ['Tahun','JumlahLokasi'], key: 'ID', ttl: 600 },
  Penugasan:     { h: ['ID','AuditID','Email','Nama','Peran','Elemen','Lokasi','Catatan'], num: [], key: 'ID', ttl: 600 },
  Penilaian:     { h: ['ID','AuditID','Kode','Nilai','Catatan','Oleh','TS','Selesai','NA','AlasanNA'], num: ['Nilai','Selesai','NA'], key: 'ID', ttl: 300 },
  Bukti:         { h: ['ID','AuditID','Kode','TemuanID','TindakID','Nama','FileID','Url','Mime','Ukuran','Oleh','TS'], num: ['Ukuran'], key: 'ID', ttl: 300 },
  Temuan:        { h: ['ID','AuditID','Nomor','Kode','Lokasi','Departemen','Uraian','Persyaratan','Kategori','KategoriUsulan','Status','Why1','Why2','Why3','Why4','Why5','AkarMasalah','Oleh','TS','TglTemuan','Tenggat','PICDitunjuk'], num: [], key: 'ID', ttl: 300 },
  Tindak_Lanjut: { h: ['ID','TemuanID','AuditID','Koreksi','Korektif','PIC','PICEmail','Target','Status','CatatanVerif','VerifOleh','VerifTS','Oleh','TS'], num: [], key: 'ID', ttl: 300 },
  Praktik_Baik:  { h: ['ID','AuditID','Kode','Uraian','Lokasi','Oleh','TS'], num: [], key: 'ID', ttl: 600 },
  Pertemuan:     { h: ['ID','AuditID','Jenis','Tanggal','Tempat','Catatan'], num: [], key: 'ID', ttl: 600 },
  Kehadiran:     { h: ['ID','AuditID','Jenis','Nama','Jabatan','Perusahaan'], num: [], key: 'ID', ttl: 600 },
  Respon_Audit:  { h: ['ID','AuditID','Uraian','Oleh','TS'], num: [], key: 'ID', ttl: 600 },
  Users:         { h: ['Email','Nama','Role','Departemen','Aktif','MustChange','Dibuat','Terakhir','NoReg'], num: ['Aktif','MustChange'], key: 'Email', ttl: 600 },
  DE_Dokumen:    { h: ['ID','AuditID','Jenis','Nomor','Status','DataIsian','Penandatangan','KodeVerifikasi','HashPdf','Segel','Berkas','Dibuat','Terbit','Oleh','Catatan'], num: [], key: 'ID', ttl: 300 },
  Log_Aktivitas: { h: ['TS','Email','Aksi','Objek','Detail'], num: [], key: null, ttl: 0 },
  Pengaturan:    { h: ['Kunci','Nilai','Terkunci','Keterangan'], num: ['Terkunci'], key: 'Kunci', ttl: 600 }
};
const TABLE_ORDER = ['M_Elemen','M_Kriteria','Audit','Penugasan','Penilaian','Bukti','Temuan','Tindak_Lanjut','Praktik_Baik','Pertemuan','Kehadiran','Respon_Audit','Users','DE_Dokumen','Log_Aktivitas','Pengaturan'];

/** Hak TULIS per tabel (diperiksa ulang di server; UI hanya cermin). */
const WRITE_ROLES = {
  M_Elemen: [R.ADMIN], M_Kriteria: [R.ADMIN], Users: [R.ADMIN], Pengaturan: [R.ADMIN],
  Audit: [R.ADMIN, R.LEAD], Penugasan: [R.ADMIN, R.LEAD],
  Penilaian: [R.LEAD, R.AUDITOR],
  Temuan: [R.LEAD, R.AUDITOR],
  Tindak_Lanjut: [R.LEAD, R.AUDITOR, R.AUDITEE],
  Praktik_Baik: [R.LEAD, R.AUDITOR, R.ADMIN], Pertemuan: [R.LEAD, R.ADMIN], Kehadiran: [R.LEAD, R.ADMIN], Respon_Audit: [R.LEAD, R.ADMIN, R.AUDITEE]
};

/* ===================== ENTRY POINT REST (GAS-PRO-API) ===================== */
// Tidak ada HtmlService / google.script.run. Frontend statis di GitHub Pages memanggil
// URL /exec lewat fetch(). POST wajib Content-Type: text/plain;charset=utf-8 (tanpa preflight).

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** GET publik (tanpa token): ping + verifikasi dokumen. Token TIDAK PERNAH lewat URL. */
function doGet(e) {
  const t0 = Date.now(); let res;
  try {
    const q = (e && e.parameter) || {}, act = q.action || 'ping';
    if (act === 'ping') res = ok_({ ver: APP_VER, ts: nowIso_(), dv: dataVer_() });
    else if (act === 'verifikasi') res = verifikasi_(String(q.kode || ''));
    else if (act === 'branding') res = ok_(brand_());
    else res = fail_('Aksi GET tidak dikenal.');
  } catch (err) { res = fail_(err && err.message ? err.message : String(err)); }
  res.ms = Date.now() - t0; res.v = APP_VER;
  return json_(res);
}

/** POST: body teks JSON {action, token, payload}. */
function doPost(e) {
  const t0 = Date.now(); let body = {}, res;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const dvp = dataVer_();
    res = api(body.token, String(body.action || ''), body.payload || {});
    res.dvp = dvp; res.dv = dataVer_();
  } catch (err) { res = fail_(err && err.message ? err.message : String(err)); }
  res.ms = Date.now() - t0; res.v = APP_VER;
  if (res.ms > 8000) { log_(null, 'LAMBAT', String(body.action || ''), res.ms + ' ms ' + JSON.stringify(redaksi_(body.payload || {})).substr(0, 200)); flushLog_(); }
  return json_(res);
}

/* ===================== RAHASIA: SCRIPT PROPERTIES SATU PINTU ===================== */
let _PROP_MEMO = null;
function prop_(k, def) {
  if (!_PROP_MEMO) _PROP_MEMO = PropertiesService.getScriptProperties().getProperties() || {};
  const v = _PROP_MEMO[k];
  return v === undefined || v === null || v === '' ? (def === undefined ? '' : def) : v;
}
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, String(v)); if (_PROP_MEMO) _PROP_MEMO[k] = String(v); }
function delProp_(k) { PropertiesService.getScriptProperties().deleteProperty(k); if (_PROP_MEMO) delete _PROP_MEMO[k]; }

function acak_(n, huruf) {
  huruf = huruf || 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  let s = '';
  while (s.length < n) {
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid()).forEach(function (b) { if (s.length < n) s += huruf.charAt((b & 0xff) % huruf.length); });
  }
  return s;
}
function samaAman_(a, b) {
  a = String(a); b = String(b); if (a.length !== b.length) return false;
  let r = 0; for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
const POLA_RAHASIA = /(token|password|passwd|sandi|secret|rahasia|credential|kredensial|api[_-]?key|apikey|hash|salt|authorization|otp|pin|lama|baru)/i;
/** Menyamarkan kunci sensitif sebelum masuk log/pesan. */
function redaksi_(o, d) {
  d = d || 0; if (o === null || typeof o !== 'object' || d > 4) return o;
  if (Array.isArray(o)) return o.slice(0, 5).map(function (x) { return redaksi_(x, d + 1); });
  const out = {}; Object.keys(o).forEach(function (k) { out[k] = POLA_RAHASIA.test(k) ? '[DISAMARKAN]' : redaksi_(o[k], d + 1); }); return out;
}

/* ===================== SESI: TOKEN HMAC STATELESS ===================== */
const SESI_JAM = 12;
function secret_() { let s = prop_('SESSION_SECRET'); if (!s) { s = acak_(64); setProp_('SESSION_SECRET', s); } return s; }
function hmac_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())).replace(/=+$/, ''); }
function b64u_(s) { return Utilities.base64EncodeWebSafe(s).replace(/=+$/, ''); }
function unb64u_(b) { while (b.length % 4) b += '='; return Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString(); }
function buatSesi_(email) {
  const rev = Number(prop_('REV_' + email) || 0), now = Math.max(Date.now(), rev + 1);
  const body = b64u_(JSON.stringify({ e: email, i: now, x: now + SESI_JAM * 3600e3 }));
  return body + '.' + hmac_(body);
}
function verifyToken_(t) {
  try {
    const parts = String(t || '').split('.'); if (parts.length !== 2 || !samaAman_(hmac_(parts[0]), parts[1])) return null;
    const p = JSON.parse(unb64u_(parts[0])); if (!p.x || p.x < Date.now()) return null;
    if (p.i <= Number(prop_('REV_' + p.e) || 0)) return null;
    return p;
  } catch (e) { return null; }
}
/** Mencabut semua sesi milik satu email (ganti/reset sandi). */
function revokeAll_(email) { setProp_('REV_' + lc_(email), String(Date.now())); }
/** Jalankan dari editor bila rahasia sesi diduga bocor: semua pengguna harus login ulang. */
function rotasiSecretSesi() { setProp_('SESSION_SECRET', acak_(64)); Logger.log('SESSION_SECRET dirotasi — semua sesi aktif berakhir.'); }
/** Jalankan dari editor bila Admin terkunci: membuat sandi sementara baru untuk Admin pertama/aktif. */
function resetAksesAdmin() {
  const adm = readTable_('Users', true).filter(function (x) { return x.Role === R.ADMIN && x.Aktif; })[0];
  if (!adm) throw new Error('Tidak ada Admin aktif. Jalankan setupAppEnvironment().');
  const pw = randomPw_(); setCred_(adm.Email, pw); upsertRows_('Users', [{ Email: adm.Email, MustChange: 1 }], true);
  revokeAll_(adm.Email); CacheService.getScriptCache().remove('fail_' + md5hex_(lc_(adm.Email)));
  Logger.log('Admin ' + adm.Email + ' — sandi sementara: ' + pw); return { email: adm.Email, password: pw };
}

/**
 * Jalankan dari EDITOR Apps Script (bukan dari aplikasi): mengosongkan semua data latihan —
 * audit, penugasan, penilaian, bukti, temuan, PICA, praktik baik, pertemuan, respon, dokumen laporan, log.
 * TIDAK disentuh: M_Elemen, M_Kriteria (kriteria & rubrik), Users, Pengaturan.
 * Pengaman: (1) wajib mengisi Script Property IZIN_BERSIH_DATA = HAPUS-DATA-LATIHAN lebih dulu,
 * (2) otomatis membuat salinan cadangan spreadsheet di Drive sebelum menghapus, (3) izin dihapus setelah dipakai.
 * Berkas di Drive (foto bukti, draf laporan) tidak dihapus.
 */
function bersihkanDataLatihan() {
  if (prop_('IZIN_BERSIH_DATA') !== 'HAPUS-DATA-LATIHAN') throw new Error('Belum diizinkan. Buka Project Settings > Script properties, tambah IZIN_BERSIH_DATA = HAPUS-DATA-LATIHAN, lalu jalankan lagi.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const cad = DriveApp.getFileById(ss_().getId()).makeCopy('CADANGAN sebelum bersih data latihan ' + nowIso_());
    const daftar = ['Audit', 'Penugasan', 'Penilaian', 'Bukti', 'Temuan', 'Tindak_Lanjut', 'Praktik_Baik', 'Pertemuan', 'Kehadiran', 'Respon_Audit', 'DE_Dokumen', 'Log_Aktivitas'], ringkas = {};
    daftar.forEach(function (n) {
      const sh = sheet_(n), lr = sh.getLastRow(); ringkas[n] = Math.max(0, lr - 1);
      if (lr >= 2) sh.getRange(2, 1, lr - 1, sh.getMaxColumns()).clearContent();
      const mr = sh.getMaxRows(); if (mr > 2) { try { sh.deleteRows(3, mr - 2); } catch (e) { /* baris kosong dibiarkan */ } }
      invalidate_(n, true);
    });
    bumpVer_(); delProp_('IZIN_BERSIH_DATA');
    Logger.log('Selesai. Cadangan: ' + cad.getName() + ' | baris dihapus: ' + JSON.stringify(ringkas));
    return { cadangan: cad.getName(), dihapus: ringkas };
  } finally { lock.releaseLock(); }
}

/* ===================== VERSI DATA (polling murah) ===================== */
let _dv = null;
function dataVer_() {
  if (_dv) return _dv;
  try { const c = CacheService.getScriptCache(); let v = c.get(CACHE_PREFIX + 'dv'); if (!v) { v = String(Date.now()); c.put(CACHE_PREFIX + 'dv', v, 21600); } _dv = v; } catch (e) { _dv = String(Date.now()); }
  return _dv;
}
function bumpVer_() {
  _dv = String(Date.now()); if (_dvLast === _dv) _dv = String(Number(_dv) + 1); _dvLast = _dv;
  try { CacheService.getScriptCache().put(CACHE_PREFIX + 'dv', _dv, 21600); } catch (e) { /* abaikan */ }
}
let _dvLast = null;

/* ============================== UTILITAS ================================= */

function ok_(data, message) { return { success: true, data: data === undefined ? null : data, message: message || 'OK' }; }
function fail_(message, code) { return { success: false, data: null, message: message, code: code || '' }; }
function uuid_() { return Utilities.getUuid(); }
function nowIso_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function todayIso_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function props_() { return PropertiesService.getScriptProperties(); }
function lc_(s) { return String(s || '').trim().toLowerCase(); }
function toNum_(v) { if (v === '' || v === null || v === undefined) return null; const n = Number(v); return isNaN(n) ? null : n; }
function md5hex_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }

function cellOut_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm:ss");
  return v === null || v === undefined ? '' : v;
}

/* ------------------------------ Cache besar ------------------------------ */
// CacheService membatasi 100KB per nilai → nilai besar dipecah menjadi potongan.
const CACHE_PREFIX = 'iasmkp1_';
function cachePut_(key, obj, ttl) {
  if (!ttl) return;
  try {
    const cache = CacheService.getScriptCache();
    const s = JSON.stringify(obj), SZ = 40000, n = Math.ceil(s.length / SZ) || 1, all = {};
    for (let i = 0; i < n; i++) all[CACHE_PREFIX + key + '_' + i] = s.substr(i * SZ, SZ);
    all[CACHE_PREFIX + key + '_n'] = String(n);
    cache.putAll(all, ttl);
  } catch (e) { /* cache hanya akselerasi, abaikan kegagalan */ }
}
function cacheGet_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get(CACHE_PREFIX + key + '_n'));
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(CACHE_PREFIX + key + '_' + i);
    const got = cache.getAll(keys); let s = '';
    for (let i = 0; i < n; i++) { const part = got[keys[i]]; if (part === undefined) return null; s += part; }
    return JSON.parse(s);
  } catch (e) { return null; }
}
function cacheDel_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get(CACHE_PREFIX + key + '_n')) || 0; const keys = [CACHE_PREFIX + key + '_n'];
    for (let i = 0; i < n; i++) keys.push(CACHE_PREFIX + key + '_' + i);
    cache.removeAll(keys);
  } catch (e) { /* abaikan */ }
}

/* ------------------------------ Spreadsheet ------------------------------ */
let _ss = null;
function ss_() {
  if (_ss) return _ss;
  const id = prop_('SS_ID');
  if (!id) throw new Error('Aplikasi belum disiapkan. Jalankan setupAppEnvironment() dari editor Apps Script.');
  _ss = SpreadsheetApp.openById(id);
  return _ss;
}
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" tidak ditemukan. Jalankan setupAppEnvironment().');
  return sh;
}

/** Migrasi v2.2.7: pastikan kolom baru (header) ada di semua sheet sesuai SCHEMA — tanpa menyentuh data. */
function ensureKolom_() {
  Object.keys(SCHEMA).forEach(function (n) {
    const sc = SCHEMA[n], sh = ss_().getSheetByName(n); if (!sh) return;
    const mc = sh.getMaxColumns(); if (mc < sc.h.length) sh.insertColumnsAfter(mc, sc.h.length - mc);
    const cur = sh.getRange(1, 1, 1, sc.h.length).getValues()[0];
    let ubah = false; sc.h.forEach(function (h, i) { if (String(cur[i] || '') === '') { cur[i] = h; ubah = true; } });
    if (ubah) sh.getRange(1, 1, 1, sc.h.length).setValues([cur]);
  });
  setProp_('MIG_V24', nowIso_());
}

/** Baca satu tabel → array objek (batch getValues, dengan cache). */
function readTable_(name, bypass) {
  const sc = SCHEMA[name];
  if (!bypass && sc.ttl) { const c = cacheGet_('T_' + name); if (c) return c; }
  const sh = sheet_(name), lr = sh.getLastRow();
  if (!prop_('MIG_V24') && name === 'Temuan') ensureKolom_();
  if (lr < 2) { if (sc.ttl) cachePut_('T_' + name, [], sc.ttl); return []; }
  const vals = sh.getRange(2, 1, lr - 1, sc.h.length).getValues();
  const rows = [];
  vals.forEach(function (r) {
    if (String(r[0]) === '' && String(r[1]) === '') return;
    const o = {};
    sc.h.forEach(function (h, i) {
      let v = cellOut_(r[i]);
      if (sc.num.indexOf(h) > -1) { const n = toNum_(v); v = n === null ? '' : n; }
      o[h] = v;
    });
    rows.push(o);
  });
  if (sc.ttl) cachePut_('T_' + name, rows, sc.ttl);
  return rows;
}
function invalidate_(name, quiet) { cacheDel_('T_' + name); if (!quiet) bumpVer_(); }

/** Tulis (upsert) banyak baris dalam satu tabel — minimal panggilan Sheets. */
function upsertRows_(name, records, quiet) {
  const sc = SCHEMA[name], sh = sheet_(name), keyI = sc.h.indexOf(sc.key);
  const lr = sh.getLastRow();
  const vals = lr > 1 ? sh.getRange(2, 1, lr - 1, sc.h.length).getValues() : [];
  const index = {};
  vals.forEach(function (r, i) { if (r[keyI] !== '') index[String(r[keyI])] = i; });
  let minI = Infinity, maxI = -1; const adds = []; const res = { inserted: 0, updated: 0 };
  records.forEach(function (rec) {
    const k = String(rec[sc.key]);
    if (index[k] !== undefined) {
      const row = vals[index[k]];
      sc.h.forEach(function (h, c) { if (rec[h] !== undefined) row[c] = rec[h]; });
      minI = Math.min(minI, index[k]); maxI = Math.max(maxI, index[k]); res.updated++;
    } else {
      adds.push(sc.h.map(function (h) { return rec[h] === undefined ? '' : rec[h]; }));
      index[k] = vals.length + adds.length - 1; res.inserted++;
    }
  });
  if (maxI >= 0) sh.getRange(2 + minI, 1, maxI - minI + 1, sc.h.length).setValues(vals.slice(minI, maxI + 1));
  if (adds.length) sh.getRange(lr < 1 ? 2 : lr + 1, 1, adds.length, sc.h.length).setValues(adds);
  invalidate_(name, quiet);
  return res;
}

function deleteRows_(name, keys) {
  const sc = SCHEMA[name], sh = sheet_(name), keyI = sc.h.indexOf(sc.key), lr = sh.getLastRow();
  if (lr < 2) return 0;
  const col = sh.getRange(2, keyI + 1, lr - 1, 1).getValues(); const rows = [];
  col.forEach(function (r, i) { if (keys.indexOf(String(r[0])) > -1) rows.push(i + 2); });
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  invalidate_(name);
  return rows.length;
}

/* ---------------------------- Log aktivitas ------------------------------ */
let _logBuf = [];
function log_(u, aksi, objek, detail) { _logBuf.push([nowIso_(), u ? u.email : 'sistem', aksi, objek || '', String(detail || '').substr(0, 500)]); }
function flushLog_() {
  if (!_logBuf.length) return;
  try { const sh = sheet_('Log_Aktivitas'); sh.getRange(sh.getLastRow() + 1, 1, _logBuf.length, 5).setValues(_logBuf); } catch (e) { /* log tidak boleh menggagalkan proses */ }
  _logBuf = [];
}
function lastLogs_(n) {
  const sh = sheet_('Log_Aktivitas'), lr = sh.getLastRow(); if (lr < 2) return [];
  const from = Math.max(2, lr - n + 1);
  return sh.getRange(from, 1, lr - from + 1, 5).getValues().map(function (r) { return { TS: cellOut_(r[0]), Email: r[1], Aksi: r[2], Objek: r[3], Detail: r[4] }; }).reverse();
}

/* ============================== SETUP OTOMATIS ============================ */

/**
 * Idempoten — aman dijalankan berulang. Membuat folder Drive, Spreadsheet,
 * sheet + header + data master (7 elemen, 113 butir kriteria), parameter,
 * dan akun Admin pertama. Jalankan SEKALI dari editor Apps Script.
 */
function setupAppEnvironment() {
  const P = props_();
  let folder, folderId = P.getProperty('FOLDER_ROOT');
  if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (e) { folder = null; } }
  if (!folder) { folder = DriveApp.createFolder(ROOT_FOLDER_NAME); P.setProperty('FOLDER_ROOT', folder.getId()); }
  ['Bukti_Audit', 'Laporan', 'Template'].forEach(function (n) {
    const key = 'FOLDER_' + n.toUpperCase();
    let f = null; const id = P.getProperty(key);
    if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
    if (!f) { const it = folder.getFoldersByName(n); f = it.hasNext() ? it.next() : folder.createFolder(n); P.setProperty(key, f.getId()); }
  });

  let ss, ssId = P.getProperty('SS_ID');
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('E-IASMKP CONTOH MINERAL — Database');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    P.setProperty('SS_ID', ss.getId());
  }
  _ss = ss;

  TABLE_ORDER.forEach(function (name) {
    const sc = SCHEMA[name]; let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() < 1) {
      sh.getRange(1, 1, 1, sc.h.length).setValues([sc.h]).setFontWeight('bold').setBackground('#0B3A8C').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
      // Kolom teks dipaksa format "@" agar angka 0 di depan / tanggal tidak berubah otomatis
      sc.h.forEach(function (h, i) { if (sc.num.indexOf(h) < 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
    }
    else {
      // Peningkatan skema idempoten: kolom baru (di ujung kanan) ditambahkan ke header tanpa menyentuh data.
      const hdr = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), sc.h.length)).getValues()[0].map(String);
      sc.h.forEach(function (h, i) {
        if (hdr[i] === '') { sh.getRange(1, i + 1).setValue(h).setFontWeight('bold').setBackground('#0B3A8C').setFontColor('#FFFFFF'); if (sc.num.indexOf(h) < 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); }
      });
    }
  });
  const def = ss.getSheetByName('Sheet1'); if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  // Data master (hanya jika kosong → tidak menimpa perubahan Admin)
  if (sheet_('M_Elemen').getLastRow() < 2) {
    const rows = SEED_ELEMEN.map(function (e, i) { return { Kode: e[0], Nama: e[1], Bobot: e[2], Deskripsi: '', Urutan: i + 1 }; });
    upsertRows_('M_Elemen', rows);
  }
  if (sheet_('M_Kriteria').getLastRow() < 2) {
    const rows = SEED_KRITERIA.map(function (k, i) {
      return { Kode: k[0], Elemen: k[1], Level: k[2], Induk: k[3], Nama: k[4], NilaiMaks: (k[7] && SEED_MAKS[k[0]]) ? SEED_MAKS[k[0]] : k[5], NA: 0, Unit: k[7], Rubrik: SEED_RUBRIK[k[0]] || '', Referensi: 'Kepdirjen 185.K/37.04/DJB/2019 — Lampiran (Elemen ' + k[1] + ')', Versi: 'KEPDIRJEN-185-2019', Aktif: 1, Urutan: i + 1 };
    });
    upsertRows_('M_Kriteria', rows);
  }
  if (sheet_('Pengaturan').getLastRow() < 2) {
    upsertRows_('Pengaturan', PARAM_DEFAULT.map(function (p) { return { Kunci: p[0], Nilai: p[1], Terkunci: p[2], Keterangan: p[3] }; }));
  }

  secret_();
  // Lengkapi parameter baru pada instalasi lama (idempoten, tidak menimpa nilai)
  const adaP = {}; readTable_('Pengaturan', true).forEach(function (x) { adaP[x.Kunci] = 1; });
  const baruP = PARAM_DEFAULT.filter(function (p) { return !adaP[p[0]]; }).map(function (p) { return { Kunci: p[0], Nilai: p[1], Terkunci: p[2], Keterangan: p[3] }; });
  if (baruP.length) upsertRows_('Pengaturan', baruP);
  // Admin pertama
  let tempPw = null;
  if (readTable_('Users', true).length === 0) {
    const email = lc_(Session.getEffectiveUser().getEmail());
    if (!email) throw new Error('Tidak bisa membaca email pemilik skrip.');
    tempPw = randomPw_();
    upsertRows_('Users', [{ Email: email, Nama: 'Admin HSE/SMKP', Role: R.ADMIN, Departemen: 'HSE', Aktif: 1, MustChange: 1, Dibuat: nowIso_(), Terakhir: '' }]);
    setCred_(email, tempPw);
  }
  log_(null, 'SETUP', 'sistem', 'setupAppEnvironment v' + APP_VER); flushLog_();
  const info = { spreadsheetUrl: ss.getUrl(), folderUrl: folder.getUrl(), adminSementara: tempPw ? { password: tempPw } : 'Admin sudah ada' };
  Logger.log(JSON.stringify(info, null, 2));
  return info;
}

/** Opsional: muat Audit 2025 (nilai dari Formulir Penilaian Excel, total 61,0%) sebagai data historis/uji. */
function seedAudit2025() {
  if (!prop_('SS_ID')) throw new Error('Jalankan setupAppEnvironment() dahulu.');
  const id = 'audit-2025';
  const exists = readTable_('Audit', true).filter(function (a) { return a.ID === id; }).length;
  upsertRows_('Audit', [{ ID: id, Nama: 'Audit Internal SMKP 2025 (data historis dari Excel)', Tahun: 2025, Jenis: 'Internal', Status: 'Disetujui', TglMulai: '2025-01-01', TglSelesai: '2025-01-12', LingkupLokasi: 'Seluruh lokasi kerja', JumlahLokasi: 1, LeadAuditor: '', TglPembukaan: '', TglPenutupan: '2025-01-12', CatatanKunci: 'Impor dari Excel 2025', DibuatOleh: 'sistem', TglDibuat: nowIso_() }]);
  const rows = [];
  Object.keys(SEED_SKOR_2025).forEach(function (k) { rows.push({ ID: id + '|' + k, AuditID: id, Kode: k, Nilai: SEED_SKOR_2025[k], Catatan: '', Oleh: 'sistem', TS: nowIso_(), Selesai: 1 }); });
  SEED_KRITERIA.forEach(function (k) { if (k[7] && k[6]) rows.push({ ID: id + '|' + k[0], AuditID: id, Kode: k[0], Nilai: '', Catatan: '', Oleh: 'sistem', TS: nowIso_(), Selesai: 1, NA: 1, AlasanNA: 'N/A pada formulir Excel 2025 (tidak berlaku bagi IUJP)' }); });
  const r = upsertRows_('Penilaian', rows);
  log_(null, 'SEED2025', id, JSON.stringify(r)); flushLog_();
  return { sudahAda: !!exists, ringkas: r };
}

function randomPw_() {
  const ch = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789'; let s = '';
  for (let i = 0; i < 10; i++) s += ch.charAt(Math.floor(Math.random() * ch.length));
  return s;
}

/* ============================ AUTENTIKASI & SESI ========================== */

function hashPw_(pw, salt) {
  let h = salt + ':' + pw;
  for (let i = 0; i < 300; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return h;
}
function credKey_(email) { return 'CR_' + md5hex_(lc_(email)); }
function setCred_(email, pw) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  setProp_(credKey_(email), JSON.stringify({ s: salt, h: hashPw_(pw, salt) }));
}
function checkCred_(email, pw) {
  const raw = prop_(credKey_(email)); if (!raw) return false;
  const c = JSON.parse(raw); return hashPw_(pw, c.s) === c.h;
}

function login_(p) {
  const email = lc_(p.email), pw = String(p.password || '');
  if (!email || !pw) return fail_('Isi email dan kata sandi.');
  const cache = CacheService.getScriptCache(), lockKey = 'fail_' + md5hex_(email), fails = Number(cache.get(lockKey) || 0);
  if (fails >= 5) return fail_('Terlalu banyak percobaan gagal. Coba lagi 10 menit lagi.');
  const user = readTable_('Users').filter(function (x) { return lc_(x.Email) === email; })[0];
  if (!user || !user.Aktif || !checkCred_(email, pw)) { cache.put(lockKey, String(fails + 1), 600); return fail_('Email atau kata sandi salah.'); }
  cache.remove(lockKey);
  const sess = userSess_(user), token = buatSesi_(email);
  upsertRows_('Users', [{ Email: user.Email, Terakhir: nowIso_() }], true);
  log_(sess, 'LOGIN', email, ''); flushLog_();
  return ok_({ token: token, user: sess });
}
/** Normalisasi nama departemen: huruf kecil, spasi/tanda baca disamakan (agar 'HSE Dept.' = 'hse dept'). */
function nDept_(v) { return String(v || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
/** Departemen akun boleh lebih dari satu, dipisah titik koma (mis. "HSE; Civil Work"). */
function deptList_(v) { return String(v || '').split(/[;\n|]+/).map(function (s) { return s.trim(); }).filter(Boolean); }
/** Benar bila departemen temuan termasuk salah satu departemen akun. */
function deptCocok_(deptTemuan, deptAkun) { var n = nDept_(deptTemuan); if (!n) return false; return deptList_(deptAkun).some(function (d) { return nDept_(d) === n; }); }
function userSess_(user) { return { email: lc_(user.Email), nama: user.Nama, role: user.Role, dept: user.Departemen, mustChange: !!user.MustChange }; }
/** Token valid + pengguna masih aktif. Peran dibaca ulang tiap permintaan (dari cache) → perubahan hak langsung berlaku. */
function session_(token) {
  const p = verifyToken_(token); if (!p) return null;
  const user = readTable_('Users').filter(function (x) { return lc_(x.Email) === p.e; })[0];
  return user && user.Aktif ? userSess_(user) : null;
}

/* ================================ API UTAMA =============================== */

/** Satu pintu masuk google.script.run → dispatcher + RBAC + penanganan kesalahan seragam. */
function api(token, action, p) {
  try {
    p = p || {};
    if (action === 'login') return login_(p);
    if (action === 'ping') return ok_({ ver: APP_VER, ts: nowIso_() });
    const u = session_(token);
    if (!u) return fail_('Sesi berakhir. Silakan masuk kembali.', 'AUTH');
    const fn = ACTIONS[action];
    if (!fn) return fail_('Aksi tidak dikenal: ' + action);
    const out = fn(u, p, token);
    flushLog_();
    return out;
  } catch (e) {
    flushLog_();
    return fail_(e && e.message ? e.message : String(e));
  }
}

const ACTIONS = {
  logout: function () { return ok_(); },
  ver: function (u) { return ok_({ dv: dataVer_(), user: u }); },
  bootstrap: act_bootstrap_,
  save: act_save_,
  setStatus: act_setStatus_,
  hapusAudit: act_hapusAudit_,
  pulihkanAudit: act_pulihkanAudit_,
  hapusPermanen: act_hapusPermanen_,
  upload: act_upload_,
  filePreview: act_filePreview_,
  changePassword: act_changePassword_,
  saveUser: act_saveUser_,
  resetPassword: act_resetPassword_,
  saveParam: act_saveParam_,
  uploadLogo: act_uploadLogo_,
  hapusLogo: act_hapusLogo_,
  generateReport: act_generateReport_,
  exportReport: act_exportReport_,
  importScan: function (u, p) { return act_import_(u, p, true); },
  importRun: function (u, p) { return act_import_(u, p, false); },
  deScan: act_deScan_,
  uploadTemplate: act_uploadTemplate_,
  terbitLaporan: act_terbitLaporan_,
  tarikLaporan: act_tarikLaporan_,
  exportAudit: act_exportAudit_,
  importAuditScan: function (u, p) { return act_importAudit_(u, p, true); },
  importAuditRun: function (u, p) { return act_importAudit_(u, p, false); },
  seed2025: function (u) { need_(u, [R.ADMIN]); return ok_(seedAudit2025(), 'Data 2025 dimuat.'); }
};

function need_(u, roles) { if (roles.indexOf(u.role) < 0) throw new Error('Akses ditolak untuk peran ' + (ROLE_LABEL[u.role] || u.role) + '.'); }

/* ============================== BOOTSTRAP ================================= */

/** Satu panggilan untuk seluruh data awal (semua halaman SPA dirender lokal). */
/** Migrasi satu kali ke v2.2: rubrik terisi, N/A bawaan master dihapus (diganti penetapan auditor per audit). */
function upgradeV22_() {
  if (prop_('MIG_V22')) return;
  const kr = readTable_('M_Kriteria', true), baru = [], lama = [];
  kr.forEach(function (k) {
    if (!k.Unit) { if (k.NA) baru.push({ Kode: k.Kode, NA: 0 }); return; }
    const o = { Kode: k.Kode }; let ubah = false;
    if (!String(k.Rubrik || '').trim() && SEED_RUBRIK[k.Kode]) { o.Rubrik = SEED_RUBRIK[k.Kode]; ubah = true; }
    if (k.NA) { o.NA = 0; if (!k.NilaiMaks && SEED_MAKS[k.Kode]) o.NilaiMaks = SEED_MAKS[k.Kode]; lama.push(k.Kode); ubah = true; }
    if (ubah) baru.push(o);
  });
  if (baru.length) upsertRows_('M_Kriteria', baru);
  // audit yang sudah ada tetap menganggap butir tsb N/A (perilaku lama dipertahankan), kini sebagai penetapan eksplisit
  if (lama.length) {
    const rows = [];
    readTable_('Audit', true).forEach(function (a) { lama.forEach(function (kode) { rows.push({ ID: a.ID + '|' + kode, AuditID: a.ID, Kode: kode, Nilai: '', Catatan: '', Oleh: 'sistem', TS: nowIso_(), Selesai: 1, NA: 1, AlasanNA: 'N/A bawaan master sebelum v2.2 (dipertahankan untuk audit yang sudah ada)' }); }); });
    if (rows.length) upsertRows_('Penilaian', rows);
  }
  setProp_('MIG_V22', nowIso_()); bumpVer_(); log_(null, 'MIGRASI_V22', '', 'rubrik+N/A: ' + baru.length + ' master, ' + lama.length + ' butir lama-NA'); flushLog_();
}

/** Migrasi satu kali v2.2.5: nomor temuan lama "T-2026-003" → "HP-003" (urutan per audit tetap). */
function upgradeV23_() {
  if (prop_('MIG_V23')) return;
  const rows = [];
  readTable_('Temuan', true).forEach(function (t) { const m = /^T-\d{4}-(\d+)$/.exec(String(t.Nomor || '')); if (m) rows.push({ ID: t.ID, Nomor: 'HP-' + ('00' + (+m[1])).slice(-3) }); });
  if (rows.length) upsertRows_('Temuan', rows);
  setProp_('MIG_V23', nowIso_()); bumpVer_(); log_(null, 'MIGRASI_V23', '', 'nomor temuan HP-: ' + rows.length); flushLog_();
}

/** v2.4: lengkapi parameter tampilan/logo pada instalasi lama (idempoten, tidak menimpa nilai). */
function upgradeV25_() {
  if (prop_('MIG_V25')) return;
  const adaP = {}; readTable_('Pengaturan', true).forEach(function (x) { adaP[x.Kunci] = 1; });
  const baruP = PARAM_DEFAULT.filter(function (q) { return !adaP[q[0]]; }).map(function (q) { return { Kunci: q[0], Nilai: q[1], Terkunci: q[2], Keterangan: q[3] }; });
  if (baruP.length) upsertRows_('Pengaturan', baruP);
  setProp_('MIG_V25', nowIso_());
}

/** v2.5: kolom tempat sampah audit (DihapusPada, DihapusOleh) — hanya menambah header, data tidak disentuh. */
function upgradeV26_() {
  if (prop_('MIG_V26')) return;
  ensureKolom_(); invalidate_('Audit'); setProp_('MIG_V26', nowIso_());
}

/* ===================== AKSES PER AUDIT (diperiksa di server) =====================
 * Admin: semua audit. Lead/Auditor: audit tempat tercatat di Tim & Penugasan atau yang dibuatnya.
 * PJO: audit tempat tercatat di Tim & Penugasan, atau yang Lingkup lokasinya memuat departemen/lokasi PJO.
 * Auditee: audit yang memiliki temuan untuk seksinya. Audit di tempat sampah tidak terlihat oleh siapa pun selain Admin.
 */
function aksesAudit_(u) {
  if (u._ak) return u._ak;
  const A = readTable_('Audit').filter(function (a) { return !a.DihapusPada; }), ak = { ids: {} };
  if (u.role === R.ADMIN) { A.forEach(function (a) { ak.ids[a.ID] = 1; }); return (u._ak = ak); }
  const em = lc_(u.email);
  if (u.role === R.AUDITEE) { readTable_('Temuan').forEach(function (t) { if (deptCocok_(t.Departemen, u.dept)) ak.ids[t.AuditID] = 1; }); }
  else {
    readTable_('Penugasan').forEach(function (x) { if (lc_(x.Email) === em) ak.ids[x.AuditID] = 1; });
    A.forEach(function (a) { if (lc_(a.DibuatOleh) === em) ak.ids[a.ID] = 1; });
    const d = nDept_(u.dept);
    if (u.role === R.PJO && d && d !== 'other') A.forEach(function (a) { if (nDept_(a.LingkupLokasi).indexOf(d) > -1) ak.ids[a.ID] = 1; });
  }
  const ada = {}; A.forEach(function (a) { ada[a.ID] = 1; }); Object.keys(ak.ids).forEach(function (k) { if (!ada[k]) delete ak.ids[k]; });
  return (u._ak = ak);
}
/** Boleh MENGELOLA pengaturan audit (ubah, tim, status): Admin, pembuat, atau Lead Auditor pada Tim & Penugasan audit itu. */
function kelolaAudit_(u, auditId) {
  if (u.role === R.ADMIN) return true;
  const a = readTable_('Audit').filter(function (x) { return x.ID === auditId; })[0]; if (!a || a.DihapusPada) return false;
  const em = lc_(u.email);
  if (lc_(a.DibuatOleh) === em) return true;
  return readTable_('Penugasan').some(function (x) { return x.AuditID === auditId && lc_(x.Email) === em && x.Peran === 'Lead Auditor'; });
}
function gate_(u, auditId, kelola) {
  if (u.role === R.ADMIN) return;
  if (!auditId || !aksesAudit_(u).ids[auditId]) throw new Error('Anda tidak memiliki akses ke audit ini.');
  if (kelola && !kelolaAudit_(u, auditId)) throw new Error('Hanya Admin atau Lead Auditor audit ini yang dapat mengubah pengaturan audit.');
}
/** AuditID sebuah catatan (dari isi catatan atau baris yang sudah ada). */
function auditIdOf_(t, rec) {
  if (rec.AuditID) return rec.AuditID;
  const key = SCHEMA[t].key, ex = readTable_(t).filter(function (x) { return String(x[key]) === String(rec[key]); })[0];
  if (ex && ex.AuditID) return ex.AuditID;
  if (t === 'Tindak_Lanjut') { const tid = rec.TemuanID || (ex && ex.TemuanID), tm = readTable_('Temuan').filter(function (x) { return x.ID === tid; })[0]; return tm ? tm.AuditID : ''; }
  return '';
}

function act_bootstrap_(u, p) {
  if (!prop_('MIG_V22') || !prop_('MIG_V23') || !prop_('MIG_V25') || !prop_('MIG_V26')) { const lk = LockService.getScriptLock(); lk.waitLock(20000); try { upgradeV22_(); upgradeV23_(); upgradeV25_(); upgradeV26_(); } finally { lk.releaseLock(); } }
  if (p && p.dv && !p.force && String(p.dv) === dataVer_()) return ok_({ unchanged: true, dv: dataVer_(), user: u });
  const T = {}; ['M_Elemen','M_Kriteria','Audit','Penugasan','Penilaian','Temuan','Tindak_Lanjut','Bukti','Praktik_Baik','Pertemuan','Kehadiran','Respon_Audit','Pengaturan','Users','DE_Dokumen'].forEach(function (n) { T[n] = readTable_(n); });
  const isAuditee = u.role === R.AUDITEE;
  let temuan = T.Temuan, pica = T.Tindak_Lanjut, bukti = T.Bukti, penilaian = T.Penilaian, penugasan = T.Penugasan;
  if (isAuditee) {
    temuan = temuan.filter(function (t) { return deptCocok_(t.Departemen, u.dept); }); // auditee melihat temuan departemennya sejak dicatat (kategori boleh belum ditetapkan)
    const ids = {}; temuan.forEach(function (t) { ids[t.ID] = 1; });
    pica = pica.filter(function (x) { return ids[x.TemuanID]; });
    bukti = bukti.filter(function (b) { return ids[b.TemuanID]; });
    penilaian = []; penugasan = [];
  }
  const ak = aksesAudit_(u), diAudit = function (x) { return !!ak.ids[x.AuditID]; };
  const auditsVis = T.Audit.filter(function (a) { return !!ak.ids[a.ID]; }), sampah = u.role === R.ADMIN ? T.Audit.filter(function (a) { return a.DihapusPada; }).map(function (a) { return { ID: a.ID, Nama: a.Nama, Tahun: a.Tahun, Status: a.Status, DihapusPada: a.DihapusPada, DihapusOleh: a.DihapusOleh }; }) : [];
  if (u.role !== R.ADMIN) { temuan = temuan.filter(diAudit); pica = pica.filter(diAudit); bukti = bukti.filter(diAudit); penilaian = penilaian.filter(diAudit); penugasan = penugasan.filter(diAudit); }
  const params = {}; T.Pengaturan.forEach(function (x) { params[x.Kunci] = x.Nilai; });
  const usersMin = T.Users.map(function (x) { return u.role === R.ADMIN ? x : { Email: x.Email, Nama: x.Nama, Role: x.Role, Departemen: x.Departemen, Aktif: x.Aktif }; });
  return ok_({
    user: u, ver: APP_VER, serverTime: nowIso_(),
    elemen: T.M_Elemen, kriteria: T.M_Kriteria, audits: auditsVis, sampah: sampah, penugasan: penugasan,
    penilaian: penilaian.map(function (x) { return [x.AuditID, x.Kode, x.Nilai, x.Catatan, x.Oleh, x.TS, x.Selesai, x.NA ? 1 : 0, x.AlasanNA || '']; }),
    temuan: temuan, pica: pica, bukti: bukti,
    praktik: isAuditee ? [] : T.Praktik_Baik.filter(diAudit), pertemuan: T.Pertemuan.filter(diAudit), kehadiran: isAuditee ? [] : T.Kehadiran.filter(diAudit), respon: T.Respon_Audit.filter(diAudit),
    params: params, users: usersMin, dv: dataVer_(),
    dokumen: isAuditee ? [] : T.DE_Dokumen.filter(diAudit).map(function (x) { return { ID: x.ID, AuditID: x.AuditID, Jenis: x.Jenis, Nomor: x.Nomor, Status: x.Status, KodeVerifikasi: x.KodeVerifikasi, HashPdf: x.HashPdf, Berkas: x.Berkas, Dibuat: x.Dibuat, Terbit: x.Terbit, Catatan: x.Catatan }; }),
    logs: u.role === R.ADMIN || u.role === R.LEAD ? lastLogs_(25) : []
  });
}

/* ============================ LOGIKA SKOR & KATEGORI ====================== */
// Fungsi murni → diuji dengan data Excel 2025 (total harus 61,0%).

function subKode_(kode) { const p = String(kode).split('.'); return p.slice(0, 2).join('.'); }

/** elemen[], kriteria[] (Unit=1,Aktif=1,NA=0), nilai {kode:angka} → ringkasan per elemen & total (0..100). */
function hitungSkor_(elemen, kriteria, nilai) {
  let total = 0; const per = [];
  elemen.forEach(function (e) {
    let mx = 0, sk = 0, terisi = 0, n = 0;
    kriteria.forEach(function (k) {
      if (k.Elemen !== e.Kode || !k.Unit || !k.Aktif || k.NA) return;
      n++; mx += k.NilaiMaks;
      const v = nilai[k.Kode];
      if (v !== undefined && v !== null && v !== '') { sk += Math.max(0, Math.min(k.NilaiMaks, Number(v))); terisi++; }
    });
    const pct = mx ? sk / mx : 0;
    total += pct * e.Bobot;
    per.push({ kode: e.Kode, nama: e.Nama, bobot: e.Bobot, max: mx, skor: sk, persen: pct * 100, terisi: terisi, butir: n });
  });
  return { total: total * 100, per: per };
}

/** Persentase per sub-elemen (I.5, II.2, …) — dasar aturan Mayor 50%. */
function persenSub_(kriteria, nilai) {
  const m = {};
  kriteria.forEach(function (k) {
    if (!k.Unit || !k.Aktif || k.NA) return;
    const s = subKode_(k.Kode); m[s] = m[s] || { mx: 0, sk: 0, terisi: 0 };
    m[s].mx += k.NilaiMaks;
    const v = nilai[k.Kode]; if (v !== undefined && v !== null && v !== '') { m[s].sk += Math.min(k.NilaiMaks, Number(v)); m[s].terisi++; }
  });
  Object.keys(m).forEach(function (s) { m[s].persen = m[s].mx ? m[s].sk / m[s].mx * 100 : 0; });
  return m;
}

/** Kata kunci yang menandai pelanggaran golden rule / aturan baku perusahaan -> diusulkan Kritikal (daftar dapat diubah lewat Pengaturan KATA_KRITIKAL, pisahkan dengan koma). */
function kataKritikal_(temuan, params) {
  const norm = function (s) { return String(s || '').toLowerCase().replace(/[-_]+/g, ' ').replace(/\s+/g, ' ').trim(); };
  const daftar = String((params && params.KATA_KRITIKAL) || 'golden rule,aturan baku').split(/[,;\n]/).map(norm).filter(Boolean);
  const teks = norm((temuan.Uraian || '') + ' ' + (temuan.Persyaratan || ''));
  for (let i = 0; i < daftar.length; i++) if (teks.indexOf(daftar[i]) > -1) return daftar[i];
  return '';
}
/** Usulan kategori. Kritikal hanya diusulkan bila uraian memuat kata golden rule / aturan baku; penetapan akhir tetap Lead Auditor. */
function usulKategori_(temuan, semuaTemuan, subPersen, jumlahLokasi, params) {
  const s = subKode_(temuan.Kode), info = subPersen[s];
  const kk = kataKritikal_(temuan, params);
  if (kk) return { kategori: 'Kritikal', alasan: 'Uraian/acuan memuat "' + kk + '" — tidak sesuai golden rule / aturan baku perusahaan (potensi fatality)' };
  const ambangSkor = Number(params.AMBANG_MAYOR_SKOR || 50), ambangLok = Number(params.AMBANG_MAYOR_LOKASI || 30);
  if (info && info.terisi > 0 && info.persen < ambangSkor) return { kategori: 'Mayor', alasan: 'Skor sub-elemen ' + s + ' = ' + info.persen.toFixed(0) + '% (< ' + ambangSkor + '%)' };
  const lok = {};
  semuaTemuan.forEach(function (t) { if (t.AuditID === temuan.AuditID && subKode_(t.Kode) === s && t.Kategori !== 'Kritikal' && t.Kategori !== 'Mayor' && t.Lokasi) lok[lc_(String(t.Lokasi).replace(/^\s*#+\s*/, ''))] = 1; });
  if (temuan.Lokasi) lok[lc_(String(temuan.Lokasi).replace(/^\s*#+\s*/, ''))] = 1;
  const nLok = Object.keys(lok).length;
  if (jumlahLokasi > 0 && nLok / jumlahLokasi * 100 > ambangLok) return { kategori: 'Mayor', alasan: 'Temuan minor sub-elemen ' + s + ' pada ' + nLok + ' dari ' + jumlahLokasi + ' lokasi (> ' + ambangLok + '%)' };
  return { kategori: 'Minor', alasan: 'Ketidaksesuaian terhadap peraturan/standar' };
}

/* ============================== SIMPAN BATCH ============================== */

function paramsMap_() { const m = {}; readTable_('Pengaturan').forEach(function (x) { m[x.Kunci] = x.Nilai; }); return m; }

/**
 * Simpan banyak catatan sekaligus (antrean dari klien). Idempoten: upsert by ID.
 * p.items = [{t:'Penilaian', r:{...}} | {t:'Temuan', r:{...}, del:true}]
 */
function act_save_(u, p) {
  const items = p.items || [];
  if (!items.length) return ok_({ saved: 0 });
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const audits = {}; readTable_('Audit').forEach(function (a) { audits[a.ID] = a; });
    const kriteria = {}; readTable_('M_Kriteria').forEach(function (k) { kriteria[k.Kode] = k; });
    const pen = readTable_('Penugasan');
    const groups = {}, dels = {}, rejected = [];
    const params = paramsMap_();
    let temuanAll = null, picaAll = null;

    items.forEach(function (it) {
      const t = it.t, rec = it.r || {};
      try {
        if (!SCHEMA[t] || !WRITE_ROLES[t]) throw new Error('Tabel tidak boleh ditulis: ' + t);
        if (WRITE_ROLES[t].indexOf(u.role) < 0) throw new Error('Peran Anda tidak boleh mengubah ' + t);
        const sc = SCHEMA[t];
        if (!rec[sc.key]) throw new Error('Kunci kosong pada ' + t);
        if (u.role !== R.ADMIN) {  // akses per audit (server)
          if (t === 'Audit') { if (audits[rec.ID]) gate_(u, rec.ID, true); }
          else if (t === 'Penugasan') gate_(u, auditIdOf_(t, rec), true);
          else if (['Users', 'M_Elemen', 'M_Kriteria', 'Pengaturan'].indexOf(t) < 0) gate_(u, auditIdOf_(t, rec), false);
        }
        if (t === 'Penilaian') prepPenilaian_(u, rec, audits, kriteria, pen);
        else if (t === 'Temuan') { temuanAll = temuanAll || readTable_('Temuan'); prepTemuan_(u, rec, audits, temuanAll, !!it.del, params); }
        else if (t === 'Tindak_Lanjut') { temuanAll = temuanAll || readTable_('Temuan'); picaAll = picaAll || readTable_('Tindak_Lanjut'); prepPica_(u, rec, temuanAll, picaAll, !!it.del, params); }
        else if (t === 'Users') { if (!rec.Email) throw new Error('Email wajib'); rec.Email = lc_(rec.Email); }
        else if (t === 'Audit') {
          prepAudit_(u, rec, audits);
          const old = audits[rec.ID];
          if (old) { const d = []; ['Nama', 'Jenis', 'Tahun', 'LingkupLokasi', 'JumlahLokasi', 'TglMulai', 'TglSelesai', 'LeadAuditor', 'CatatanKunci'].forEach(function (f) { if (rec[f] !== undefined && String(rec[f]) !== String(old[f])) d.push(f + ': ' + String(old[f]).slice(0, 60) + ' → ' + String(rec[f]).slice(0, 60)); }); if (d.length) log_(u, 'UBAH_AUDIT', rec.ID, d.join(' | ')); }
        }
        else if (t === 'Pengaturan') throw new Error('Gunakan aksi saveParam.');
        if (it.del) { (dels[t] = dels[t] || []).push(String(rec[sc.key])); } else { (groups[t] = groups[t] || []).push(rec); }
      } catch (e) { rejected.push({ t: t, id: rec && (rec.ID || rec.Kode || rec.Email), msg: e.message }); }
    });

    let saved = 0;
    Object.keys(groups).forEach(function (t) {
      // de-duplikasi dalam batch (ambil yang terakhir)
      const sc = SCHEMA[t], seen = {}, list = [];
      groups[t].reverse().forEach(function (r) { const k = String(r[sc.key]); if (!seen[k]) { seen[k] = 1; list.push(r); } });
      list.reverse(); upsertRows_(t, list); saved += list.length;
      log_(u, 'SIMPAN', t, list.length + ' baris');
    });
    Object.keys(dels).forEach(function (t) { saved += deleteRows_(t, dels[t]); log_(u, 'HAPUS', t, dels[t].join(',')); });

    // Status temuan mengikuti status PICA (server sebagai sumber kebenaran)
    const touchedPica = groups.Tindak_Lanjut || [];
    if (touchedPica.length || (dels.Tindak_Lanjut || []).length) recalcTemuanStatus_(u);
    if (!saved && rejected.length) return { success: false, data: { saved: 0, rejected: rejected }, message: rejected[0].msg };
    return ok_({ saved: saved, rejected: rejected }, rejected.length ? 'Sebagian ditolak' : 'Tersimpan');
  } finally { lock.releaseLock(); }
}

function auditLocked_(a) { return !a || a.Status === 'Review' || a.Status === 'Disetujui'; }

function prepPenilaian_(u, rec, audits, kriteria, pen) {
  const a = audits[rec.AuditID]; if (!a) throw new Error('Audit tidak ditemukan');
  if (a.Status !== 'Berjalan') throw new Error('Nilai hanya dapat diubah saat audit berstatus Berjalan (status: ' + a.Status + ').');
  const k = kriteria[rec.Kode]; if (!k || !k.Unit) throw new Error('Butir kriteria tidak valid: ' + rec.Kode);
  if (rec.ID !== rec.AuditID + '|' + rec.Kode) throw new Error('ID penilaian tidak konsisten');
  if (u.role === R.AUDITOR) {
    const mine = pen.filter(function (x) { return x.AuditID === rec.AuditID && lc_(x.Email) === lc_(u.email); });
    const el = k.Elemen; const okEl = mine.some(function (x) { const s = String(x.Elemen || '*'); return s === '*' || s.split(',').map(function (z) { return z.trim(); }).indexOf(el) > -1; });
    if (!okEl) throw new Error('Elemen ' + el + ' tidak ditugaskan kepada Anda.');
  }
  rec.NA = Number(rec.NA) === 1 ? 1 : 0;
  if (rec.NA) {
    rec.AlasanNA = String(rec.AlasanNA || '').trim();
    if (!rec.AlasanNA) throw new Error('Alasan N/A butir ' + rec.Kode + ' wajib diisi (ditetapkan oleh auditor).');
    rec.Nilai = ''; rec.Selesai = rec.Selesai ? 1 : 0;
  } else { rec.AlasanNA = ''; }
  if (rec.NA) { /* tanpa nilai */ }
  else if (rec.Nilai === '' || rec.Nilai === null) { rec.Nilai = ''; }
  else {
    const n = Number(rec.Nilai);
    if (isNaN(n) || n < 0 || n > k.NilaiMaks) throw new Error('Nilai ' + rec.Kode + ' harus 0–' + k.NilaiMaks);
    rec.Nilai = n;
  }
  rec.Oleh = u.email; rec.TS = nowIso_(); rec.Selesai = rec.Selesai ? 1 : 0;
}

function prepAudit_(u, rec, audits) {
  const old = audits[rec.ID];
  if (old && old.Status === 'Disetujui') throw new Error('Audit yang sudah Disetujui tidak dapat diubah.');
  if (old) delete rec.Status; else rec.Status = 'Draft'; // status hanya lewat setStatus
  if (!old) { rec.DibuatOleh = u.email; rec.TglDibuat = nowIso_(); }
  ['LaporanDocUrl','LaporanPdfUrl','LaporanDocxUrl','LaporanTS'].forEach(function (f) { delete rec[f]; });
  if (!String(rec.Nama || '').trim()) throw new Error('Nama audit wajib diisi.');
}

function prepTemuan_(u, rec, audits, all, isDel, params) {
  const old = all.filter(function (t) { return t.ID === rec.ID; })[0];
  const a = audits[rec.AuditID || (old && old.AuditID)];
  if (!a) throw new Error('Audit tidak ditemukan');
  if (a.Status === 'Disetujui') throw new Error('Audit sudah Disetujui; temuan terkunci.');
  if (isDel) { if (old && old.Status !== 'Draft' && u.role !== R.LEAD) throw new Error('Hanya Lead Auditor yang dapat menghapus temuan yang sudah ditetapkan.'); return; }
  if (u.role === R.AUDITOR && old && lc_(old.Oleh) !== lc_(u.email)) throw new Error('Auditor hanya dapat mengubah temuan miliknya.');
  rec.TS = nowIso_();
  // Auditor tidak boleh menetapkan kategori final / status / tenggat (hanya Lead Auditor)
  if (u.role !== R.LEAD) { delete rec.Kategori; delete rec.Status; }
  // Tenggat perbaikan (overdue PICA) ditetapkan auditor (Lead/Auditor) per temuan — tidak ada nilai otomatis.
  if (rec.Tenggat !== undefined) { rec.Tenggat = String(rec.Tenggat || '').slice(0, 10); if (rec.Tenggat && !/^\d{4}-\d{2}-\d{2}$/.test(rec.Tenggat)) throw new Error('Format tenggat harus tanggal (YYYY-MM-DD).'); }
  if (old) delete rec.Oleh; else { rec.Oleh = u.email; rec.TglTemuan = rec.TglTemuan || todayIso_(); if (u.role !== R.LEAD) { rec.Status = 'Draft'; rec.Kategori = ''; } }
  if (u.role === R.LEAD) {
    if (rec.Kategori && ['Kritikal','Mayor','Minor','OFI'].indexOf(rec.Kategori) < 0) throw new Error('Kategori tidak valid');
    const kat = rec.Kategori !== undefined ? rec.Kategori : (old && old.Kategori);
    const wasDraft = !old || old.Status === 'Draft';
    if (kat && wasDraft) rec.Status = kat === 'OFI' ? 'Closed' : 'Open';
    if (!kat && wasDraft) rec.Status = 'Draft';
  }
  if (!String(rec.Uraian !== undefined ? rec.Uraian : (old && old.Uraian) || '').trim()) throw new Error('Uraian temuan wajib diisi.');
  const subP = persenSub_(krEfektif_(a.ID), nilaiMap_(a.ID));
  const us = usulKategori_(Object.assign({}, old || {}, rec), all, subP, a.JumlahLokasi || 0, params);
  rec.KategoriUsulan = us.kategori;
  // Nomor temuan HANYA dari server (berurutan, aman bila dua auditor mencatat bersamaan di perangkat berbeda).
  if (!old) { let mx = 0; all.forEach(function (t) { if (t.AuditID === a.ID) { const m = /(\d+)$/.exec(String(t.Nomor || '')); if (m && +m[1] > mx) mx = +m[1]; } }); rec.Nomor = 'HP-' + ('00' + (mx + 1)).slice(-3); } else delete rec.Nomor;
}

/** Kriteria dengan flag N/A yang ditetapkan AUDITOR pada audit ini (bukan lagi bawaan master). */
function krEfektif_(auditId, kr) {
  const na = {}; readTable_('Penilaian').forEach(function (x) { if (x.AuditID === auditId && Number(x.NA) === 1) na[x.Kode] = 1; });
  return (kr || readTable_('M_Kriteria')).map(function (k) { return Object.assign({}, k, { NA: na[k.Kode] ? 1 : 0 }); });
}
function nilaiMap_(auditId) { const m = {}; readTable_('Penilaian').forEach(function (x) { if (x.AuditID === auditId && x.Nilai !== '') m[x.Kode] = x.Nilai; }); return m; }

function prepPica_(u, rec, temuanAll, picaAll, isDel, params) {
  const old = picaAll.filter(function (x) { return x.ID === rec.ID; })[0];
  const tid = rec.TemuanID || (old && old.TemuanID);
  const t = temuanAll.filter(function (x) { return x.ID === tid; })[0];
  if (!t) throw new Error('Temuan tidak ditemukan');
  if (t.Kategori === 'OFI') throw new Error('OFI tidak memerlukan PICA.');
  // Tindak lanjut (PICA) berlanjut setelah laporan disetujui/dirilis — tidak dikunci oleh status audit.
  const aud = readTable_('Audit').filter(function (x) { return x.ID === t.AuditID; })[0], disetujui = !!aud && aud.Status === 'Disetujui';
  if (isDel) { if (u.role === R.AUDITEE && old && ['Open', 'Direncanakan'].indexOf(old.Status) < 0) throw new Error('PICA yang sudah diajukan tidak dapat dihapus.'); if (u.role === R.AUDITEE && disetujui) throw new Error('Rencana tindak lanjut sudah menjadi bagian laporan yang disetujui; tidak dapat dihapus.'); return; }
  rec.AuditID = t.AuditID; rec.TS = nowIso_();
  // Tindak lanjut DUA TAHAP. Tahap 1 = RENCANA (status Direncanakan; teks koreksi/korektif/PIC/target; masuk laporan).
  // Tahap 2 = PELAKSANAAN (status Diajukan + bukti; hanya setelah audit Disetujui); auditor/lead merespons di tahap ini saja.
  const nilai = function (f) { return String(rec[f] !== undefined ? rec[f] : (old && old[f]) || '').trim(); };
  if (old && disetujui && String(old.Koreksi || '').trim() && String(old.Korektif || '').trim()) { ['Koreksi', 'Korektif', 'PIC', 'PICEmail', 'Target'].forEach(function (f) { if (rec[f] !== undefined) rec[f] = old[f]; }); } // rencana terkunci setelah laporan disetujui
  if (['Direncanakan', 'Diajukan', 'Terverifikasi'].indexOf(rec.Status) > -1 && (!nilai('Koreksi') || !nilai('Korektif') || !nilai('Target'))) throw new Error('Isi tindakan koreksi, korektif, dan target terlebih dahulu.');
  if (rec.Status === 'Diajukan' && !disetujui) throw new Error('Bukti pelaksanaan baru dapat diajukan setelah audit berstatus Disetujui. Sebelum itu cukup isi rencana tindak lanjut (Simpan rencana).');
  if ((rec.Status === 'Terverifikasi' || rec.Status === 'Ditolak') && (!old || old.Status !== 'Diajukan')) throw new Error('Hanya tindak lanjut yang sudah diajukan beserta bukti yang dapat diverifikasi atau ditolak.');
  // Aturan 1: bukti perbaikan wajib (minimal 1 berkas/foto) sebelum diajukan atau diverifikasi.
  if (rec.Status === 'Diajukan' || rec.Status === 'Terverifikasi') {
    const adaBukti = readTable_('Bukti', true).some(function (b) { return b.TindakID === rec.ID; });
    if (!adaBukti) throw new Error('Unggah minimal satu bukti perbaikan (foto/berkas) sebelum ' + (rec.Status === 'Diajukan' ? 'mengajukan.' : 'memverifikasi.'));
  }
  // Aturan 2: pemisahan peran — pembuat/pengaju tidak boleh memverifikasi PICA-nya sendiri.
  if ((rec.Status === 'Terverifikasi' || rec.Status === 'Ditolak') && old && lc_(old.Oleh) === lc_(u.email)) throw new Error('Anda tidak dapat memverifikasi PICA yang Anda isi/ajukan sendiri. Minta Auditor atau Lead lain untuk memverifikasi.');
  if (u.role === R.AUDITEE) {
    if (!deptCocok_(t.Departemen, u.dept)) throw new Error('Temuan ini bukan untuk departemen Anda.');
    ['CatatanVerif','VerifOleh','VerifTS'].forEach(function (f) { delete rec[f]; });
    if (old && (old.Status === 'Terverifikasi')) throw new Error('PICA sudah terverifikasi.');
    if (old && old.Status === 'Diajukan') throw new Error('PICA sudah diajukan dan sedang menunggu verifikasi auditor.');
    if (['Open', 'Direncanakan', 'Diajukan'].indexOf(rec.Status || 'Open') < 0) throw new Error('Auditee hanya dapat menyimpan rencana atau mengajukan bukti.');
    if (!old) { rec.Oleh = u.email; rec.Status = rec.Status || 'Open'; }
  } else {
    // Auditor/Lead: verifikasi
    if (rec.Status === 'Terverifikasi' || rec.Status === 'Ditolak') { rec.VerifOleh = u.email; rec.VerifTS = nowIso_(); if (rec.Status === 'Ditolak' && !String(rec.CatatanVerif || '').trim()) throw new Error('Catatan penolakan wajib diisi.'); }
    if (!old) rec.Oleh = u.email;
  }
}

/** Temuan Closed hanya jika seluruh PICA-nya Terverifikasi; Review jika ada yang Diajukan. */
function recalcTemuanStatus_(u) {
  const t = readTable_('Temuan', true), p = readTable_('Tindak_Lanjut', true), upd = [];
  t.forEach(function (x) {
    if (!x.Kategori || x.Kategori === 'OFI' || x.Status === 'Draft') return;
    const mine = p.filter(function (y) { return y.TemuanID === x.ID; });
    let st = 'Open';
    if (mine.length && mine.every(function (y) { return y.Status === 'Terverifikasi'; })) st = 'Closed';
    else if (mine.some(function (y) { return y.Status === 'Diajukan'; })) st = 'Review';
    if (st !== x.Status) upd.push({ ID: x.ID, Status: st });
  });
  if (upd.length) { upsertRows_('Temuan', upd); log_(u, 'STATUS_TEMUAN', 'Temuan', upd.length + ' diperbarui'); }
}

/* ========================= STATUS AUDIT (alur kerja) ====================== */

/** Hapus baris sheet yang memenuhi syarat (satu kali baca, satu kali tulis). Mengembalikan jumlah baris terhapus. */
function hapusBaris_(name, pred) {
  const sh = sheet_(name), lr = sh.getLastRow(); if (lr < 2) return 0;
  const h = SCHEMA[name].h, lc = Math.max(sh.getLastColumn(), h.length), vals = sh.getRange(2, 1, lr - 1, lc).getValues();
  const keep = vals.filter(function (r) { const o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return !pred(o); });
  if (keep.length === vals.length) return 0;
  sh.getRange(2, 1, lr - 1, lc).clearContent(); if (keep.length) sh.getRange(2, 1, keep.length, lc).setValues(keep);
  invalidate_(name, true); return vals.length - keep.length;
}
/** Admin: hapus SATU audit beserta seluruh datanya. Cadangan spreadsheet dibuat dulu; nama audit harus diketik persis. Audit lain tidak tersentuh. */
/** Hapus = pindah ke tempat sampah (bisa dipulihkan Admin). Data tidak disentuh. */
function act_hapusAudit_(u, p) {
  need_(u, [R.ADMIN]);
  const a = readTable_('Audit', true).filter(function (x) { return x.ID === p.id; })[0]; if (!a) return fail_('Audit tidak ditemukan.');
  if (String(p.konfirmasi || '').trim() !== String(a.Nama || '').trim()) return fail_('Nama audit yang diketik tidak sama. Penghapusan dibatalkan.', 'KONFIRMASI_SALAH');
  upsertRows_('Audit', [{ ID: a.ID, DihapusPada: nowIso_(), DihapusOleh: u.email }]);
  log_(u, 'SAMPAHKAN_AUDIT', a.ID, a.Nama);
  return ok_({ ID: a.ID }, 'Audit "' + a.Nama + '" dipindah ke tempat sampah. Admin dapat memulihkannya.');
}
function act_pulihkanAudit_(u, p) {
  need_(u, [R.ADMIN]);
  const a = readTable_('Audit', true).filter(function (x) { return x.ID === p.id && x.DihapusPada; })[0]; if (!a) return fail_('Audit tidak ada di tempat sampah.');
  upsertRows_('Audit', [{ ID: a.ID, DihapusPada: '', DihapusOleh: '' }]);
  log_(u, 'PULIHKAN_AUDIT', a.ID, a.Nama);
  return ok_({ ID: a.ID }, 'Audit "' + a.Nama + '" dipulihkan.');
}
/** Buang PERMANEN audit yang sudah di tempat sampah (cadangan spreadsheet dibuat dulu). */
function act_hapusPermanen_(u, p) {
  need_(u, [R.ADMIN]);
  const a = readTable_('Audit', true).filter(function (x) { return x.ID === p.id; })[0]; if (!a) return fail_('Audit tidak ditemukan.');
  if (!a.DihapusPada) return fail_('Pindahkan audit ke tempat sampah dulu.');
  if (String(p.konfirmasi || '').trim() !== String(a.Nama || '').trim()) return fail_('Nama audit yang diketik tidak sama. Penghapusan dibatalkan.', 'KONFIRMASI_SALAH');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const cad = DriveApp.getFileById(ss_().getId()).makeCopy('CADANGAN sebelum hapus permanen audit ' + a.Nama + ' ' + nowIso_());
    const tid = {}; readTable_('Temuan', true).forEach(function (t) { if (t.AuditID === a.ID) tid[t.ID] = 1; });
    const ringkas = {};
    ringkas.Tindak_Lanjut = hapusBaris_('Tindak_Lanjut', function (x) { return x.AuditID === a.ID || !!tid[x.TemuanID]; });
    ['Bukti', 'Temuan', 'Penilaian', 'Penugasan', 'Praktik_Baik', 'Pertemuan', 'Kehadiran', 'Respon_Audit', 'DE_Dokumen'].forEach(function (n) { ringkas[n] = hapusBaris_(n, function (x) { return x.AuditID === a.ID; }); });
    ringkas.Audit = hapusBaris_('Audit', function (x) { return x.ID === a.ID; });
    bumpVer_(); log_(u, 'HAPUS_AUDIT', a.ID, a.Nama + ' | ' + JSON.stringify(ringkas));
    return ok_({ cadangan: cad.getName(), dihapus: ringkas }, 'Audit "' + a.Nama + '" dibuang permanen. Cadangan: ' + cad.getName());
  } finally { lock.releaseLock(); }
}
function act_setStatus_(u, p) {
  const to = p.status, lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const a = readTable_('Audit', true).filter(function (x) { return x.ID === p.id; })[0];
    if (!a) throw new Error('Audit tidak ditemukan.');
    gate_(u, a.ID, u.role === R.LEAD);
    const T = { 'Draft>Berjalan': [R.ADMIN, R.LEAD], 'Berjalan>Review': [R.LEAD], 'Review>Berjalan': [R.LEAD], 'Review>Disetujui': [R.PJO, R.ADMIN] };
    const key = a.Status + '>' + to; if (!T[key]) throw new Error('Perpindahan status ' + a.Status + ' → ' + to + ' tidak diizinkan.');
    need_(u, T[key]);
    if (to === 'Review') {
      // semua butir aktif harus terisi (kecuali di-force oleh Lead dengan alasan)
      invalidate_('Penilaian', true); invalidate_('M_Kriteria', true); // baca langsung dari sheet, bukan cache
      const kr = krEfektif_(a.ID).filter(function (k) { return k.Unit && k.Aktif && !k.NA; }), nm = nilaiMap_(a.ID);
      const kosongList = kr.filter(function (k) { return nm[k.Kode] === undefined; }), kosong = kosongList.length;
      if (kosong && !p.force) return fail_('Masih ' + kosong + ' dari ' + kr.length + ' butir kriteria belum dinilai (tersimpan di server: ' + Object.keys(nm).length + ' nilai). Contoh: ' + kosongList.slice(0, 5).map(function (k) { return k.Kode; }).join(', ') + '. Lengkapi, atau kirim paksa dengan alasan.', 'BELUM_LENGKAP');
      invalidate_('Temuan', true);
      const tanpaKat = readTable_('Temuan').filter(function (t) { return t.AuditID === a.ID && !t.Kategori; });
      if (tanpaKat.length) return fail_(tanpaKat.length + ' temuan belum ditetapkan kategorinya oleh Lead Auditor: ' + tanpaKat.slice(0, 10).map(function (t) { return t.Nomor || t.Kode; }).join(', ') + (tanpaKat.length > 10 ? ' …' : '') + '. Tetapkan kategori (Kritikal/Mayor/Minor/OFI) di menu Temuan sebelum audit dikirim ke Review agar semua temuan masuk laporan.', 'KATEGORI_KOSONG');
      const tanpaList = readTable_('Temuan').filter(function (t) { return t.AuditID === a.ID && t.Kategori && t.Kategori !== 'OFI' && t.Status !== 'Closed' && !t.Tenggat; }), tanpaTgl = tanpaList.length;
      if (tanpaTgl) return fail_(tanpaTgl + ' temuan belum memiliki tenggat perbaikan: ' + tanpaList.slice(0, 10).map(function (t) { return (t.Nomor || t.Kode) + ' (' + t.Kategori + ', ' + t.Status + ')'; }).join('; ') + (tanpaTgl > 10 ? ' …' : '') + '. Auditor wajib menetapkan tanggalnya (dasar status overdue PICA).', 'TENGGAT_KOSONG');
      const picaAll = readTable_('Tindak_Lanjut', true);
      const tanpaRencana = readTable_('Temuan').filter(function (t) { return t.AuditID === a.ID && t.Kategori && t.Kategori !== 'OFI' && t.Status !== 'Closed' && !picaAll.some(function (x) { return x.TemuanID === t.ID && String(x.Koreksi || '').trim() && String(x.Korektif || '').trim() && x.Target; }); });
      if (tanpaRencana.length) return fail_(tanpaRencana.length + ' temuan belum memiliki rencana tindak lanjut dari auditee: ' + tanpaRencana.slice(0, 10).map(function (t) { return (t.Nomor || t.Kode) + ' (' + (t.Departemen || 'tanpa departemen') + ')'; }).join('; ') + (tanpaRencana.length > 10 ? ' …' : '') + '. Auditee wajib mengisi koreksi, korektif, PIC, dan target di menu Tindak Lanjut PICA sebelum audit dikunci, agar laporan memuat rencana.', 'RENCANA_KOSONG');
      if (kosong) log_(u, 'REVIEW_PAKSA', a.ID, kosong + ' butir kosong; alasan: ' + (p.alasan || '-'));
    }
    if (a.Status === 'Review' && to === 'Berjalan') { if (!String(p.alasan || '').trim()) throw new Error('Alasan membuka kunci nilai wajib diisi.'); log_(u, 'BUKA_KUNCI', a.ID, p.alasan); }
    upsertRows_('Audit', [{ ID: a.ID, Status: to }]);
    log_(u, 'STATUS_AUDIT', a.ID, a.Status + ' → ' + to);
    return ok_({ id: a.ID, status: to });
  } finally { lock.releaseLock(); }
}

/* ============================ BUKTI (Drive) =============================== */

function act_upload_(u, p) {
  need_(u, [R.LEAD, R.AUDITOR, R.AUDITEE, R.ADMIN]);
  if (!p.b64 || !p.name) throw new Error('Berkas kosong.');
  if (p.b64.length > 7500000) throw new Error('Ukuran berkas terlalu besar (maks ± 5 MB).');
  const fid = prop_('FOLDER_BUKTI_AUDIT'); if (!fid) throw new Error('Folder bukti belum disiapkan.');
  const aud = readTable_('Audit').filter(function (x) { return x.ID === p.auditId; })[0]; if (!aud) throw new Error('Audit tidak ditemukan.');
  gate_(u, aud.ID, false);
  if (aud.Status === 'Disetujui') throw new Error('Audit sudah Disetujui.');
  if (u.role === R.AUDITEE) {
    const t = readTable_('Temuan').filter(function (x) { return x.ID === p.temuanId; })[0];
    if (!t || !deptCocok_(t.Departemen, u.dept)) throw new Error('Bukan temuan departemen Anda.');
  }
  if (p.id) { const ada = readTable_('Bukti', true).filter(function (x) { return x.ID === p.id; })[0]; if (ada) return ok_(ada, 'Bukti sudah tersimpan.'); } // idempoten: kirim ulang dari antrean offline tidak membuat berkas ganda
  const root = DriveApp.getFolderById(fid);
  const sub = String(aud.Tahun || 'umum'); const it = root.getFoldersByName(sub); const dir = it.hasNext() ? it.next() : root.createFolder(sub);
  const safe = String(p.name).replace(/[^\w.\- ()]/g, '_').substr(0, 80);
  const blob = Utilities.newBlob(Utilities.base64Decode(p.b64), p.mime || 'application/octet-stream', (p.kode || 'umum') + '_' + Date.now() + '_' + safe);
  const f = dir.createFile(blob);
  const rec = { ID: p.id || uuid_(), AuditID: p.auditId, Kode: p.kode || '', TemuanID: p.temuanId || '', TindakID: p.tindakId || '', Nama: safe, FileID: f.getId(), Url: f.getUrl(), Mime: blob.getContentType(), Ukuran: blob.getBytes().length, Oleh: u.email, TS: nowIso_() };
  upsertRows_('Bukti', [rec]); log_(u, 'UNGGAH_BUKTI', rec.Kode || rec.TemuanID, safe);
  return ok_(rec, 'Bukti tersimpan.');
}

function act_filePreview_(u, p) {
  const b = readTable_('Bukti').filter(function (x) { return x.ID === p.id; })[0]; if (!b) throw new Error('Bukti tidak ditemukan.');
  gate_(u, b.AuditID, false);
  if (u.role === R.AUDITEE) {
    const t = readTable_('Temuan').filter(function (x) { return x.ID === b.TemuanID; })[0];
    if (!t || !deptCocok_(t.Departemen, u.dept)) throw new Error('Akses ditolak.');
  }
  const f = DriveApp.getFileById(b.FileID), blob = f.getBlob();
  if (blob.getBytes().length > 4500000) return ok_({ nama: b.Nama, mime: b.Mime, besar: true, url: b.Url });
  return ok_({ nama: b.Nama, mime: blob.getContentType(), dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()), url: b.Url });
}

/* ============================ PENGGUNA & PARAMETER ======================== */

function act_changePassword_(u, p) {
  if (!checkCred_(u.email, String(p.lama || ''))) throw new Error('Kata sandi lama salah.');
  const n = String(p.baru || ''); if (n.length < 8) throw new Error('Kata sandi baru minimal 8 karakter.');
  setCred_(u.email, n); upsertRows_('Users', [{ Email: u.email, MustChange: 0 }], true); log_(u, 'GANTI_SANDI', u.email, '');
  revokeAll_(u.email);  // sesi di perangkat lain berakhir; perangkat ini mendapat token baru
  const su = Object.assign({}, u, { mustChange: false });
  return ok_({ token: buatSesi_(u.email), user: su }, 'Kata sandi diganti.');
}
function act_saveUser_(u, p) {
  need_(u, [R.ADMIN]);
  const email = lc_(p.Email); if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email tidak valid.');
  if (!R[p.Role]) throw new Error('Peran tidak valid.');
  const all = readTable_('Users', true), ex = all.filter(function (x) { return lc_(x.Email) === email; })[0];
  const admins = all.filter(function (x) { return x.Role === R.ADMIN && x.Aktif; });
  if (ex && ex.Role === R.ADMIN && ex.Aktif && (p.Role !== R.ADMIN || !p.Aktif) && admins.length <= 1) throw new Error('Minimal harus ada satu Admin aktif.');
  let pw = null;
  if (!ex) { pw = randomPw_(); setCred_(email, pw); }
  upsertRows_('Users', [{ Email: email, Nama: String(p.Nama || '').trim() || email, Role: p.Role, Departemen: deptList_(p.Departemen).join('; '), Aktif: p.Aktif ? 1 : 0, MustChange: ex ? (ex.MustChange || 0) : 1, Dibuat: ex ? ex.Dibuat : nowIso_(), NoReg: String(p.NoReg === undefined ? (ex ? ex.NoReg || '' : '') : p.NoReg).trim() }]);
  if (ex && (!p.Aktif || ex.Role !== p.Role)) revokeAll_(email);
  log_(u, ex ? 'UBAH_USER' : 'TAMBAH_USER', email, p.Role);
  return ok_({ email: email, passwordSementara: pw }, ex ? 'Pengguna diperbarui.' : 'Pengguna dibuat.');
}
function act_resetPassword_(u, p) {
  need_(u, [R.ADMIN]); const email = lc_(p.email);
  if (!readTable_('Users').some(function (x) { return lc_(x.Email) === email; })) throw new Error('Pengguna tidak ditemukan.');
  const pw = randomPw_(); setCred_(email, pw); upsertRows_('Users', [{ Email: email, MustChange: 1 }], true); revokeAll_(email); log_(u, 'RESET_SANDI', email, '');
  CacheService.getScriptCache().remove('fail_' + md5hex_(email));
  return ok_({ passwordSementara: pw }, 'Kata sandi sementara dibuat.');
}
function act_saveParam_(u, p) {
  need_(u, [R.ADMIN]);
  const cur = readTable_('Pengaturan', true).filter(function (x) { return x.Kunci === p.Kunci; })[0]; if (!cur) throw new Error('Parameter tidak dikenal.');
  if (cur.Terkunci && !p.konfirmasi) return fail_('Parameter regulasi dikunci. Konfirmasi perubahan diperlukan.', 'KONFIRMASI');
  if (cur.Terkunci && (isNaN(Number(p.Nilai)) || Number(p.Nilai) <= 0)) throw new Error('Nilai harus angka positif.');
  upsertRows_('Pengaturan', [{ Kunci: p.Kunci, Nilai: String(p.Nilai) }]);
  log_(u, cur.Terkunci ? 'UBAH_PARAMETER_REGULASI' : 'UBAH_PENGATURAN', p.Kunci, cur.Nilai + ' → ' + p.Nilai);
  return ok_(null, 'Tersimpan.');
}

/* ============================ LOGO & IDENTITAS ============================ */
function paramVal_(k) { const r = readTable_('Pengaturan').filter(function (x) { return x.Kunci === k; })[0]; return r ? String(r.Nilai || '') : ''; }
/** Baca PNG logo dari Drive → { bytes, w, h } atau null. */
function logoPng_() {
  const id = paramVal_('LOGO_ID'); if (!id) return null;
  try {
    const bytes = DriveApp.getFileById(id).getBlob().getBytes(), b = function (i) { return bytes[i] & 0xff; };
    if (bytes.length < 24 || b(0) !== 0x89 || b(1) !== 0x50 || b(2) !== 0x4e || b(3) !== 0x47) return null;
    return { bytes: bytes, id: id, w: ((b(16) << 24) | (b(17) << 16) | (b(18) << 8) | b(19)) >>> 0, h: ((b(20) << 24) | (b(21) << 16) | (b(22) << 8) | b(23)) >>> 0 };
  } catch (e) { return null; }
}
/** Identitas tampilan (publik): nama, teks, label, logo sebagai data-URL. */
function brand_() {
  const nama = paramVal_('NAMA_HEADER') || paramVal_('NAMA_PERUSAHAAN') || 'PT CONTOH MINERAL', id = paramVal_('LOGO_ID');
  let logo = '';
  if (id) {
    const c = cacheGet_('LOGO_' + id);
    if (c && c.d) logo = c.d;
    else { const lg = logoPng_(); if (lg) { logo = 'data:image/png;base64,' + Utilities.base64Encode(lg.bytes); cachePut_('LOGO_' + id, { d: logo }, 21600); } }
  }
  return { nama: nama, teks: paramVal_('TEKS_HEADER'), tag: paramVal_('TAG_HEADER'), sub: paramVal_('SUB_LOGIN'), logoId: id, logo: logo };
}
function act_uploadLogo_(u, p) {
  need_(u, [R.ADMIN]);
  if (!p.b64) throw new Error('Berkas kosong.');
  if (p.b64.length > 2000000) throw new Error('Logo terlalu besar (maks ± 1,4 MB). Perkecil gambarnya.');
  const bytes = Utilities.base64Decode(p.b64), b = function (i) { return bytes[i] & 0xff; };
  if (!(bytes.length > 24 && b(0) === 0x89 && b(1) === 0x50 && b(2) === 0x4e && b(3) === 0x47)) throw new Error('Logo harus berformat PNG.');
  const w = ((b(16) << 24) | (b(17) << 16) | (b(18) << 8) | b(19)) >>> 0, h = ((b(20) << 24) | (b(21) << 16) | (b(22) << 8) | b(23)) >>> 0;
  if (!w || !h || w > 4000 || h > 4000) throw new Error('Ukuran logo tidak wajar.');
  const old = paramVal_('LOGO_ID');
  const blob = Utilities.newBlob(bytes, 'image/png', 'Logo Perusahaan.png');
  const fid = prop_('FOLDER_TEMPLATE'); const f = fid ? DriveApp.getFolderById(fid).createFile(blob) : DriveApp.createFile(blob);
  upsertRows_('Pengaturan', [{ Kunci: 'LOGO_ID', Nilai: f.getId() }]);
  if (old && old !== f.getId()) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) { /* abaikan */ } }
  log_(u, 'UNGGAH_LOGO', f.getId(), w + 'x' + h);
  return ok_(brand_(), 'Logo tersimpan.');
}
function act_hapusLogo_(u) {
  need_(u, [R.ADMIN]);
  const old = paramVal_('LOGO_ID');
  upsertRows_('Pengaturan', [{ Kunci: 'LOGO_ID', Nilai: '' }]);
  if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) { /* abaikan */ } }
  log_(u, 'HAPUS_LOGO', old, '');
  return ok_(brand_(), 'Logo dikembalikan ke bawaan.');
}

/* ================================ LAPORAN ================================= */

function lampiranData_(auditId) {
  const audit = readTable_('Audit').filter(function (a) { return a.ID === auditId; })[0]; if (!audit) throw new Error('Audit tidak ditemukan.');
  const elemen = readTable_('M_Elemen'), kr = krEfektif_(auditId).filter(function (k) { return k.Aktif; });
  const nm = nilaiMap_(auditId), skor = hitungSkor_(elemen, kr, nm);
  return {
    audit: audit, elemen: elemen, kr: kr, nm: nm, skor: skor, params: paramsMap_(),
    temuan: readTable_('Temuan').filter(function (t) { return t.AuditID === auditId && t.Kategori; }),
    pica: readTable_('Tindak_Lanjut').filter(function (x) { return x.AuditID === auditId; }),
    praktik: readTable_('Praktik_Baik').filter(function (x) { return x.AuditID === auditId; }),
    pen: readTable_('Penugasan').filter(function (x) { return x.AuditID === auditId; }),
    pert: readTable_('Pertemuan').filter(function (x) { return x.AuditID === auditId; }),
    hadir: readTable_('Kehadiran').filter(function (x) { return x.AuditID === auditId; }),
    respon: readTable_('Respon_Audit').filter(function (x) { return x.AuditID === auditId; })
  };
}

const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
function tglId_(iso) { if (!iso) return '-'; const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Number(m[3]) + ' ' + BULAN[Number(m[2]) - 1] + ' ' + m[1] : String(iso); }

/* ===================== DOC ENGINE (aditif: sheet DE_Dokumen) ===================== */
// Placeholder {{KUNCI}} / {{KUNCI|pengubah}} di template Google Docs. Master tidak pernah disentuh (makeCopy).
// Nomor, kode verifikasi, hash & status HANYA diisi server. TERBIT = beku; ubah hanya lewat Tarik → draf baru.
const DE_HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
const DE_KUNCI_INFO = {
  NAMA: 'Nama perusahaan', NAMA_PERUSAHAAN: 'Nama perusahaan', ALAMAT: 'Alamat perusahaan', NO_IUJP: 'Nomor IUJP', PJO: 'Nama PJO', KOTA: 'Kota laporan',
  NAMA_AUDIT: 'Nama audit', TAHUN: 'Tahun audit', SKOR: 'Pencapaian SMKP (mis. 61,0%)', SKOR_ANGKA: 'Pencapaian tanpa tanda %',
  TGL_MULAI: 'Tanggal mulai audit', TGL_SELESAI: 'Tanggal selesai audit', TGL_PEMBUKAAN: 'Tanggal pertemuan pembukaan', TGL_PENUTUPAN: 'Tanggal pertemuan penutupan',
  LEAD_AUDITOR: 'Lead Auditor', LINGKUP: 'Lingkup lokasi', JUMLAH_TEMUAN: 'Jumlah temuan (tanpa OFI)', JUMLAH_KRITIKAL: 'Jumlah Kritikal', JUMLAH_MAYOR: 'Jumlah Mayor',
  JUMLAH_MINOR: 'Jumlah Minor', JUMLAH_OFI: 'Jumlah OFI', JUMLAH_PICA: 'Jumlah tindak lanjut', TANGGAL: 'Tanggal pembuatan dokumen',
  NOMOR: 'Nomor dokumen (server)', ALAMAT_HEAD_OFFICE: 'Alamat head office', ALAMAT_SITE: 'Alamat site', NAMA_SITE: 'Nama site / klien', JUMLAH_PEKERJA: 'Jumlah tenaga kerja', PERIODE_TINJAUAN: 'Periode tinjauan', PERIODE_AUDIT: 'Periode audit (mis. 8 s/d 24 Desember 2025)', SKOR_BULAT: 'Pencapaian tanpa %', SKOR_TERBILANG: 'Pencapaian terbilang', TIM_RINGKAS: 'Ringkasan tim auditor', JML_KRITIKAL: 'Jumlah Kritikal (teks)', JML_MAYOR: 'Jumlah Mayor (teks)', JML_MINOR: 'Jumlah Minor (teks)', TGL_LAPORAN: 'Tanggal laporan', TOTAL_PERSEN: 'Total pencapaian', KODE_VERIFIKASI: 'Kode verifikasi 20 karakter (server)', URL_VERIFIKASI: 'Tautan verifikasi publik (server)'
};
function deKode_() { return acak_(20, DE_HURUF); }
function deNomor_(tahun) {
  const pre = 'IASMKP/' + tahun + '/'; let mx = 0;
  readTable_('DE_Dokumen', true).forEach(function (x) { if (String(x.Nomor).indexOf(pre) === 0) mx = Math.max(mx, Number(String(x.Nomor).substr(pre.length)) || 0); });
  return pre + ('00' + (mx + 1)).slice(-3);
}
function deUrl_(kode) { const b = String(paramsMap_().URL_FRONTEND || '').replace(/\/+$/, ''); return b ? b + '/#/verifikasi/' + kode : ''; }
function f1id_(n) { return Number(n).toFixed(1).replace('.', ','); }
function deKunci_(D, nomor, kode) {
  const c = lapCtx_(D, nomor, kode), m = {};
  Object.keys(c).forEach(function (k) { if (typeof c[k] === 'string') m[k] = c[k]; });
  return m;
}
/** Pindai teks → daftar placeholder unik. Sintaks blok {{#..}} / {{?..}} belum didukung dan dilaporkan. */
function dePindaiTeks_(txt) {
  const re = /\{\{\s*([^{}|]+?)\s*((?:\|[^{}]*)?)\}\}/g, seen = {}, out = [], blok = []; let m;
  while ((m = re.exec(String(txt || ''))) !== null) {
    const key = m[1].trim(), mods = m[2] ? m[2].split('|').slice(1).map(function (s) { return s.trim(); }).filter(Boolean) : [];
    if (/^[#?\/]/.test(key)) { if (blok.indexOf(key) < 0) blok.push(key); continue; }
    const id = key.toUpperCase() + '|' + mods.join('|'); if (seen[id]) continue; seen[id] = 1;
    out.push({ kunci: key.toUpperCase(), pengubah: mods, dikenal: DE_KUNCI_INFO[key.toUpperCase()] !== undefined });
  }
  return { kunci: out, blokTidakDidukung: blok };
}
function deUbah_(v, mod) {
  const parts = String(mod).split(':'), k = parts[0].trim().toLowerCase(), arg = parts.slice(1).join(':'); v = String(v === undefined || v === null ? '' : v);
  if (k === 'kapital') return v.toUpperCase();
  if (k === 'kecil') return v.toLowerCase();
  if (k === 'judul') return v.toLowerCase().replace(/(^|\s)(\S)/g, function (x, s, c) { return s + c.toUpperCase(); });
  if (k === 'ribuan') { const n = Number(v.replace(',', '.')); return isNaN(n) ? v : String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
  if (k === 'rupiah') { const n = Number(v); return isNaN(n) ? v : 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
  if (k === 'tanggal') return tglId_(v);
  if (k === 'bawaan') return v === '' ? arg : v;
  return v;
}
/** raw = teks placeholder utuh "{{ KUNCI | pengubah }}" → nilai final. */
function deNilai_(raw, map) {
  const sc = dePindaiTeks_(raw); if (!sc.kunci.length) return '';
  const it = sc.kunci[0]; let v = map[it.kunci] === undefined ? '' : map[it.kunci];
  it.pengubah.forEach(function (m) { v = deUbah_(v, m); });
  return v;
}
/** Ganti semua placeholder pada satu bagian dokumen; gaya ikut penanda (insertText di posisi yang sama). */
function deIsiBagian_(sec, map, lapor) {
  if (!sec) return;
  const pat = '\\{\\{[^{}]+\\}\\}'; let guard = 0, r = sec.findText(pat);
  while (r && guard++ < 2000) {
    const el = r.getElement().asText(), s = r.getStartOffset(), e = r.getEndOffsetInclusive(), raw = el.getText().substring(s, e + 1);
    const sc = dePindaiTeks_(raw); if (!sc.kunci.length || !sc.kunci[0].dikenal) lapor.kosong.push(raw);
    const val = deNilai_(raw, map);
    el.deleteText(s, e); if (val !== '') el.insertText(s, val);
    r = sec.findText(pat);
  }
}
function deTeksDoc_(doc) {
  let t = doc.getBody().getText(); try { const h = doc.getHeader(); if (h) t += '\n' + h.getText(); } catch (e) {} try { const f = doc.getFooter(); if (f) t += '\n' + f.getText(); } catch (e) {}
  return t;
}

function act_deScan_(u) {
  need_(u, [R.LEAD, R.ADMIN]);
  const P = paramsMap_(), tersedia = Object.keys(DE_KUNCI_INFO).map(function (k) { return { kunci: k, arti: DE_KUNCI_INFO[k] }; }), kenal = lapKenal_();
  if (P.TEMPLATE_DOCX_ID) {
    const sc = oxPindai_(tplBlob_(P.TEMPLATE_DOCX_ID), kenal);
    return ok_({ ada: true, mode: 'docx', nama: 'Template laporan (.docx)', kunci: sc.skalar.map(function (k) { return { kunci: k, pengubah: [], dikenal: !!kenal[k] }; }), blok: sc.blok, baris: sc.baris, blokTidakDidukung: [], bukaTanpaTutup: sc.bukaTanpaTutup, tersedia: tersedia, tidakDikenal: sc.tidakDikenal }, sc.skalar.length + ' placeholder, ' + sc.blok.length + ' blok, ' + sc.baris.length + ' baris berulang ditemukan.');
  }
  const id = P.TEMPLATE_DOC_ID;
  if (!id) return ok_({ ada: false, tersedia: tersedia }, 'Belum ada template. Unggah template .docx di Pengaturan, atau laporan dibangun otomatis (Google Docs).');
  const doc = DocumentApp.openById(id), sc = dePindaiTeks_(deTeksDoc_(doc));
  return ok_({ ada: true, mode: 'docs', nama: doc.getName(), kunci: sc.kunci, blokTidakDidukung: sc.blokTidakDidukung, tersedia: tersedia, tidakDikenal: sc.kunci.filter(function (k) { return !k.dikenal; }).map(function (k) { return k.kunci; }) }, sc.kunci.length + ' placeholder ditemukan (Google Docs hanya mendukung nilai tunggal; untuk tabel berulang gunakan template .docx).');
}

function deDokumenAudit_(auditId) { return readTable_('DE_Dokumen', true).filter(function (x) { return x.AuditID === auditId; }); }

function act_generateReport_(u, p) {
  need_(u, [R.LEAD, R.ADMIN]); gate_(u, p.auditId, u.role === R.LEAD);
  const D = lampiranData_(p.auditId), a = D.audit, P = D.params;
  if (a.Status !== 'Review' && a.Status !== 'Disetujui') throw new Error('Laporan dibuat setelah audit berstatus Review.');
  const ada = deDokumenAudit_(a.ID);
  if (ada.some(function (x) { return x.Status === 'TERBIT'; })) throw new Error('Laporan sudah TERBIT dan dibekukan. Tarik dahulu bila perlu membuat draf baru.');
  const draf = ada.filter(function (x) { return x.Status === 'DRAF'; })[0];
  const dokId = draf ? draf.ID : uuid_(), nomor = draf ? draf.Nomor : deNomor_(a.Tahun), kode = draf ? draf.KodeVerifikasi : deKode_();
  const C = lapCtx_(D, nomor, kode); D.ctx = C; D.map = {}; Object.keys(C).forEach(function (k) { if (typeof C[k] === 'string') D.map[k] = C[k]; });
  const name = 'Laporan Audit Internal SMKP ' + a.Tahun + ' - ' + (P.NAMA_PERUSAHAAN || 'PT CONTOH MINERAL') + ' [' + nomor.replace(/\//g, '-') + ']';
  const lapor = { kosong: [] }, fid = prop_('FOLDER_LAPORAN'); let doc, docId, mode, f;
  if (P.TEMPLATE_DOCX_ID) {
    const res = oxBuild_(tplBlob_(P.TEMPLATE_DOCX_ID), C, name); lapor.kosong = res.kosong.map(function (k) { return '{{' + k + '}}'; });
    f = fid ? DriveApp.getFolderById(fid).createFile(res.blob) : DriveApp.createFile(res.blob); docId = f.getId(); mode = 'docx';
  } else {
    if (P.TEMPLATE_DOC_ID) {
      const copy = DriveApp.getFileById(P.TEMPLATE_DOC_ID).makeCopy(name); docId = copy.getId(); doc = DocumentApp.openById(docId);
      deIsiBagian_(doc.getBody(), D.map, lapor);
      try { deIsiBagian_(doc.getHeader(), D.map, lapor); } catch (e) {} try { deIsiBagian_(doc.getFooter(), D.map, lapor); } catch (e) {}
      doc.saveAndClose(); mode = 'template';
    } else {
      doc = DocumentApp.create(name); const body = doc.getBody(); body.clear(); buildReport_(body, D); doc.saveAndClose(); docId = doc.getId(); mode = 'dibangun';
    }
    f = DriveApp.getFileById(docId); if (fid) f.moveTo(DriveApp.getFolderById(fid));
  }
  upsertRows_('DE_Dokumen', [{ ID: dokId, AuditID: a.ID, Jenis: 'LAPORAN', Nomor: nomor, Status: 'DRAF', DataIsian: JSON.stringify(D.map), Penandatangan: '', KodeVerifikasi: kode, HashPdf: '', Segel: '', Berkas: JSON.stringify({ docId: docId, docUrl: f.getUrl(), mode: mode }), Dibuat: nowIso_(), Terbit: '', Oleh: u.email, Catatan: '' }]);
  upsertRows_('Audit', [{ ID: a.ID, LaporanDocUrl: f.getUrl(), LaporanDocxUrl: mode === 'docx' ? f.getUrl() : '', LaporanTS: nowIso_() }]);
  log_(u, 'BUAT_LAPORAN', a.ID, mode + ' ' + nomor);
  const w = [];
  if (lapor.kosong.length) w.push(lapor.kosong.length + ' placeholder tidak dikenal dikosongkan: ' + lapor.kosong.slice(0, 5).join(', '));
  const lengkapi = [['NAMA_SITE', 'Nama site'], ['ALAMAT_PERUSAHAAN', 'Alamat perusahaan'], ['JUMLAH_PEKERJA', 'Jumlah pekerja'], ['KOTA_LAPORAN', 'Kota laporan'], ['NO_IUJP', 'Nomor IUJP']].filter(function (x) { return !P[x[0]]; }).map(function (x) { return x[1]; });
  if (lengkapi.length) w.push('Lengkapi di Pengaturan: ' + lengkapi.join(', ') + '.');
  if (!C.TIM.length) w.push('Belum ada Lead Auditor / Auditor pada Penugasan — tabel tim kosong.');
  return ok_({ docId: docId, url: f.getUrl(), nomor: nomor, kode: kode, mode: mode, peringatan: w }, 'Dokumen laporan dibuat (DRAF).');
}

function act_exportReport_(u, p) {
  need_(u, [R.LEAD, R.ADMIN, R.PJO]); gate_(u, p.auditId, false);
  const a = readTable_('Audit').filter(function (x) { return x.ID === p.auditId; })[0]; if (!a || !a.LaporanDocUrl) throw new Error('Buat dokumen laporan terlebih dahulu.');
  const dokA = deDokumenAudit_(a.ID), terbit = dokA.filter(function (x) { return x.Status === 'TERBIT'; })[0], draf = dokA.filter(function (x) { return x.Status === 'DRAF'; })[0];
  if (terbit && p.format === 'pdf') { const b = JSON.parse(terbit.Berkas || '{}'); return ok_({ ID: a.ID, LaporanPdfUrl: b.pdfUrl || a.LaporanPdfUrl, terbit: true }, 'PDF resmi (TERBIT) dibekukan.'); }
  const bk = JSON.parse(((terbit || draf || {}).Berkas) || '{}');
  if (p.format === 'docx' && bk.mode === 'docx') return ok_({ ID: a.ID, LaporanDocxUrl: a.LaporanDocxUrl || a.LaporanDocUrl }, 'Berkas .docx sudah tersedia.');
  const m = a.LaporanDocUrl.match(/\/d\/([\w-]+)/); const id = m[1], f = DriveApp.getFileById(id), fid = prop_('FOLDER_LAPORAN'), dir = fid ? DriveApp.getFolderById(fid) : null;
  const base = f.getName().replace(/\.docx$/i, ''); const out = {};
  if (p.format === 'pdf') {
    let blob; try { blob = f.getAs('application/pdf'); } catch (e) { throw new Error('Konversi PDF otomatis gagal. Unduh .docx, buka di Word → Simpan sebagai PDF, lalu unggah PDF itu pada tombol Terbitkan.'); }
    blob.setName(base + '.pdf'); const pdf = dir ? dir.createFile(blob) : DriveApp.createFile(blob); out.LaporanPdfUrl = pdf.getUrl();
  } else {
    const r = UrlFetchApp.fetch('https://docs.google.com/feeds/download/documents/export/Export?id=' + id + '&exportFormat=docx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Gagal ekspor Docx (' + r.getResponseCode() + ').');
    const blob = r.getBlob().setName(base + '.docx'); const dx = dir ? dir.createFile(blob) : DriveApp.createFile(blob); out.LaporanDocxUrl = dx.getUrl();
  }
  out.ID = a.ID; upsertRows_('Audit', [out]); log_(u, 'EKSPOR_LAPORAN', a.ID, p.format);
  return ok_(out, 'Berkas ' + String(p.format).toUpperCase() + ' dibuat.');
}

function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }
function deSegel_(kode, hash, nomor, auditId) { return hmac_([kode, hash, nomor, auditId].join('|')); }

function act_terbitLaporan_(u, p) {
  need_(u, [R.LEAD, R.ADMIN]); gate_(u, p.auditId, u.role === R.LEAD);
  const a = readTable_('Audit').filter(function (x) { return x.ID === p.auditId; })[0]; if (!a) throw new Error('Audit tidak ditemukan.');
  if (a.Status !== 'Disetujui') throw new Error('Laporan hanya dapat diterbitkan setelah audit berstatus Disetujui.');
  if (p.pdfB64 && String(p.pdfB64).length > 32000000) throw new Error('PDF terlalu besar (maks ± 23 MB).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const dok = deDokumenAudit_(a.ID); if (dok.some(function (x) { return x.Status === 'TERBIT'; })) throw new Error('Laporan sudah TERBIT.');
    const d = dok.filter(function (x) { return x.Status === 'DRAF'; })[0]; if (!d) throw new Error('Buat dokumen laporan terlebih dahulu.');
    const b = JSON.parse(d.Berkas || '{}'), fid = prop_('FOLDER_LAPORAN'); let blob;
    if (p.pdfB64) {
      // Jalur utama: PDF final yang dibuat dari .docx (Word → Simpan sebagai PDF) diunggah; server yang menghitung hash & menyegel.
      const bytes = Utilities.base64Decode(p.pdfB64);
      if (!(bytes.length > 8 && (bytes[0] & 0xff) === 0x25 && (bytes[1] & 0xff) === 0x50 && (bytes[2] & 0xff) === 0x44 && (bytes[3] & 0xff) === 0x46)) throw new Error('Berkas yang diunggah bukan PDF.');
      blob = Utilities.newBlob(bytes, 'application/pdf', 'Laporan Audit Internal SMKP ' + a.Tahun + ' [' + d.Nomor.replace(/\//g, '-') + '].pdf'); b.sumberPdf = 'unggah';
    } else {
      const f = DriveApp.getFileById(b.docId);
      try { blob = f.getAs('application/pdf').setName(f.getName().replace(/\.docx$/i, '') + '.pdf'); } catch (e) { throw new Error('Konversi PDF otomatis gagal. Unggah PDF hasil "Simpan sebagai PDF" dari Word.'); }
      b.sumberPdf = 'konversi';
    }
    const hash = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, blob.getBytes()));
    const pdf = fid ? DriveApp.getFolderById(fid).createFile(blob) : DriveApp.createFile(blob);
    b.pdfUrl = pdf.getUrl(); b.pdfId = pdf.getId();
    const t = nowIso_();
    upsertRows_('DE_Dokumen', [{ ID: d.ID, Status: 'TERBIT', HashPdf: hash, Segel: deSegel_(d.KodeVerifikasi, hash, d.Nomor, a.ID), Berkas: JSON.stringify(b), Terbit: t, Penandatangan: JSON.stringify([{ nama: u.nama, email: u.email, peran: ROLE_LABEL[u.role] || u.role, waktu: t }]) }]);
    upsertRows_('Audit', [{ ID: a.ID, LaporanPdfUrl: b.pdfUrl }]);
    log_(u, 'TERBIT_LAPORAN', a.ID, d.Nomor + ' ' + hash.substr(0, 12) + ' ' + b.sumberPdf);
    return ok_({ nomor: d.Nomor, kode: d.KodeVerifikasi, hash: hash, pdfUrl: b.pdfUrl, urlVerifikasi: deUrl_(d.KodeVerifikasi), sumber: b.sumberPdf }, 'Laporan TERBIT dan dibekukan.');
  } finally { lock.releaseLock(); }
}

/** TERBIT → DITARIK (alasan wajib). Kode lama tidak lagi valid pada verifikasi publik. */
function act_tarikLaporan_(u, p) {
  need_(u, [R.LEAD, R.ADMIN]); gate_(u, p.auditId, u.role === R.LEAD);
  const alasan = String(p.alasan || '').trim(); if (alasan.length < 5) throw new Error('Alasan penarikan wajib diisi (minimal 5 karakter).');
  const d = deDokumenAudit_(p.auditId).filter(function (x) { return x.Status === 'TERBIT'; })[0]; if (!d) throw new Error('Tidak ada laporan TERBIT untuk audit ini.');
  upsertRows_('DE_Dokumen', [{ ID: d.ID, Status: 'DITARIK', Catatan: alasan.substr(0, 300) }]);
  upsertRows_('Audit', [{ ID: p.auditId, LaporanDocUrl: '', LaporanPdfUrl: '', LaporanDocxUrl: '' }]);
  log_(u, 'TARIK_LAPORAN', p.auditId, d.Nomor + ' — ' + alasan.substr(0, 120));
  return ok_(null, 'Laporan ditarik. Anda dapat membuat draf baru.');
}

/** Verifikasi publik (GET): hanya data non-sensitif. Dibatasi 60 percobaan/menit. */
function verifikasi_(kodeRaw) {
  const cache = CacheService.getScriptCache(), k = 'vf_' + Math.floor(Date.now() / 60000), n = Number(cache.get(k) || 0);
  if (n >= 60) return fail_('Terlalu banyak permintaan verifikasi. Coba lagi sebentar.');
  cache.put(k, String(n + 1), 120);
  const kode = String(kodeRaw || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (kode.length !== 20) return fail_('Kode verifikasi harus 20 karakter.');
  const d = readTable_('DE_Dokumen').filter(function (x) { return x.KodeVerifikasi === kode; })[0];
  if (!d) return fail_('Kode tidak ditemukan.', 'TIDAK_ADA');
  const a = readTable_('Audit').filter(function (x) { return x.ID === d.AuditID; })[0] || {}, P = paramsMap_();
  const segelOk = d.Status === 'TERBIT' && samaAman_(deSegel_(d.KodeVerifikasi, d.HashPdf, d.Nomor, d.AuditID), d.Segel);
  return ok_({ valid: d.Status === 'TERBIT' && segelOk, status: d.Status, nomor: d.Nomor, judul: 'Laporan ' + (a.Nama || 'Audit Internal SMKP'), tahun: a.Tahun || '', perusahaan: P.NAMA_PERUSAHAAN || '', terbit: d.Terbit, hash: d.HashPdf, segelOk: segelOk, catatan: d.Status === 'DITARIK' ? 'Dokumen ini telah ditarik oleh penerbit.' : '' });
}

/* ===================== MODUL LAPORAN v2.1 — mengikuti Laporan Internal Audit SMKP 2025 ===================== */
// Dua jalur keluaran, satu sumber data (lapCtx_):
//  (1) TEMPLATE .DOCX (utama)  → mesin OOXML: unzip → isi word/document.xml → zip. Tampilan identik dengan laporan 2025
//      (sampul, daftar isi, tabel per sub-elemen, heat-map, grafik radar, tanda tangan, Lampiran I–VI, halaman lanskap).
//  (2) Google Docs (cadangan)  → template Docs ber-placeholder skalar, atau dibangun otomatis (buildReport_).
// Sintaks template .docx:  {{KUNCI|pengubah}} · {{#BLOK}}…{{/BLOK}} · {{^BLOK}}…{{/BLOK}} · {{@BARIS}} / {{@BARIS:TIPE}}

function oxEsc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function oxLook_(ctx, key) { for (let c = ctx; c; c = c.up) { if (c.v && c.v[key] !== undefined) return c.v[key]; } return undefined; }
function oxPStart_(xml, i) { return Math.max(xml.lastIndexOf('<w:p>', i), xml.lastIndexOf('<w:p ', i)); }
function oxRStart_(xml, i) { return Math.max(xml.lastIndexOf('<w:tr>', i), xml.lastIndexOf('<w:tr ', i)); }

/** Blok paragraf/tabel: {{#N}}…{{/N}} (array → ulang; nilai terisi → sekali) dan {{^N}}…{{/N}} (tampil bila kosong). */
function oxBlok_(xml, ctx, rep) {
  const re = /\{\{([#^])([A-Z0-9_]+)\}\}/g; let out = '', pos = 0, m;
  while ((m = re.exec(xml)) !== null) {
    const ps = oxPStart_(xml, m.index), pe = xml.indexOf('</w:p>', m.index) + 6, tok = '{{/' + m[2] + '}}', ci = xml.indexOf(tok, pe);
    if (ci < 0) throw new Error('Template: penutup ' + tok + ' tidak ditemukan.');
    const cs = oxPStart_(xml, ci), ce = xml.indexOf('</w:p>', ci) + 6, inner = xml.substring(pe, cs), val = oxLook_(ctx, m[2]);
    out += xml.substring(pos, ps);
    let items;
    if (m[1] === '#') {
      if (Array.isArray(val)) items = val.map(function (x) { return { v: (x !== null && typeof x === 'object') ? x : { TEKS: x } }; });
      else items = val ? [null] : [];
    } else items = (!val || (Array.isArray(val) && !val.length)) ? [null] : [];
    if (val === undefined) rep.kosong.push(m[2]);
    items.forEach(function (it) { out += oxExpand_(inner, it ? { v: it.v, up: ctx } : ctx, rep); });
    pos = ce; re.lastIndex = ce;
  }
  return out + xml.substring(pos);
}

/** Baris tabel berulang: {{@N}} atau {{@N:T}} (beberapa prototipe baris berurutan; dipilih lewat item.T). */
function oxBaris_(xml, ctx, rep) {
  const re = /\{\{@([A-Z0-9_]+)(?::([A-Z0-9_]+))?\}\}/; let out = '', rest = xml, m;
  while ((m = re.exec(rest)) !== null) {
    const name = m[1], rs = oxRStart_(rest, m.index); out += rest.substring(0, rs);
    let pos = rs; const protos = [];
    while (rest.substr(pos, 5) === '<w:tr' && /[ >]/.test(rest.charAt(pos + 5))) {
      const e = rest.indexOf('</w:tr>', pos) + 7, rowXml = rest.substring(pos, e), mm = rowXml.match(/\{\{@([A-Z0-9_]+)(?::([A-Z0-9_]+))?\}\}/);
      if (!mm || mm[1] !== name) break;
      protos.push({ t: mm[2] || '', x: rowXml.replace(mm[0], '') }); pos = e;
    }
    const items = oxLook_(ctx, name);
    if (items === undefined) rep.kosong.push(name);
    (items || []).forEach(function (it) {
      const p = protos.length > 1 ? protos.filter(function (q) { return q.t === it.T; })[0] : protos[0];
      if (p) out += oxExpand_(p.x, { v: it, up: ctx }, rep);
    });
    rest = rest.substring(pos);
  }
  return out + rest;
}

/** Nilai tunggal {{KUNCI|pengubah}}; boleh juga di dalam atribut (mis. w:fill="{{WARNA}}"). */
function oxSkalar_(xml, ctx, rep) {
  return xml.replace(/\{\{\s*([A-Za-z0-9_]+)\s*((?:\|[^{}]*)?)\}\}/g, function (all, key, mods) {
    let v = oxLook_(ctx, key); if (v === undefined) v = oxLook_(ctx, key.toUpperCase());
    if (v === undefined || v === null) { rep.kosong.push(key); v = ''; }
    v = String(v);
    if (mods) mods.split('|').slice(1).forEach(function (m) { if (m.trim()) v = deUbah_(v, m); });
    return oxEsc_(v).replace(/\r?\n/g, '</w:t><w:br/><w:t xml:space="preserve">');
  });
}

function oxExpand_(xml, ctx, rep) { return oxSkalar_(oxBaris_(oxBlok_(xml, ctx, rep), ctx, rep), ctx, rep); }

function oxRender_(xml, ctx, rep) {
  return oxExpand_(xml, { v: ctx, up: null }, rep).replace(/<\/w:tcPr><\/w:tc>/g, '</w:tcPr><w:p/></w:tc>').replace(/<w:tc><\/w:tc>/g, '<w:tc><w:p/></w:tc>');
}

/** Ganti cache grafik radar (kategori + nilai) pada chartN.xml. */
function oxGrafik_(xml, labels, nilai) {
  const n = labels.length;
  xml = xml.replace(/(<c:cat>[\s\S]*?<c:strCache>)[\s\S]*?(<\/c:strCache>)/, function (a, b, c) {
    return b + '<c:ptCount val="' + n + '"/>' + labels.map(function (l, i) { return '<c:pt idx="' + i + '"><c:v>' + oxEsc_(l) + '</c:v></c:pt>'; }).join('') + c;
  });
  return xml.replace(/(<c:val>[\s\S]*?<c:numCache>)[\s\S]*?(<\/c:numCache>)/, function (a, b, c) {
    return b + '<c:formatCode>0.0%</c:formatCode><c:ptCount val="' + n + '"/>' + nilai.map(function (v, i) { return '<c:pt idx="' + i + '"><c:v>' + (Number(v) / 100) + '</c:v></c:pt>'; }).join('') + c;
  });
}

/** Template .docx + data → blob .docx. Berkas biner (gambar, gaya, penomoran) dibawa apa adanya. */
/**
 * Ganti logo pada template dengan logo yang diunggah Admin (Pengaturan → Logo).
 * Logo dikenali dari teks alternatif gambar yang mengandung "LOGO"; bila tidak ada, dipakai gambar yang
 * paling sering berulang (≥ 2×) pada bagian itu. Ukuran disesuaikan (rasio dijaga) di dalam kotak logo lama.
 */
function oxLogo_(out, lg) {
  const idx = {}; out.forEach(function (b, i) { idx[b.getName()] = i; });
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', NM = 'word/media/logo_perusahaan.png';
  let dipakai = false;
  Object.keys(idx).filter(function (n) { return /^word\/(document|header\d*)\.xml$/.test(n); }).forEach(function (n) {
    const relN = n.replace(/^word\//, 'word/_rels/') + '.rels'; if (idx[relN] === undefined) return;
    let xml = out[idx[n]].getDataAsString('UTF-8'), ada = 0;
    const dr = xml.match(/<w:drawing>[\s\S]*?<\/w:drawing>/g) || [];
    const info = dr.map(function (d) { const e = d.match(/r:embed="([^"]+)"/), t = d.match(/<wp:docPr [^>]*>/); return { d: d, rid: e ? e[1] : '', mark: !!(t && /(descr|title)="[^"]*logo/i.test(t[0])) }; }).filter(function (x) { return x.rid; });
    let target = info.filter(function (x) { return x.mark; });
    if (!target.length) {
      const cnt = {}; info.forEach(function (x) { cnt[x.rid] = (cnt[x.rid] || 0) + 1; });
      let best = '', bn = 1; Object.keys(cnt).forEach(function (k) { if (cnt[k] > bn) { bn = cnt[k]; best = k; } });
      target = info.filter(function (x) { return best && x.rid === best; });
    }
    if (!target.length) return;
    target.forEach(function (x) {
      const m = x.d.match(/<wp:extent cx="(\d+)" cy="(\d+)"/); if (!m) return;
      const cx = Number(m[1]), cy = Number(m[2]), s = Math.min(cx / lg.w, cy / lg.h), nw = Math.round(lg.w * s), nh = Math.round(lg.h * s);
      let nd = x.d.replace(/r:embed="[^"]+"/, 'r:embed="rIdLogoPerusahaan"').replace(/<wp:extent cx="\d+" cy="\d+"/, '<wp:extent cx="' + nw + '" cy="' + nh + '"')
        .replace(/(<a:ext cx=")\d+(" cy=")\d+(")/, '$1' + nw + '$2' + nh + '$3').replace(/<a:srcRect[^>]*\/>/g, '');
      xml = xml.replace(x.d, function () { return nd; }); ada++;
    });
    if (!ada) return;
    out[idx[n]] = Utilities.newBlob(xml, 'application/xml', n);
    let rels = out[idx[relN]].getDataAsString('UTF-8');
    if (rels.indexOf('rIdLogoPerusahaan') < 0) rels = rels.replace('</Relationships>', '<Relationship Id="rIdLogoPerusahaan" Type="' + REL + '" Target="media/logo_perusahaan.png"/></Relationships>');
    out[idx[relN]] = Utilities.newBlob(rels, 'application/xml', relN); dipakai = true;
  });
  if (!dipakai) return;
  out.push(Utilities.newBlob(lg.bytes, 'image/png', NM));
  const ct = idx['[Content_Types].xml'];
  if (ct !== undefined) { let c = out[ct].getDataAsString('UTF-8'); if (!/Extension="png"/i.test(c)) { c = c.replace('<Override', '<Default Extension="png" ContentType="image/png"/><Override'); out[ct] = Utilities.newBlob(c, 'application/xml', '[Content_Types].xml'); } }
}

function oxBuild_(templateBlob, C, nama) {
  const parts = Utilities.unzip(templateBlob.setContentType('application/zip')), out = [], rep = { kosong: [] };
  parts.forEach(function (p) {
    const n = p.getName();
    if (n === 'word/document.xml') out.push(Utilities.newBlob(oxRender_(p.getDataAsString('UTF-8'), C, rep), 'application/xml', n));
    else if (/^word\/(header|footer)\d*\.xml$/.test(n)) out.push(Utilities.newBlob(oxRender_(p.getDataAsString('UTF-8'), C, rep), 'application/xml', n));
    else if (/^word\/charts\/chart\d+\.xml$/.test(n)) out.push(Utilities.newBlob(oxGrafik_(p.getDataAsString('UTF-8'), C.GRAFIK_LABEL || [], C.GRAFIK_NILAI || []), 'application/xml', n));
    else out.push(p);
  });
  const uniq = {}; rep.kosong.forEach(function (k) { uniq[k] = 1; });
  const lg = logoPng_(); if (lg) { try { oxLogo_(out, lg); } catch (e) { /* logo bawaan template tetap dipakai */ } }
  return { blob: Utilities.zip(out, nama + '.docx').setContentType('application/vnd.openxmlformats-officedocument.wordprocessingml.document').setName(nama + '.docx'), kosong: Object.keys(uniq) };
}

/** Pindai template .docx: placeholder yang ada, mana yang dikenal (ada di data contoh), dan blok yang tidak berpasangan. */
function oxPindai_(templateBlob, C) {
  const parts = Utilities.unzip(templateBlob.setContentType('application/zip')); let xml = '';
  parts.forEach(function (p) { if (p.getName() === 'word/document.xml') xml = p.getDataAsString('UTF-8'); });
  if (!xml) throw new Error('Berkas bukan .docx yang valid (word/document.xml tidak ada).');
  const teks = xml.replace(/<[^>]+>/g, ''), skalar = {}, blok = {}, baris = {}, tutup = {};
  let m, re = /\{\{\s*([A-Za-z0-9_]+)\s*(?:\|[^{}]*)?\}\}/g; while ((m = re.exec(teks)) !== null) skalar[m[1]] = 1;
  re = /\{\{([#^])([A-Z0-9_]+)\}\}/g; while ((m = re.exec(teks)) !== null) blok[m[2]] = 1;
  re = /\{\{@([A-Z0-9_]+)(?::[A-Z0-9_]+)?\}\}/g; while ((m = re.exec(teks)) !== null) baris[m[1]] = 1;
  re = /\{\{\/([A-Z0-9_]+)\}\}/g; while ((m = re.exec(teks)) !== null) tutup[m[1]] = 1;
  const bukaTanpaTutup = Object.keys(blok).filter(function (k) { return !tutup[k]; });
  const dikenal = function (k) { return C[k] !== undefined; };
  return {
    skalar: Object.keys(skalar), blok: Object.keys(blok), baris: Object.keys(baris),
    tidakDikenal: Object.keys(skalar).filter(function (k) { return !dikenal(k); }).concat(Object.keys(blok).filter(function (k) { return !dikenal(k); })).concat(Object.keys(baris).filter(function (k) { return !dikenal(k); })),
    bukaTanpaTutup: bukaTanpaTutup, ukuranXml: xml.length
  };
}

/* ---------- Pemformat ---------- */
const SATUAN_ = ['nol', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
function terbilang_(n) {
  n = Math.floor(Math.abs(Number(n) || 0));
  if (n < 12) return SATUAN_[n];
  if (n < 20) return terbilang_(n - 10) + ' belas';
  if (n < 100) return terbilang_(Math.floor(n / 10)) + ' puluh' + (n % 10 ? ' ' + terbilang_(n % 10) : '');
  if (n < 200) return 'seratus' + (n % 100 ? ' ' + terbilang_(n % 100) : '');
  if (n < 1000) return terbilang_(Math.floor(n / 100)) + ' ratus' + (n % 100 ? ' ' + terbilang_(n % 100) : '');
  if (n < 2000) return 'seribu' + (n % 1000 ? ' ' + terbilang_(n % 1000) : '');
  if (n < 1000000) return terbilang_(Math.floor(n / 1000)) + ' ribu' + (n % 1000 ? ' ' + terbilang_(n % 1000) : '');
  return String(n);
}
/** 61 → "enam puluh satu"; 61,4 → "enam puluh satu koma empat". */
function terbilangDes_(x) {
  const s = Number(x).toFixed(1), p = s.split('.'), t = terbilang_(Number(p[0]));
  return p[1] === '0' ? t : t + ' koma ' + p[1].split('').map(function (c) { return SATUAN_[Number(c)]; }).join(' ');
}
function angkaId_(n, d) { const f = Math.pow(10, d); return (Math.round(Number(n) * f) / f).toFixed(d).replace('.', ','); }
function nomId_(n) { n = Number(n); return n === Math.floor(n) ? String(n) : angkaId_(n, 1); }
function pctId_(n, d) { return angkaId_(n, d) + '%'; }
function pctBulat_(n) { n = Number(n); return (n === Math.floor(n) ? String(n) : angkaId_(n, 1)) + '%'; }
const BLN3_ = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
function tglPendek_(iso) { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Number(m[3]) + ' ' + BLN3_[Number(m[2]) - 1] + ' ' + m[1].slice(2) : String(iso || '-'); }
/** "8 s/d 24 Desember 2025", lintas bulan/tahun ditangani. */
function periode_(a, b) {
  const x = String(a || '').match(/^(\d{4})-(\d{2})-(\d{2})/), y = String(b || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!x && !y) return '-'; if (!x || !y) return tglId_(a || b);
  if (x[1] === y[1] && x[2] === y[2]) return Number(x[3]) + ' s/d ' + Number(y[3]) + ' ' + BULAN[Number(y[2]) - 1] + ' ' + y[1];
  if (x[1] === y[1]) return Number(x[3]) + ' ' + BULAN[Number(x[2]) - 1] + ' s/d ' + Number(y[3]) + ' ' + BULAN[Number(y[2]) - 1] + ' ' + y[1];
  return tglId_(a) + ' s/d ' + tglId_(b);
}
function hex2_(n) { return ('0' + Math.max(0, Math.min(255, Math.round(n))).toString(16)).slice(-2).toUpperCase(); }
/** Skala 3 warna ala Excel: min merah F8696B → median kuning FFEB84 → maks hijau 63BE7B. */
function heat_(v, mn, md, mx) {
  const A = [0xF8, 0x69, 0x6B], M = [0xFF, 0xEB, 0x84], Z = [0x63, 0xBE, 0x7B]; let a, b, t;
  if (mx === mn) return 'FFEB84';
  if (v <= md) { a = A; b = M; t = md === mn ? 1 : (v - mn) / (md - mn); } else { a = M; b = Z; t = mx === md ? 1 : (v - md) / (mx - md); }
  return [0, 1, 2].map(function (i) { return hex2_(a[i] + (b[i] - a[i]) * t); }).join('');
}
function barisParam_(txt) { return String(txt || '').split(/\r?\n/).map(function (s) { return s.trim(); }).filter(Boolean); }
function urutKode_(a, b) {
  const pa = String(a).split('.'), pb = String(b).split('.'), R_ = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = i === 0 ? (R_[pa[0]] || 0) : Number(pa[i] || 0), y = i === 0 ? (R_[pb[0]] || 0) : Number(pb[i] || 0); if (x !== y) return x - y;
  }
  return 0;
}

/** Semua data laporan: nilai tunggal + daftar (dipakai mesin .docx, template Docs, dan pembangun otomatis). */
function lapCtx_(D, nomor, kode) {
  const a = D.audit, P = D.params, S = D.skor, per = P.NAMA_PERUSAHAAN || 'PT CONTOH MINERAL', usr = readTable_('Users'), total = S.total;
  const elByKode = {}; D.elemen.forEach(function (e) { elByKode[e.Kode] = e; });
  const krBy = {}; D.kr.forEach(function (k) { krBy[k.Kode] = k; });
  const elLabel = function (kd) { const e = elByKode[kd]; return e ? e.Kode + '. ' + String(e.Nama).toUpperCase() : String(kd); };
  const subLabel = function (kd) { const k = krBy[kd]; return k ? k.Kode + '. ' + k.Nama : String(kd); };
  const elOf = function (kd) { return String(kd).split('.')[0]; };
  const urut = function (x, y) { return urutKode_(x.Kode, y.Kode); };

  // Tim auditor (Lead + Auditor), nomor register dari Users.NoReg
  const seen = {}, tim = [];
  D.pen.filter(function (x) { return x.Peran === 'Lead Auditor' || x.Peran === 'Auditor'; }).sort(function (x, y) { return (x.Peran === 'Lead Auditor' ? 0 : 1) - (y.Peran === 'Lead Auditor' ? 0 : 1); }).forEach(function (x) {
    const em = lc_(x.Email); if (seen[em]) return; seen[em] = 1;
    const u = usr.filter(function (z) { return lc_(z.Email) === em; })[0] || {};
    tim.push({ NO: String(tim.length + 1), NAMA: x.Nama || u.Nama || x.Email, REG: u.NoReg || '-', PERAN: x.Peran });
  });
  if (!tim.length && a.LeadAuditor) tim.push({ NO: '1', NAMA: a.LeadAuditor, REG: '-', PERAN: 'Lead Auditor' });
  const lead = (tim.filter(function (x) { return x.PERAN === 'Lead Auditor'; })[0] || tim[0] || {}).NAMA || a.LeadAuditor || '';
  const pasang = function (txt) { return barisParam_(txt).map(function (l) { const p = l.split('|'); return { NAMA: (p[0] || '').trim(), PERAN: (p[1] || '').trim() }; }); };
  let dkInt = pasang(P.PENGESAH_INTERNAL); if (!dkInt.length && P.PJO_NAMA) dkInt = [{ NAMA: P.PJO_NAMA, PERAN: 'PJO ' + per }];
  const dkEks = pasang(P.PENGESAH_EKSTERNAL);

  // Praktik baik per sub-elemen
  const pg = {}; D.praktik.forEach(function (x) { const s = subKode_(x.Kode); (pg[s] = pg[s] || []).push(String(x.Uraian || '').trim()); });
  const praktik = Object.keys(pg).sort(urutKode_).map(function (s) { return { ELEMEN: elLabel(elOf(s)), SUB: krBy[s] ? subLabel(s) : '-', URAIAN: pg[s] }; });

  // Temuan per kategori — digabung per sub-elemen (satu baris "HP IV.2", uraian berupa daftar angka per butir)
  const tf = function (kat) {
    const g = {}; D.temuan.filter(function (t) { return t.Kategori === kat; }).sort(urut).forEach(function (t) { const s = subKode_(t.Kode); (g[s] = g[s] || []).push(t); });
    const item = function (t) { return String(t.Uraian || '') + (t.Lokasi ? ' (Lokasi: ' + t.Lokasi + ')' : ''); };
    return Object.keys(g).sort(urutKode_).map(function (s) {
      const L = g[s];
      return { NOMOR: 'HP ' + s, URAIAN: L.length > 1 ? L.map(function (t, i) { return (i + 1) + '. ' + item(t); }).join('\n') : item(L[0]), KATEGORI: kat };
    });
  };
  const kritikal = tf('Kritikal'), mayor = tf('Mayor'), minor = tf('Minor');
  const jml = function (l) { return l.length ? l.length + ' Ketidaksesuaian' : 'Tidak ada'; };

  // Tabel 4 + grafik
  const pers = S.per.map(function (e) { return e.persen; }), mn = Math.min.apply(null, pers), mx = Math.max.apply(null, pers), srt = pers.slice().sort(function (x, y) { return x - y; }), md = srt.length ? srt[Math.floor((srt.length - 1) / 2)] + (srt.length % 2 ? 0 : (srt[srt.length / 2] - srt[Math.floor((srt.length - 1) / 2)]) / 2) : 0;
  const nilai = S.per.map(function (e, i) {
    return { NO: String(i + 1), ELEMEN: String(e.nama).toUpperCase(), MAX: pctBulat_(e.bobot * 100), PEMATUHAN: pctId_(e.persen * e.bobot, 1), PERSEN: pctId_(e.persen, 1), WARNA: heat_(e.persen, mn, md, mx) };
  });
  const sumBobot = S.per.reduce(function (s, e) { return s + e.bobot * 100; }, 0);

  // Lampiran I
  const lamp = []; let tMax = 0, tAud = 0;
  S.per.forEach(function (e, i) {
    const el = elByKode[e.kode]; if (i > 0) lamp.push({ T: 'G' });
    lamp.push({ T: 'E', EL: el.Kode, NAMA: String(el.Nama).toUpperCase(), BOBOT: pctBulat_(el.Bobot * 100), MAX: nomId_(e.max), AUDIT: nomId_(e.skor), PERSEN: pctId_(e.persen * el.Bobot, 1) });
    tMax += e.max; tAud += e.skor;
    const ks = D.kr.filter(function (k) { return k.Elemen === el.Kode; }).sort(function (x, y) { return (x.Urutan || 0) - (y.Urutan || 0); });
    const skorK = function (k) { if (k.NA) return 'N/A'; const v = D.nm[k.Kode]; return (v === undefined || v === '') ? '-' : nomId_(Math.min(k.NilaiMaks, v)); };
    ks.forEach(function (k) {
      if (k.Level === 'sub') {
        const anak = ks.filter(function (z) { return z.Induk === k.Kode; });
        if (anak.length) {
          const ada = anak.filter(function (z) { return !z.NA; }); let s = 0, adaNilai = false;
          ada.forEach(function (z) { const v = D.nm[z.Kode]; if (v !== undefined && v !== '') { s += Math.min(z.NilaiMaks, v); adaNilai = true; } });
          lamp.push({ T: 'S', EL: el.Kode, SUB: k.Kode, NAMA: k.Nama, MAX: ada.length ? nomId_(ada.reduce(function (q, z) { return q + z.NilaiMaks; }, 0)) : 'N/A', AUDIT: ada.length ? (adaNilai ? nomId_(s) : '-') : 'N/A', WARNA_AUDIT: 'FAC090' });
        } else lamp.push({ T: 'S', EL: el.Kode, SUB: k.Kode, NAMA: k.Nama, MAX: k.NA ? 'N/A' : nomId_(k.NilaiMaks), AUDIT: skorK(k), WARNA_AUDIT: 'FFFF99' });
      } else lamp.push({ T: 'SS', EL: el.Kode, SUB: k.Induk, KODE: k.Kode, NAMA: k.Nama, MAX: k.NA ? 'N/A' : nomId_(k.NilaiMaks), AUDIT: skorK(k) });
    });
  });

  // Lampiran II (PICA)
  const tById = {}; D.temuan.forEach(function (t) { tById[t.ID] = t; });
  const picaBy = {}; D.pica.forEach(function (x) { (picaBy[x.TemuanID] = picaBy[x.TemuanID] || []).push(x); });
  const pica = [];
  const picaT = D.temuan.filter(function (t) { return t.Kategori && t.Kategori !== 'OFI'; }), katSub = {}, rk = { Kritikal: 1, Mayor: 2, Minor: 3 };
  picaT.forEach(function (t) { const s = subKode_(t.Kode); (katSub[s] = katSub[s] || {})[t.Kategori] = 1; });
  picaT.sort(function (x, y) { return urutKode_(subKode_(x.Kode), subKode_(y.Kode)) || (rk[x.Kategori] - rk[y.Kategori]) || urutKode_(x.Kode, y.Kode); });
  let prevKey = '';
  picaT.forEach(function (t) {
    const s = subKode_(t.Kode), key = s + '|' + t.Kategori, awal = key !== prevKey; prevKey = key;
    // Nomor digabung per sub-elemen: hanya baris pertama kelompok yang memuat nomor. Bila sub-elemen memuat >1 kategori, kategori ditulis di bawah nomor.
    let nomor = awal ? ('HP ' + s + (Object.keys(katSub[s]).length > 1 ? '\n(' + t.Kategori + ')' : '')) : '';
    const why = [t.Why1, t.Why2, t.Why3, t.Why4, t.Why5].filter(Boolean).join(' → '), akar = String(t.AkarMasalah || why || '-'), tg = t.Tenggat ? tglPendek_(t.Tenggat) : '';
    const rows = picaBy[t.ID] || [];
    if (!rows.length) { pica.push({ NOMOR: nomor, URAIAN: String(t.Uraian || '') + (t.Lokasi ? ' (Lokasi: ' + t.Lokasi + ')' : ''), AKAR: akar, TINDAKAN: '-', PIC: t.PICDitunjuk || t.Departemen || '-', TARGET: tg || '-' }); return; }
    rows.forEach(function (x) { pica.push({ NOMOR: nomor, URAIAN: String(t.Uraian || '') + (t.Lokasi ? ' (Lokasi: ' + t.Lokasi + ')' : ''), AKAR: akar, TINDAKAN: [x.Koreksi, x.Korektif].filter(Boolean).join('\n') || '-', PIC: x.PIC || t.PICDitunjuk || t.Departemen || '-', TARGET: tg || (x.Target ? tglPendek_(x.Target) : '-') }); nomor = ''; });
  });
  const hadir = function (j) { return D.hadir.filter(function (x) { return x.Jenis === j; }).map(function (x, i) { return { NO: String(i + 1), NAMA: x.Nama || '', JABATAN: x.Jabatan || '', PERUSAHAAN: x.Perusahaan || '' }; }); };
  const ofi = D.temuan.filter(function (t) { return t.Kategori === 'OFI'; }).sort(urut).map(function (t) {
    const s = subKode_(t.Kode), u = usr.filter(function (z) { return lc_(z.Email) === lc_(t.Oleh); })[0];
    return { ELEMEN: elLabel(elOf(t.Kode)), SUB: krBy[s] ? subLabel(s) : s, URAIAN: String(t.Uraian || ''), AUDITOR: (u && u.Nama) || lead, TANGGAL: tglId_(t.TglTemuan || a.TglPenutupan || todayIso_()) };
  });

  const skorTxt = Math.abs(total - Math.round(total)) < 0.05 ? String(Math.round(total)) : angkaId_(total, 1);
  const c = {
    NAMA: per, NAMA_PERUSAHAAN: per, ALAMAT: P.ALAMAT_PERUSAHAAN || '', ALAMAT_HEAD_OFFICE: P.ALAMAT_PERUSAHAAN || '', ALAMAT_SITE: P.ALAMAT_SITE || P.ALAMAT_PERUSAHAAN || '', NAMA_SITE: P.NAMA_SITE || '',
    NO_IUJP: P.NO_IUJP || '', PJO: P.PJO_NAMA || '', KOTA: P.KOTA_LAPORAN || '', JUMLAH_PEKERJA: P.JUMLAH_PEKERJA || '-', PERIODE_TINJAUAN: P.PERIODE_TINJAUAN || '-',
    NAMA_AUDIT: a.Nama || '', TAHUN: String(a.Tahun || ''), SKOR: pctId_(total, 1), SKOR_ANGKA: angkaId_(total, 1), SKOR_BULAT: skorTxt, SKOR_TERBILANG: terbilangDes_(skorTxt.replace(',', '.')),
    TGL_MULAI: a.TglMulai || '', TGL_SELESAI: a.TglSelesai || '', TGL_PEMBUKAAN: a.TglPembukaan || '', TGL_PENUTUPAN: a.TglPenutupan || '',
    PERIODE_AUDIT: periode_(a.TglMulai, a.TglSelesai), LEAD_AUDITOR: lead, LINGKUP: a.LingkupLokasi || '',
    TIM_RINGKAS: tim.map(function (x) { return x.PERAN + ' ' + x.NAMA + (x.REG && x.REG !== '-' ? ', nomor register ' + x.REG : ''); }).join('; ') || '-',
    JUMLAH_TEMUAN: String(kritikal.length + mayor.length + minor.length), JUMLAH_KRITIKAL: String(kritikal.length), JUMLAH_MAYOR: String(mayor.length), JUMLAH_MINOR: String(minor.length), JUMLAH_OFI: String(ofi.length), JUMLAH_PICA: String(D.pica.length),
    JML_KRITIKAL: jml(kritikal), JML_MAYOR: jml(mayor), JML_MINOR: jml(minor),
    ADA_KRITIKAL: kritikal.length ? '1' : '', ADA_MAYOR: mayor.length ? '1' : '', ADA_MINOR: minor.length ? '1' : '', ADA_PRAKTIK: praktik.length ? '1' : '', ADA_DIKETAHUI_EKS: dkEks.length ? '1' : '',
    TGL_LAPORAN: tglId_(todayIso_()), TANGGAL: tglId_(todayIso_()), NOMOR: nomor || '', KODE_VERIFIKASI: kode || '', URL_VERIFIKASI: kode ? deUrl_(kode) : '',
    TOTAL_MAX: pctBulat_(sumBobot), TOTAL_PEMATUHAN: pctId_(total, 1), TOTAL_PERSEN: pctId_(total, 1), TOTAL_BOBOT: pctBulat_(sumBobot), L_MAX: nomId_(tMax), L_AUDIT: nomId_(tAud),
    TIM: tim, DIKETAHUI_INT: dkInt, DIKETAHUI_EKS: dkEks, DISTRIBUSI: barisParam_(P.DISTRIBUSI), PRAKTIK: praktik, KRITIKAL: kritikal, MAYOR: mayor, MINOR: minor, NILAI: nilai, LAMP: lamp, PICA: pica,
    HADIR_PEMBUKAAN: hadir('Pembukaan'), HADIR_PENUTUPAN: hadir('Penutupan'), OFI: ofi, RESPON: D.respon.map(function (x) { return String(x.Uraian || ''); }),
    GRAFIK_LABEL: S.per.map(function (e) { return String(e.nama).toUpperCase(); }), GRAFIK_NILAI: S.per.map(function (e) { return e.persen; })
  };
  return c;
}

/* ---------- Kunci yang dikenal (untuk Pindai Template) ---------- */
const LAP_KENAL_ = ('NAMA NAMA_PERUSAHAAN ALAMAT ALAMAT_HEAD_OFFICE ALAMAT_SITE NAMA_SITE NO_IUJP PJO KOTA JUMLAH_PEKERJA PERIODE_TINJAUAN NAMA_AUDIT TAHUN SKOR SKOR_ANGKA SKOR_BULAT SKOR_TERBILANG ' +
  'TGL_MULAI TGL_SELESAI TGL_PEMBUKAAN TGL_PENUTUPAN PERIODE_AUDIT LEAD_AUDITOR LINGKUP TIM_RINGKAS JUMLAH_TEMUAN JUMLAH_KRITIKAL JUMLAH_MAYOR JUMLAH_MINOR JUMLAH_OFI JUMLAH_PICA ' +
  'JML_KRITIKAL JML_MAYOR JML_MINOR ADA_KRITIKAL ADA_MAYOR ADA_MINOR ADA_PRAKTIK ADA_DIKETAHUI_EKS TGL_LAPORAN TANGGAL NOMOR KODE_VERIFIKASI URL_VERIFIKASI ' +
  'TOTAL_MAX TOTAL_PEMATUHAN TOTAL_PERSEN TOTAL_BOBOT L_MAX L_AUDIT TIM DIKETAHUI_INT DIKETAHUI_EKS DISTRIBUSI PRAKTIK KRITIKAL MAYOR MINOR NILAI LAMP PICA HADIR_PEMBUKAAN HADIR_PENUTUPAN OFI RESPON ' +
  'NO REG PERAN ELEMEN SUB TEKS URAIAN NOMOR KATEGORI MAX PEMATUHAN PERSEN WARNA EL BOBOT AUDIT WARNA_AUDIT KODE AKAR TINDAKAN PIC TARGET JABATAN PERUSAHAAN AUDITOR').split(' ');
function lapKenal_() { const m = {}; LAP_KENAL_.forEach(function (k) { m[k] = 1; }); return m; }

function tplBlob_(id) { try { return DriveApp.getFileById(id).getBlob(); } catch (e) { throw new Error('Template .docx tidak dapat dibuka. Unggah ulang di Pengaturan → Template laporan.'); } }

/** Admin mengunggah template .docx (disimpan di folder Template, ID dicatat di parameter TEMPLATE_DOCX_ID). */
function act_uploadTemplate_(u, p) {
  need_(u, [R.ADMIN]);
  if (!p.b64) throw new Error('Berkas kosong.');
  if (p.b64.length > 20000000) throw new Error('Template terlalu besar (maks ± 14 MB).');
  const bytes = Utilities.base64Decode(p.b64);
  if (!(bytes.length > 4 && (bytes[0] & 0xff) === 0x50 && (bytes[1] & 0xff) === 0x4b)) throw new Error('Berkas bukan .docx (bukan arsip ZIP).');
  const blob = Utilities.newBlob(bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'Template Laporan SMKP.docx');
  const sc = oxPindai_(Utilities.newBlob(bytes, 'application/zip', 'x.zip'), lapKenal_());
  if (sc.bukaTanpaTutup.length) throw new Error('Template tidak valid: blok tanpa penutup {{/…}} → ' + sc.bukaTanpaTutup.join(', '));
  const fid = prop_('FOLDER_TEMPLATE'); const f = fid ? DriveApp.getFolderById(fid).createFile(blob) : DriveApp.createFile(blob);
  upsertRows_('Pengaturan', [{ Kunci: 'TEMPLATE_DOCX_ID', Nilai: f.getId() }]);
  log_(u, 'UNGGAH_TEMPLATE', f.getId(), sc.skalar.length + ' placeholder');
  return ok_({ id: f.getId(), url: f.getUrl(), skalar: sc.skalar.length, blok: sc.blok.length, baris: sc.baris.length, tidakDikenal: sc.tidakDikenal }, 'Template laporan tersimpan.');
}

/* ---------- Google Docs: pembangun otomatis (cadangan) mengikuti susunan laporan 2025 ---------- */
function buildReport_(body, D) {
  const C = D.ctx || lapCtx_(D, D.map && D.map.NOMOR, D.map && D.map.KODE_VERIFIKASI), CEN = DocumentApp.HorizontalAlignment.CENTER;
  function para(txt, o) {
    o = o || {}; const x = body.appendParagraph(String(txt)); x.setFontFamily('Arial').setFontSize(o.size || 11).setBold(!!o.bold);
    x.setAlignment(o.align || DocumentApp.HorizontalAlignment.JUSTIFY); x.setLineSpacing(1.15); x.setSpacingAfter(o.after === undefined ? 6 : o.after); return x;
  }
  const h = function (t) { return para(t, { bold: true, align: DocumentApp.HorizontalAlignment.LEFT, size: 12 }); };
  function table(rows, o) {
    o = o || {}; const t = body.appendTable(rows); t.setFontFamily('Arial').setFontSize(9);
    if (o.head !== false && rows.length) { const r0 = t.getRow(0); for (let i = 0; i < r0.getNumCells(); i++) r0.getCell(i).setBackgroundColor(o.headColor || '#D9D9D9').editAsText().setBold(true); }
    (o.fills || []).forEach(function (f) { t.getRow(f[0]).getCell(f[1]).setBackgroundColor('#' + f[2]); });
    body.appendParagraph(''); return t;
  }
  para('LAPORAN INTERNAL AUDIT', { size: 18, bold: true, align: CEN, after: 2 });
  para('PENERAPAN SISTEM MANAJEMEN KESELAMATAN', { size: 14, bold: true, align: CEN, after: 2 });
  para('PERTAMBANGAN MINERAL DAN BATUBARA', { size: 14, bold: true, align: CEN, after: 18 });
  para(String(C.NAMA_PERUSAHAAN).toUpperCase(), { size: 16, bold: true, align: CEN, after: 12 });
  para('ALAMAT HEAD OFFICE : ' + String(C.ALAMAT_HEAD_OFFICE).toUpperCase(), { align: CEN, size: 10, after: 2 });
  para('ALAMAT SITE OFFICE : ' + String(C.ALAMAT_SITE).toUpperCase(), { align: CEN, size: 10, after: 2 });
  if (C.NAMA_SITE) para('SITE ' + String(C.NAMA_SITE).toUpperCase(), { align: CEN, size: 10, after: 12 });
  para('PELAKSANAAN AUDIT : ' + C.PERIODE_AUDIT, { align: CEN, bold: true, after: 12 });
  if (C.NOMOR) para('Nomor dokumen: ' + C.NOMOR + (C.KODE_VERIFIKASI ? ' — kode verifikasi ' + C.KODE_VERIFIKASI : '') + (C.URL_VERIFIKASI ? ' — ' + C.URL_VERIFIKASI : ''), { align: CEN, size: 9 });
  body.appendPageBreak();
  h('Daftar Isi');
  ['1. Latar Belakang', '2. Gambaran Umum Perusahaan', '3. Lingkup Audit', '4. Pelaksanaan Audit & Tim Auditor', '5. Ringkasan Laporan dan Penilaian Audit', '6. Lampiran-Lampiran'].forEach(function (x) { para(x, { align: DocumentApp.HorizontalAlignment.LEFT, after: 2 }); });
  body.appendPageBreak();
  h('1. LATAR BELAKANG');
  para('Audit SMKP Minerba ini merupakan bagian dari penerapan Elemen SMKP Minerba sesuai Peraturan Menteri ESDM Nomor 26 Tahun 2018, Keputusan Menteri ESDM Nomor 1827.K/30/MEM/2018 Lampiran IV, dan Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019.');
  para('Audit SMKP Minerba ini bertujuan untuk mendapatkan gambaran tingkat penerapan SMKP Minerba di ' + C.NAMA_PERUSAHAAN + (C.PERIODE_TINJAUAN !== '-' ? ' sejak periode ' + C.PERIODE_TINJAUAN : '') + '.');
  h('2. GAMBARAN UMUM PERUSAHAAN');
  para(C.NAMA_PERUSAHAAN + (C.ALAMAT_HEAD_OFFICE ? ' dengan alamat ' + C.ALAMAT_HEAD_OFFICE : '') + (C.NO_IUJP ? ', nomor izin ' + C.NO_IUJP : '') + '.');
  if (C.JUMLAH_PEKERJA !== '-') para('Jumlah tenaga kerja ' + C.NAMA_PERUSAHAAN + (C.NAMA_SITE ? ' Job Site ' + C.NAMA_SITE : '') + ' sebanyak ' + C.JUMLAH_PEKERJA + ' karyawan.');
  h('3. LINGKUP AUDIT');
  para('Audit dilaksanakan dengan mengambil sampel berdasarkan judgement auditor dari setiap area kegiatan. Lingkup lokasi: ' + (C.LINGKUP || '-') + '.');
  h('4. PELAKSANAAN AUDIT & TIM AUDITOR');
  para('Audit Internal SMKP Minerba di ' + C.NAMA_PERUSAHAAN + ' dilakukan oleh Auditor Internal ' + C.NAMA_PERUSAHAAN + ' sejak ' + C.PERIODE_AUDIT + ', dengan ' + C.TIM_RINGKAS + '.');
  h('5. RINGKASAN LAPORAN & PENILAIAN AUDIT');
  para('Hasil Audit SMKP Minerba terhadap ' + C.NAMA_PERUSAHAAN + (C.NAMA_SITE ? ' site ' + C.NAMA_SITE : '') + ' adalah audit internal sejak ' + C.PERIODE_AUDIT + ' dengan memperoleh informasi sebagai berikut:');
  if (C.PRAKTIK.length) {
    para('Perusahaan telah menunjukkan implementasi terbaiknya dalam penerapan SMKP Minerba, diantaranya sebagai berikut:');
    C.PRAKTIK.forEach(function (x) { table([['Elemen', x.ELEMEN], ['Sub Elemen', x.SUB], ['Keterangan', x.URAIAN.join('\n')]], { head: false }); });
  }
  para('Hasil audit SMKP Minerba terhadap perusahaan seperti dijelaskan dalam lembar lampiran penilaian. Temuan tersebut adalah:');
  [['Kategori Kritikal', C.JML_KRITIKAL, C.KRITIKAL], ['Kategori Mayor', C.JML_MAYOR, C.MAYOR], ['Kategori Minor', C.JML_MINOR, C.MINOR]].forEach(function (k) {
    para(k[0], { bold: true, after: 2 }); para('Jumlah : ' + k[1], { after: 2 });
    if (k[2].length) { const rows = [['No', 'Nomor Ketidaksesuaian', 'Deskripsi Ketidaksesuaian', 'Kategori']]; k[2].forEach(function (x, i) { rows.push([String(i + 1), x.NOMOR, x.URAIAN, x.KATEGORI]); }); table(rows, { headColor: '#000000' }); }
  });
  para('Tingkat Pencapaian Penerapan SMKP Minerba', { bold: true });
  para('Selanjutnya berdasarkan Pedoman Penilaian Penerapan SMKP Minerba sebagaimana dimaksud dalam KEPMEN 1827.K/30/MEM/2018, maka tingkat pencapaian penerapan SMKP Minerba di ' + C.NAMA_PERUSAHAAN + ' tahun ' + C.TAHUN + ' adalah ' + C.SKOR_BULAT + '% (' + C.SKOR_TERBILANG + ' persen).');
  const rN = [['NO', 'ELEMEN', 'POINT MAX', 'POINT PEMATUHAN', '%']], fN = [];
  C.NILAI.forEach(function (x, i) { rN.push([x.NO, x.ELEMEN, x.MAX, x.PEMATUHAN, x.PERSEN]); fN.push([i + 1, 4, x.WARNA]); });
  rN.push(['', 'TOTAL', C.TOTAL_MAX, C.TOTAL_PEMATUHAN, C.TOTAL_PERSEN]);
  para('Tabel 4 : Ringkasan Nilai Pencapaian Penerapan SMKP Minerba', { bold: true, size: 10 }); table(rN, { fills: fN, headColor: '#14322B' });
  para(C.KOTA + ', ' + C.TGL_LAPORAN, { align: DocumentApp.HorizontalAlignment.RIGHT });
  para('Dibuat oleh : Tim Internal Audit ' + C.NAMA_PERUSAHAAN, { bold: true });
  const rT = [['No', 'Nama', 'B/N', 'Peranan', 'Tanda Tangan']]; C.TIM.forEach(function (x) { rT.push([x.NO, x.NAMA, x.REG, x.PERAN, '']); }); table(rT);
  if (C.DIKETAHUI_INT.length || C.DIKETAHUI_EKS.length) {
    para('Diketahui Oleh,', { bold: true });
    [C.DIKETAHUI_INT, C.DIKETAHUI_EKS].forEach(function (l) { if (l.length) { const r = [['Nama', 'Peranan', 'Tanda Tangan']]; l.forEach(function (x) { r.push([x.NAMA, x.PERAN, '']); }); table(r); } });
  }
  if (C.DISTRIBUSI.length) { para('Distribusi Laporan', { bold: true }); C.DISTRIBUSI.forEach(function (x, i) { para((i + 1) + '. ' + x, { after: 2 }); }); }
  body.appendPageBreak();
  h('LAMPIRAN I — FORMULIR KRITERIA AUDIT SMKP MINERBA');
  const rL = [['Kode', 'Kriteria', 'Nilai Maks', 'Nilai Audit']];
  C.LAMP.forEach(function (x) { if (x.T === 'E') rL.push([x.EL, x.NAMA + ' (' + x.BOBOT + ')', x.MAX, x.AUDIT + ' — ' + x.PERSEN]); else if (x.T === 'S') rL.push([x.SUB, x.NAMA, x.MAX, x.AUDIT]); else if (x.T === 'SS') rL.push([x.KODE, x.NAMA, x.MAX, x.AUDIT]); });
  rL.push(['', 'TOTAL', C.L_MAX, C.L_AUDIT + ' — ' + C.TOTAL_PERSEN]); table(rL);
  body.appendPageBreak();
  h('LAMPIRAN II — TINDAK LANJUT HASIL AUDIT (PROBLEM IDENTIFICATION & CORRECTIVE ACTION)');
  para('Nama Perusahaan: ' + C.NAMA_PERUSAHAAN + '   |   Tanggal Audit: ' + C.PERIODE_AUDIT, { size: 10 });
  const rP = [['No', 'Nomor', 'Deskripsi Ketidaksesuaian', 'Akar Permasalahan', 'Tindakan Koreksi', 'Penanggung Jawab', 'Batas Waktu']];
  C.PICA.forEach(function (x, i) { rP.push([String(i + 1), x.NOMOR, x.URAIAN, x.AKAR, x.TINDAKAN, x.PIC, x.TARGET]); }); if (rP.length > 1) table(rP); else para('Belum ada tindak lanjut.');
  [['LAMPIRAN III — DAFTAR HADIR PESERTA PERTEMUAN PEMBUKAAN AUDIT', C.HADIR_PEMBUKAAN], ['LAMPIRAN IV — DAFTAR HADIR PESERTA PERTEMUAN PENUTUPAN AUDIT', C.HADIR_PENUTUPAN]].forEach(function (g) {
    h(g[0]); const r = [['No', 'Nama', 'Jabatan', 'Perusahaan', 'Tanda Tangan']]; g[1].forEach(function (x) { r.push([x.NO, x.NAMA, x.JABATAN, x.PERUSAHAAN, '']); }); if (r.length > 1) table(r); else para('Belum ada data kehadiran.');
  });
  h('LAMPIRAN V — REKOMENDASI DAN PELUANG UNTUK PERBAIKAN PENERAPAN SMKP (OFI)');
  if (C.OFI.length) C.OFI.forEach(function (x) { table([['Elemen', x.ELEMEN], ['Sub Elemen', x.SUB], ['Rekomendasi dan Peluang untuk Perbaikan', x.URAIAN], ['Auditor / Tanggal', x.AUDITOR + ' / ' + x.TANGGAL]], { head: false }); }); else para('Tidak terdapat rekomendasi / peluang perbaikan (OFI) pada audit ini.');
  h('LAMPIRAN VI — RESPON PERUSAHAAN TERHADAP PELAKSANAAN AUDIT');
  if (C.RESPON.length) C.RESPON.forEach(function (x, i) { para((i + 1) + '. ' + x); }); else para('Belum ada respon perusahaan.');
}

/* ===================== PEMANASAN (hindari cold start) ===================== */
function pemanasan() { TABLE_ORDER.forEach(function (n) { if (SCHEMA[n].ttl) readTable_(n); }); dataVer_(); }
/** Jalankan sekali dari editor: pemicu 5 menit agar cache + instance tetap hangat. */
function pasangPemanas() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'pemanasan') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('pemanasan').timeBased().everyMinutes(5).create(); Logger.log('Pemicu pemanasan 5 menit aktif.');
}


/* ====================== IMPOR / MIGRASI DATA (aman diulang) =============== */
// Prinsip: sumber hanya DIBACA · baca by nama header · idempoten (upsert) ·
// dry-run dulu · batch 1× baca/1× tulis · keputusan di app ini tidak ditimpa.

function openSource_(idOrUrl) {
  const m = String(idOrUrl || '').match(/\/d\/([A-Za-z0-9_-]{20,})/); const id = m ? m[1] : String(idOrUrl || '').trim();
  if (!id) throw new Error('Isi URL/ID spreadsheet sumber.');
  if (id === ss_().getId()) throw new Error('Itu spreadsheet database app ini. Tempel spreadsheet SUMBER.');
  try { return SpreadsheetApp.openById(id); } catch (e) { throw new Error('Spreadsheet sumber tidak bisa dibuka. Pastikan ID benar & dapat diakses akun Anda.'); }
}
function readSource_(ss, name) {
  const sh = ss.getSheetByName(name); if (!sh) return null;
  const v = sh.getDataRange().getValues(); if (v.length <= 1) return [];
  const h = v[0].map(String);
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) { const o = {}; h.forEach(function (k, i) { if (k) o[k] = cellOut_(r[i]); }); return o; });
}
/** Daftar sheet yang boleh diimpor dan field yang boleh diperbarui (selebihnya hanya ditambah). */
const IMPORT_PLAN = {
  Users:        { updatable: [], pre: function (r) { r.Email = lc_(r.Email); if (r.Role === R.ADMIN) return null; r.MustChange = 1; return r; } },
  Audit:        { updatable: ['Nama','LingkupLokasi','JumlahLokasi','TglMulai','TglSelesai'], onlyIf: function (cur) { return cur.Status !== 'Disetujui'; } },
  Penugasan:    { updatable: [] },
  Penilaian:    { updatable: ['Nilai','Catatan','Selesai','NA','AlasanNA'], onlyIfAudit: true },
  Temuan:       { updatable: ['Uraian','Persyaratan','Lokasi','Departemen','Why1','Why2','Why3','Why4','Why5','AkarMasalah'], onlyIfDraft: true },
  Tindak_Lanjut:{ updatable: ['Koreksi','Korektif','PIC','PICEmail','Target'], onlyIfOpen: true },
  Praktik_Baik: { updatable: [] }, Pertemuan: { updatable: [] }, Kehadiran: { updatable: [] }, Respon_Audit: { updatable: [] }
};

/* ===== CADANGAN / PEMULIHAN SATU AUDIT (ekspor & impor berkas JSON) ===== */
const CADANGAN_TABEL = ['Penugasan', 'Penilaian', 'Bukti', 'Temuan', 'Tindak_Lanjut', 'Praktik_Baik', 'Pertemuan', 'Kehadiran', 'Respon_Audit'];
const CADANGAN_FORMAT = 'E-IASMKP-AUDIT';
/** Ekspor: satu audit lengkap (data audit, penugasan, nilai+catatan, bukti [metadata], temuan, PICA, praktik baik, pertemuan, kehadiran, respon). Berkas Drive tidak ikut disalin. */
function act_exportAudit_(u, p) {
  need_(u, [R.ADMIN]);
  const id = String(p.auditId || ''), a = readTable_('Audit', true).filter(function (x) { return x.ID === id; })[0];
  if (!a) throw new Error('Audit tidak ditemukan.');
  const tabel = {}, ringkas = {};
  CADANGAN_TABEL.forEach(function (n) { tabel[n] = readTable_(n, true).filter(function (r) { return r.AuditID === id; }); ringkas[n] = tabel[n].length; });
  log_(u, 'EKSPOR_AUDIT', id, JSON.stringify(ringkas));
  return ok_({ format: CADANGAN_FORMAT, versi: 1, appVer: APP_VER, diekspor: nowIso_(), oleh: u.email, audit: a, tabel: tabel, ringkas: ringkas });
}
/** Impor/pulihkan satu audit dari berkas ekspor. Hanya baris milik audit di berkas yang ditulis. dryRun = hanya menghitung. */
function act_importAudit_(u, p, dryRun) {
  need_(u, [R.ADMIN]);
  const d = p && p.data;
  if (!d || d.format !== CADANGAN_FORMAT) throw new Error('Berkas bukan cadangan audit E-IASMKP (format tidak dikenal).');
  if (Number(d.versi) > 1) throw new Error('Berkas dibuat oleh versi aplikasi yang lebih baru. Perbarui aplikasi dahulu.');
  if (!d.audit || !String(d.audit.ID || '')) throw new Error('Berkas tidak memuat data audit.');
  const id = String(d.audit.ID), timpa = p.timpa !== false, report = {}, warnings = [];
  const siap = function (name, rec) {
    const sc = SCHEMA[name], o = {}; sc.h.forEach(function (h) { if (rec[h] !== undefined) o[h] = rec[h]; });
    return o;
  };
  const lock = dryRun ? null : LockService.getScriptLock(); if (lock) lock.waitLock(30000);
  try {
    const plan = [];
    const existA = readTable_('Audit', true).filter(function (x) { return x.ID === id; })[0];
    if (existA && existA.DihapusPada && !d.audit.DihapusPada) warnings.push('Audit ini sedang berstatus dihapus di aplikasi; impor akan memulihkannya.');
    if (existA && existA.Status === 'Disetujui' && timpa) warnings.push('Audit di aplikasi berstatus Disetujui; isinya akan ditimpa oleh berkas cadangan.');
    plan.push({ name: 'Audit', rows: [siap('Audit', Object.assign({}, d.audit, { DihapusPada: '', DihapusOleh: '' }))] });
    CADANGAN_TABEL.forEach(function (n) {
      const src = (d.tabel && Array.isArray(d.tabel[n])) ? d.tabel[n] : [], rows = [], salah = { id: 0, audit: 0 };
      src.forEach(function (r) {
        if (!r || !String(r.ID || '')) { salah.id++; return; }
        if (String(r.AuditID) !== id) { salah.audit++; return; }
        rows.push(siap(n, r));
      });
      if (salah.id) warnings.push(n + ': ' + salah.id + ' baris tanpa ID dilewati.');
      if (salah.audit) warnings.push(n + ': ' + salah.audit + ' baris milik audit lain dilewati.');
      plan.push({ name: n, rows: rows, srcN: src.length });
    });
    plan.forEach(function (pl) {
      const sc = SCHEMA[pl.name], ada = {}; readTable_(pl.name, true).forEach(function (r) { ada[String(r[sc.key])] = 1; });
      const baru = pl.rows.filter(function (r) { return !ada[String(r[sc.key])]; }), lama = pl.rows.filter(function (r) { return ada[String(r[sc.key])]; });
      const tulis = timpa ? pl.rows : baru;
      report[pl.name] = { source: pl.rows.length, inserted: baru.length, updated: timpa ? lama.length : 0, skipped: timpa ? 0 : lama.length };
      if (!dryRun && tulis.length) upsertRows_(pl.name, tulis, true);
    });
    if (!dryRun) { bumpVer_(); log_(u, 'IMPOR_AUDIT', id, JSON.stringify(report)); }
    return ok_({ dryRun: !!dryRun, audit: { ID: id, Nama: d.audit.Nama }, report: report, warnings: warnings, dari: { appVer: d.appVer || '', diekspor: d.diekspor || '' } });
  } finally { if (lock) lock.releaseLock(); }
}

function act_import_(u, p, dryRun) {
  need_(u, [R.ADMIN]);
  const src = openSource_(p.source), want = (p.sheets && p.sheets.length ? p.sheets : Object.keys(IMPORT_PLAN)).filter(function (s) { return IMPORT_PLAN[s]; });
  const lock = dryRun ? null : LockService.getScriptLock(); if (lock) lock.waitLock(30000);
  try {
    const report = {}, warnings = [];
    const auditStatus = {}; readTable_('Audit', true).forEach(function (a) { auditStatus[a.ID] = a.Status; });
    want.forEach(function (name) {
      const rows = readSource_(src, name); if (rows === null) { report[name] = { source: 0, inserted: 0, updated: 0, skipped: 0, note: 'sheet tidak ada di sumber' }; return; }
      const sc = SCHEMA[name], plan = IMPORT_PLAN[name], cur = readTable_(name, true), idx = {};
      cur.forEach(function (c) { idx[String(c[sc.key]).toLowerCase()] = c; });
      const res = { source: rows.length, inserted: 0, updated: 0, skipped: 0 }, seen = {}, outRows = [];
      rows.forEach(function (r0) {
        const r = {}; sc.h.forEach(function (h) { if (r0[h] !== undefined) r[h] = r0[h]; });
        if (sc.num.length) sc.num.forEach(function (h) { if (r[h] !== undefined) { const n = toNum_(r[h]); r[h] = n === null ? '' : n; } });
        if (plan.pre) { const q = plan.pre(r); if (!q) { res.skipped++; warnings.push(name + ': baris Admin dilewati (' + (r.Email || '?') + ')'); return; } }
        const k = String(r[sc.key] || '').toLowerCase(); if (!k || seen[k]) { res.skipped++; return; } seen[k] = 1;
        const ex = idx[k];
        if (!ex) { res.inserted++; outRows.push(r); return; }
        // Perbarui hanya bila diizinkan dan app ini belum "memutuskan" sesuatu
        let allow = p.overwrite !== false && (plan.updatable || []).length > 0;
        if (plan.onlyIf && !plan.onlyIf(ex)) allow = false;
        if (plan.onlyIfAudit && (auditStatus[ex.AuditID] || '') !== 'Berjalan' && (auditStatus[ex.AuditID] || '') !== 'Draft') allow = false;
        if (plan.onlyIfDraft && ex.Status !== 'Draft') allow = false;
        if (plan.onlyIfOpen && ex.Status !== 'Open') allow = false;
        if (!allow) { res.skipped++; return; }
        let changed = false; const up = {}; up[sc.key] = ex[sc.key];
        plan.updatable.forEach(function (f) { if (r[f] !== undefined && r[f] !== '' && String(r[f]) !== String(ex[f])) { up[f] = r[f]; changed = true; } });
        if (changed) { res.updated++; outRows.push(up); } else res.skipped++;
      });
      if (!dryRun && outRows.length) { upsertRows_(name, outRows); }
      report[name] = res;
    });
    if (report.Users && report.Users.inserted && !dryRun) warnings.push('Pengguna hasil impor belum punya kata sandi: gunakan tombol Reset Sandi di Manajemen Pengguna.');
    if (!dryRun) { log_(u, 'IMPOR_DATA', src.getName(), JSON.stringify(report)); }
    return ok_({ source: { name: src.getName(), id: src.getId() }, dryRun: dryRun, report: report, warnings: warnings }, dryRun ? 'Pindai selesai (tidak ada data ditulis).' : 'Impor selesai.');
  } finally { if (lock) lock.releaseLock(); }
}

/* ===== DATA MASTER (diekstrak dari Formulir Penilaian SMKP CONTOH MINERAL 2025 / Kepdirjen 185.K/37.04/DJB/2019) ===== */
const SEED_ELEMEN = [["I", "Kebijakan", 0.1], ["II", "Perencanaan", 0.15], ["III", "Organisasi dan Personel", 0.17], ["IV", "Implementasi", 0.35], ["V", "Pemantauan, Evaluasi dan Tindak Lanjut", 0.15], ["VI", "Dokumentasi", 0.03], ["VII", "Tinjauan Manajemen dan Peningkatan Kinerja", 0.05]];
// [Kode, Elemen, Level, Induk, Nama, NilaiMaks, NA, Unit]
const SEED_KRITERIA = [
["I.1", "I", "sub", "", "Penyusunan Kebijakan", 4, 0, 1],
["I.2", "I", "sub", "", "Isi Kebijakan", 4, 0, 1],
["I.3", "I", "sub", "", "Penetapan Kebijakan", 3, 0, 1],
["I.4", "I", "sub", "", "Komunikasi Kebijakan", 4, 0, 1],
["I.5", "I", "sub", "", "Tinjauan Kebijakan", 4, 0, 1],
["II.1", "II", "sub", "", "Penelaahan Awal", 4, 0, 1],
["II.2", "II", "sub", "", "Manajemen Risiko", 15, 0, 0],
["II.2.1", "II", "subsub", "II.2", "Komunikasi dan konsultasi risiko", 4, 0, 1],
["II.2.2", "II", "subsub", "II.2", "Penetapan konteks risiko", 3, 0, 1],
["II.2.3", "II", "subsub", "II.2", "Identifikasi bahaya", 2, 0, 1],
["II.2.4", "II", "subsub", "II.2", "Penilaian dan pengendalian risiko", 3, 0, 1],
["II.2.5", "II", "subsub", "II.2", "Pemantauan dan peninjauan", 3, 0, 1],
["II.3", "II", "sub", "", "Identifikasi dan Kepatuhan Terhadap Ketentuan Peraturan Perundang-undangan dan Persyaratan Lainnya yang Terkait", 3, 0, 1],
["II.4", "II", "sub", "", "Penetapan Tujuan, Sasaran, dan Program", 4, 0, 1],
["II.5", "II", "sub", "", "Rencana Kerja dan Anggaran Keselamatan Pertambangan", 3, 0, 1],
["III.1", "III", "sub", "", "Penyusunan dan Penetapan Struktur Organisasi, Tugas, Tanggung Jawab, dan Wewenang", 4, 0, 1],
["III.2", "III", "sub", "", "Penunjukan KTT, Kepala Tambang Bawah Tanah, dan/atau Kepala Kapal Keruk untuk Perusahaan Pertambangan", 0, 1, 0],
["III.2.1", "III", "subsub", "III.2", "Penunjukan KTT", 0, 1, 1],
["III.2.2", "III", "subsub", "III.2", "Penunjukan Kepala Tambang Bawah Tanah", 0, 1, 1],
["III.2.3", "III", "subsub", "III.2", "Penunjukan Kepala Kapal Keruk", 0, 1, 1],
["III.3", "III", "sub", "", "Penunjukan PJO Untuk Perusahaan Jasa Pertambangan", 2, 0, 1],
["III.4", "III", "sub", "", "Pembentukan dan Penetapan Bagian K3 Pertambangan dan KO Pertambangan", 4, 0, 1],
["III.5", "III", "sub", "", "Penunjukan Pengawas Operasional dan Pengawas Teknik", 4, 0, 1],
["III.6", "III", "sub", "", "Penunjukan Tenaga Teknik Khusus Pertambangan", 4, 0, 1],
["III.7", "III", "sub", "", "Pembentukan dan Penetapan Komite Keselamatan Pertambangan", 4, 0, 1],
["III.8", "III", "sub", "", "Penunjukan Tim Tanggap Darurat", 0, 1, 1],
["III.9", "III", "sub", "", "Seleksi dan Penempatan Personel", 4, 0, 1],
["III.10", "III", "sub", "", "Penyelenggaraan dan Pelaksanaan Pendidikan dan Pelatihan Serta Kompetensi Kerja", 8, 0, 0],
["III.10.1", "III", "subsub", "III.10", "Pendidikan dan pelatihan pekerja tambang", 4, 0, 1],
["III.10.2", "III", "subsub", "III.10", "Kompetensi Kerja", 4, 0, 1],
["III.11", "III", "sub", "", "Penyusunan, Penetapan, dan Penerapan Komunikasi Keselamatan Pertambangan", 4, 0, 1],
["III.12", "III", "sub", "", "Pengelolaan Administrasi Keselamatan Pertambangan", 9, 0, 0],
["III.12.1", "III", "subsub", "III.12", "Buku tambang", 0, 1, 1],
["III.12.2", "III", "subsub", "III.12", "Buku daftar kecelakaan tambang", 0, 1, 1],
["III.12.3", "III", "subsub", "III.12", "Pelaporan pengelolaan Keselamatan Pertambangan", 3, 0, 1],
["III.12.4", "III", "subsub", "III.12", "Dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja dan penyakit akibat kerja", 3, 0, 1],
["III.12.5", "III", "subsub", "III.12", "Dokumen dan Laporan Pemenuhan Kompetensi dan Persyaratan Lainnya", 3, 0, 1],
["III.13", "III", "sub", "", "Penyusunan, Penerapan, dan Pendokumentasian Prosedur Partisipasi, Konsultasi, Motivasi, dan Kesadaran Penerapan SMKP Minerba", 4, 0, 1],
["IV.1", "IV", "sub", "", "Pelaksanaan Pengelolaan Operasional", 11, 0, 0],
["IV.1.1", "IV", "subsub", "IV.1", "Penyusunan, Penetapan, Penerapan, Pendokumentasian, dan Evaluasi Prosedur Operasi / Kerja", 4, 0, 1],
["IV.1.2", "IV", "subsub", "IV.1", "Penyusunan, Penetapan, Penerapan, Pendokumentasian, dan Evaluasi Izin kerja khusus", 3, 0, 1],
["IV.1.3", "IV", "subsub", "IV.1", "Penyusunan, Penetapan, Penerapan, Pendokumentasian, dan Evaluasi Prosedur Operasi / Kerja Alat pelindung diri dan alat keselamatan", 4, 0, 1],
["IV.2", "IV", "sub", "", "Pelaksanaan Pengelolaan Lingkungan Kerja", 40, 0, 0],
["IV.2.1", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Bahaya Debu", 4, 0, 1],
["IV.2.2", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Bahaya Kebisingan", 4, 0, 1],
["IV.2.3", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Bahaya Getaran", 4, 0, 1],
["IV.2.4", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Bahaya Pencahayaan", 4, 0, 1],
["IV.2.5", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Kuantitas dan Kualitas Udara Kerja", 4, 0, 1],
["IV.2.6", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Iklim Kerja", 4, 0, 1],
["IV.2.7", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Bahaya Radiasi", 4, 0, 1],
["IV.2.8", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Faktor Kimia", 4, 0, 1],
["IV.2.9", "IV", "subsub", "IV.2", "Pelaksanaan pengelolaan Faktor Biologi", 4, 0, 1],
["IV.2.10", "IV", "subsub", "IV.2", "Pelaksanaan Kebersihan Lingkungan Kerja", 4, 0, 1],
["IV.3", "IV", "sub", "", "Pelaksanaan Pengelolaan Kesehatan Kerja", 24, 0, 0],
["IV.3.1", "IV", "subsub", "IV.3", "Pemeriksaan Kesehatan", 4, 0, 1],
["IV.3.2", "IV", "subsub", "IV.3", "Pelayanan Kesehatan Kerja", 2, 0, 1],
["IV.3.3", "IV", "subsub", "IV.3", "Pertolongan Pertama pada Kecelakaan", 2, 0, 1],
["IV.3.4", "IV", "subsub", "IV.3", "Pengelolaan Kelelahan Kerja (Fatigue)", 3, 0, 1],
["IV.3.5", "IV", "subsub", "IV.3", "Pengelolaan Pekerja pada Tempat yang Memiliki Risiko Kesehatan Tinggi", 2, 0, 1],
["IV.3.6", "IV", "subsub", "IV.3", "Pengelolaan Rekaman Data Kesehatan Kerja", 4, 0, 1],
["IV.3.7", "IV", "subsub", "IV.3", "Pengelolaan Higiene dan Sanitasi", 2, 0, 1],
["IV.3.8", "IV", "subsub", "IV.3", "Pengelolaan Ergonomi", 3, 0, 1],
["IV.3.9", "IV", "subsub", "IV.3", "Pengelolaan Makanan, Minuman dan Gizi Pekerja", 2, 0, 1],
["IV.3.10", "IV", "subsub", "IV.3", "Diagnosis dan Pemeriksaan Penyakit Akibat Kerja", 0, 1, 1],
["IV.4", "IV", "sub", "", "Pelaksanaan Pengelolaan KO Pertambangan", 20, 0, 0],
["IV.4.1", "IV", "subsub", "IV.4", "Sistem dan pelaksanaan pemeliharaan / perawatan sarana, prasarana, instalasi, dan peralatan pertambangan", 4, 0, 1],
["IV.4.2", "IV", "subsub", "IV.4", "Pengamanan instalasi", 4, 0, 1],
["IV.4.3", "IV", "subsub", "IV.4", "Kelayakan sarana, prasarana, instalasi, dan peralatan pertambangan", 4, 0, 1],
["IV.4.4", "IV", "subsub", "IV.4", "Kompetensi tenaga teknik", 4, 0, 1],
["IV.4.5", "IV", "subsub", "IV.4", "Evaluasi Laporan Hasil Kajian Teknis Pertambangan", 4, 0, 1],
["IV.5", "IV", "sub", "", "Pelaksanaan Pengelolaan Bahan Peledak dan Peledakan", 0, 1, 0],
["IV.5.1", "IV", "subsub", "IV.5", "Gudang bahan peledak", 0, 1, 1],
["IV.5.2", "IV", "subsub", "IV.5", "Penyimpanan bahan peledak", 0, 1, 1],
["IV.5.3", "IV", "subsub", "IV.5", "Pengangkutan bahan peledak", 0, 1, 1],
["IV.5.4", "IV", "subsub", "IV.5", "Pekerjaan peledakan", 0, 1, 1],
["IV.6", "IV", "sub", "", "Penetapan Sistem Perancangan dan Rekayasa", 6, 0, 0],
["IV.6.1", "IV", "subsub", "IV.6", "Perancangan dan rekayasa", 3, 0, 1],
["IV.6.2", "IV", "subsub", "IV.6", "Perubahan", 3, 0, 1],
["IV.7", "IV", "sub", "", "Penetapan Sistem Pembelian", 4, 0, 1],
["IV.8", "IV", "sub", "", "Pemantauan dan Pengelolaan Perusahaan Jasa Pertambangan", 6, 0, 0],
["IV.8.1", "IV", "subsub", "IV.8", "Persyaratan, seleksi dan penetapan perusahaan jasa pertambangan", 2, 0, 1],
["IV.8.2", "IV", "subsub", "IV.8", "Tanggung jawab, pemantauan dan pelaporan perusahaan jasa pertambangan", 2, 0, 1],
["IV.8.3", "IV", "subsub", "IV.8", "Evaluasi perusahaan jasa pertambangan", 2, 0, 1],
["IV.9", "IV", "sub", "", "Pengelolaan Keadaan Darurat", 3, 0, 1],
["IV.10", "IV", "sub", "", "Penyediaan dan Penyiapan P3K", 3, 0, 1],
["IV.11", "IV", "sub", "", "Pelaksanaan keselamatan di luar pekerjaan (off the job safety)", 3, 0, 1],
["V.1", "V", "sub", "", "Pemantauan dan pengukuran kinerja", 16, 0, 0],
["V.1.1", "V", "subsub", "V.1", "Pemantauan dan Pengukuran Pencapaian Tujuan, Sasaran, dan program Keselamatan Pertambangan", 4, 0, 1],
["V.1.2", "V", "subsub", "V.1", "Pemantauan dan Pengukuran Kinerja Pengelolaan lingkungan kerja", 4, 0, 1],
["V.1.3", "V", "subsub", "V.1", "Pemantauan dan Pengukuran Kinerja Pengelolaan kesehatan kerja", 4, 0, 1],
["V.1.4", "V", "subsub", "V.1", "Pemantauan dan Pengukuran Kinerja Pengelolaan Keselamatan Operasi pertambangan", 4, 0, 1],
["V.1.5", "V", "subsub", "V.1", "Pemantauan dan Pengukuran Kinerja Pengelolaan Bahan Peledak dan Peledakan", 0, 1, 1],
["V.2", "V", "sub", "", "Inspeksi Pelaksanaan Keselamatan Pertambangan", 4, 0, 1],
["V.3", "V", "sub", "", "Evaluasi kepatuhan Terhadap Ketentuan Peraturan Perundang-Undangan dan Persyaratan Lainnya Yang Terkait", 4, 0, 1],
["V.4", "V", "sub", "", "Penyelidikan Kecelakaan, Kejadian Berbahaya, dan Penyakit Akibat Kerja", 4, 0, 1],
["V.5", "V", "sub", "", "Evaluasi Pengelolaan Administrasi Keselamatan Pertambangan", 12, 0, 0],
["V.5.1", "V", "subsub", "V.5", "Buku tambang", 0, 1, 1],
["V.5.2", "V", "subsub", "V.5", "Buku daftar kecelakaan tambang", 0, 1, 1],
["V.5.3", "V", "subsub", "V.5", "Pelaporan pengelolaan keselamatan pertambangan", 4, 0, 1],
["V.5.4", "V", "subsub", "V.5", "Dokumentasi Kejadian Berbahaya, kejadian akibat penyakit tenaga kerja dan penyakit akibat kerja", 4, 0, 1],
["V.5.5", "V", "subsub", "V.5", "Dokumentasi dan Laporan pemenuhan Kompetensi serta Persyaratan Lainnya", 4, 0, 1],
["V.6", "V", "sub", "", "Audit Internal Penerapan SMKP Minerba atau SMKP Khusus untuk pengolahan dan/ atau pemurnian", 4, 0, 1],
["V.7", "V", "sub", "", "Rencana Perbaikan dan Tindak Lanjut", 4, 0, 1],
["VI.1", "VI", "sub", "", "Penyusunan Penetapan dan Pendokumentasian Manual SMKP Minerba atau SMKP Khusus pada Pengolahan dan/atau Pemurnian", 4, 0, 1],
["VI.2", "VI", "sub", "", "Penyusunan Penetapan, Penerapan dan Pendokumentasian Prosedur pengendalian Dokumen Keselamatan Pertambangan", 3, 0, 1],
["VI.3", "VI", "sub", "", "Penyusunan Penetapan, Penerapan dan Pendokumentasian Prosedur pengendalian Rekaman Keselamatan Pertambangan", 3, 0, 1],
["VI.4", "VI", "sub", "", "Penetapan Jenis Dokumen dan Rekaman", 2, 0, 1],
["VII.1", "VII", "sub", "", "Pelaksanaan Tinjauan Manajemen Penerapan SMKP Minerba atau SMKP Khusus pada pengolahan dan/atau Pemurnian oleh Manajemen Tertinggi Perusahaan", 4, 0, 1],
["VII.2", "VII", "sub", "", "Pendokumentasian Catatan Hasil Tinjauan Manajemen", 2, 0, 1],
["VII.3", "VII", "sub", "", "Keluaran dari Tinjauan Manajemen Keselamatan Pertambangan", 2, 0, 1],
["VII.4", "VII", "sub", "", "Pencatatan, Pendokumentasian, dan Pelaporan Hasil Tinjauan Manajemen", 2, 0, 1],
["VII.5", "VII", "sub", "", "Pelaksanaan Peningkatan Kinerja", 1, 0, 1],
["VII.6", "VII", "sub", "", "Penggunaan Tinjauan Hasil dari Tindak Lanjut Rencana Perbaikan dalam Penentuan Kebijakan", 2, 0, 1]
];
// Nilai audit 2025 (data historis) {kode: nilai}
const SEED_SKOR_2025 = {"I.1": 4, "I.2": 4, "I.3": 3, "I.4": 4, "I.5": 0, "II.1": 4, "II.2.1": 4, "II.2.2": 2, "II.2.3": 1, "II.2.4": 1, "II.2.5": 2, "II.3": 2, "II.4": 4, "II.5": 2, "III.1": 3, "III.3": 2, "III.4": 4, "III.5": 1, "III.6": 1, "III.7": 4, "III.9": 2, "III.10.1": 3, "III.10.2": 2, "III.11": 3, "III.12.3": 3, "III.12.4": 3, "III.12.5": 1, "III.13": 2, "IV.1.1": 2, "IV.1.2": 2, "IV.1.3": 1, "IV.2.1": 1, "IV.2.2": 1, "IV.2.3": 1, "IV.2.4": 1, "IV.2.5": 1, "IV.2.6": 1, "IV.2.7": 1, "IV.2.8": 1, "IV.2.9": 1, "IV.2.10": 3, "IV.3.1": 4, "IV.3.2": 2, "IV.3.3": 1, "IV.3.4": 2, "IV.3.5": 1, "IV.3.6": 4, "IV.3.7": 1, "IV.3.8": 1, "IV.3.9": 1, "IV.4.1": 2, "IV.4.2": 2, "IV.4.3": 1, "IV.4.4": 1, "IV.4.5": 4, "IV.6.1": 0, "IV.6.2": 0, "IV.7": 4, "IV.8.1": 2, "IV.8.2": 2, "IV.8.3": 1, "IV.9": 2, "IV.10": 2, "IV.11": 2, "V.1.1": 3, "V.1.2": 1, "V.1.3": 2, "V.1.4": 1, "V.2": 3, "V.3": 2, "V.4": 3, "V.5.3": 4, "V.5.4": 4, "V.5.5": 3, "V.6": 3, "V.7": 3, "VI.1": 1, "VI.2": 1, "VI.3": 0, "VI.4": 0, "VII.1": 2, "VII.2": 1, "VII.3": 1, "VII.4": 1, "VII.5": 1, "VII.6": 1};

;return {setupAppEnvironment,doPost,doGet,upsertRows_,readTable_,setCred_,R};};
