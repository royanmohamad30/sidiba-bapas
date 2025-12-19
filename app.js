const express = require('express');
const mysql = require('mysql2');
const session = require('express-session');
const path = require('path');
const multer = require('multer');
const csv = require('fast-csv');
const fs = require('fs');
const axios = require('axios'); // Library untuk Request HTTP (Kirim WA)

// --- LIBRARY EKSTRAKSI TEKS ---
const Tesseract = require('tesseract.js'); 
const mammoth = require('mammoth');        
const xlsx = require('xlsx');              
let pdfParse = require('pdf-parse');       

const app = express();
const upload = multer({ dest: 'uploads/' });

// KONFIGURASI WHATSAPP (GANTI DENGAN TOKEN ANDA)
// Daftar gratis di https://fonnte.com untuk dapat token
const WA_API_URL = 'https://api.fonnte.com/send';
const WA_TOKEN = 'TOKEN_FONNTE_ANDA_DISINI'; 

// 1. KONEKSI DATABASE
const db = mysql.createConnection({
    host: 'localhost',
    user: 'root',
    password: '', 
    database: 'db_disposisi'
});

db.connect((err) => {
    if (err) console.error('Gagal Konek Database! Pastikan XAMPP/MySQL aktif.');
    else console.log('Database MySQL SIDIBA Terhubung Secara Utuh!');
});

// 2. MIDDLEWARE
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.urlencoded({ extended: true }));
app.use(session({
    secret: 'sidiba-jakarta-timur-utara-final-secret-key',
    resave: false,
    saveUninitialized: true
}));

// FUNGSI BANTUAN: KIRIM WA
async function kirimNotifikasiWA(nomor, pesan) {
    if (!nomor || nomor.length < 10) return; // Validasi nomor sederhana
    try {
        await axios.post(WA_API_URL, {
            target: nomor,
            message: pesan,
        }, {
            headers: { 'Authorization': WA_TOKEN }
        });
        console.log(`WA Terkirim ke ${nomor}`);
    } catch (error) {
        console.error('Gagal kirim WA:', error.message);
    }
}

// 3. FITUR OCR & SCAN FILE
app.post('/ocr/scan', upload.single('file_scan'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: 'Tidak ada file diupload.' });

    const filePath = req.file.path;
    const originalName = req.file.originalname;
    const ext = path.extname(originalName).toLowerCase();
    let extractedText = "";
    
    let autoMeta = {
        sumber_surat: null,
        tanggal_terima: null
    };

    const srikandiRegex = /^(\d{4})(\d{2})(\d{2})\d{6}/;
    const match = originalName.match(srikandiRegex);

    if (match) {
        autoMeta.sumber_surat = "Srikandi";
        autoMeta.tanggal_terima = `${match[1]}-${match[2]}-${match[3]}`;
    }

    try {
        if (ext === '.pdf') {
            const dataBuffer = fs.readFileSync(filePath);
            let pdfFunc = pdfParse;
            if (typeof pdfParse !== 'function' && pdfParse.default) pdfFunc = pdfParse.default;
            const data = await pdfFunc(dataBuffer);
            extractedText = data.text;
        } 
        else if (['.jpg', '.jpeg', '.png', '.bmp'].includes(ext)) {
            const result = await Tesseract.recognize(filePath, 'ind');
            extractedText = result.data.text;
        } 
        else if (ext === '.docx') {
            const result = await mammoth.extractRawText({ path: filePath });
            extractedText = result.value;
        } 
        else if (['.xlsx', '.xls'].includes(ext)) {
            const workbook = xlsx.readFile(filePath);
            workbook.SheetNames.forEach(name => {
                const sheet = workbook.Sheets[name];
                extractedText += xlsx.utils.sheet_to_txt(sheet) + "\n";
            });
        } 
        else {
            if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
            return res.status(400).json({ error: 'Format file tidak didukung.' });
        }

        if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
        if (!extractedText.trim()) return res.status(422).json({ error: 'Teks kosong/tidak terbaca.' });

        res.json({ text: extractedText.trim(), meta: autoMeta });

    } catch (err) {
        if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
        res.status(500).json({ error: err.message });
    }
});

// 4. AUTHENTICATION
app.get('/', (req, res) => res.redirect('/login'));
app.get('/login', (req, res) => res.render('login', { msg: null }));
app.post('/login', (req, res) => {
    const { username, password } = req.body;
    db.query('SELECT * FROM users WHERE username = ? AND password = ?', [username, password], (err, results) => {
        if (results && results.length > 0) {
            req.session.user = results[0];
            res.redirect('/surat');
        } else {
            res.render('login', { msg: 'Username atau Password salah!' });
        }
    });
});
app.get('/logout', (req, res) => { req.session.destroy(); res.redirect('/login'); });

// 5. DASHBOARD UTAMA
app.get('/surat', (req, res) => {
    if (!req.session.user) return res.redirect('/login');
    
    const search = req.query;
    const msg = req.session.msg; 
    req.session.msg = null;

    db.query('SELECT * FROM parameter_instansi ORDER BY nama_instansi ASC', (err, instansi) => {
        db.query('SELECT * FROM parameter_kode_surat ORDER BY kode ASC', (err, kodeList) => {
            db.query('SELECT * FROM parameter_konseptor ORDER BY nama_konseptor ASC', (err, konseptorList) => {
                
                const dataInstansi = instansi || [];
                const dataKode = kodeList || [];
                const dataKonseptor = konseptorList || [];

                if (req.session.user.role === 'admin') {
                    db.query('SELECT * FROM users ORDER BY id DESC', (err, users) => {
                        res.render('index', { 
                            user: req.session.user, 
                            usersList: users || [], 
                            instansiList: dataInstansi, kodeList: dataKode, konseptorList: dataKonseptor,
                            suratMasuk: [], suratKeluar: [], stats: { totalMasuk: 0, totalKeluar: 0 }, 
                            query: search, msg: msg 
                        });
                    });
                } else {
                    let sqlMasuk = `SELECT s.*, u.nama as nama_operator FROM surat_masuk s LEFT JOIN users u ON s.operator_id = u.id WHERE 1=1`;
                    let paramsMasuk = [];
                    if (search.perihal) { sqlMasuk += " AND (s.perihal LIKE ? OR s.ringkasan_perihal LIKE ?)"; paramsMasuk.push(`%${search.perihal}%`, `%${search.perihal}%`); }
                    if (search.asal) { sqlMasuk += " AND s.asal_upt LIKE ?"; paramsMasuk.push(`%${search.asal}%`); }
                    if (search.nomor_surat) { sqlMasuk += " AND s.nomor_surat LIKE ?"; paramsMasuk.push(`%${search.nomor_surat}%`); }
                    if (search.tgl_terima) { sqlMasuk += " AND s.tanggal_terima = ?"; paramsMasuk.push(search.tgl_terima); }
                    sqlMasuk += " ORDER BY s.tanggal_disposisi DESC, s.no_agenda DESC";

                    db.query(sqlMasuk, paramsMasuk, (err, masuk) => {
                        let sqlKeluar = `SELECT sk.*, u.nama as nama_operator FROM surat_keluar sk LEFT JOIN users u ON sk.operator_id = u.id WHERE 1=1`;
                        let paramsKeluar = [];
                        if (search.sk_perihal) { sqlKeluar += " AND sk.perihal LIKE ?"; paramsKeluar.push(`%${search.sk_perihal}%`); }
                        if (search.sk_tujuan) { sqlKeluar += " AND sk.tujuan_surat LIKE ?"; paramsKeluar.push(`%${search.sk_tujuan}%`); }
                        if (search.sk_konseptor) { sqlKeluar += " AND sk.konseptor LIKE ?"; paramsKeluar.push(`%${search.sk_konseptor}%`); }
                        if (search.sk_operator) { sqlKeluar += " AND u.nama LIKE ?"; paramsKeluar.push(`%${search.sk_operator}%`); }
                        if (search.sk_tgl_surat) { sqlKeluar += " AND sk.tanggal_surat = ?"; paramsKeluar.push(search.sk_tgl_surat); }
                        if (search.sk_tgl_kirim) { sqlKeluar += " AND sk.tanggal_surat = ?"; paramsKeluar.push(search.sk_tgl_kirim); }
                        if (search.sk_tgl_input) { sqlKeluar += " AND DATE(sk.created_at) = ?"; paramsKeluar.push(search.sk_tgl_input); }
                        sqlKeluar += " ORDER BY sk.id DESC";

                        db.query(sqlKeluar, paramsKeluar, (err, keluar) => {
                            res.render('index', { 
                                user: req.session.user, 
                                suratMasuk: masuk || [], 
                                suratKeluar: keluar || [], 
                                instansiList: dataInstansi,
                                kodeList: dataKode,
                                konseptorList: dataKonseptor,
                                stats: { totalMasuk: (masuk||[]).length, totalKeluar: (keluar||[]).length }, 
                                query: search, msg: msg 
                            });
                        });
                    });
                }
            });
        });
    });
});

// 6. ADMIN PARAMETERS
app.post('/admin/tambah-user', (req, res) => {
    db.query('INSERT INTO users (username, password, nama, role) VALUES (?,?,?,?)', [req.body.username, req.body.password, req.body.nama, req.body.role], () => res.redirect('/surat'));
});
app.get('/admin/hapus-user/:id', (req, res) => { db.query('DELETE FROM users WHERE id=?', [req.params.id], () => res.redirect('/surat')); });

app.post('/admin/parameter/tambah', (req, res) => { db.query('INSERT IGNORE INTO parameter_instansi (nama_instansi) VALUES (?)', [req.body.nama_instansi], () => res.redirect('/surat')); });
app.get('/admin/parameter/hapus/:id', (req, res) => { db.query('DELETE FROM parameter_instansi WHERE id=?', [req.params.id], () => res.redirect('/surat')); });
app.post('/admin/parameter/import', upload.single('file_csv'), (req, res) => {
    if(!req.file) return res.redirect('/surat'); const r=[];
    csv.parseFile(req.file.path).on("data",(d)=>{if(d[0])r.push([d[0]])}).on("end",()=>{
        fs.unlinkSync(req.file.path); db.query('INSERT IGNORE INTO parameter_instansi (nama_instansi) VALUES ?',[r],()=>res.redirect('/surat'));
    });
});

app.post('/admin/kode/tambah', (req, res) => { db.query('INSERT IGNORE INTO parameter_kode_surat (kode, deskripsi) VALUES (?,?)', [req.body.kode, req.body.deskripsi], () => res.redirect('/surat')); });
app.get('/admin/kode/hapus/:id', (req, res) => { db.query('DELETE FROM parameter_kode_surat WHERE id=?', [req.params.id], () => res.redirect('/surat')); });
app.post('/admin/kode/import', upload.single('file_csv'), (req, res) => {
    if(!req.file) return res.redirect('/surat'); const r=[];
    csv.parseFile(req.file.path).on("data",(d)=>{if(d[0])r.push([d[0], d[1] || '']) }).on("end",()=>{
        fs.unlinkSync(req.file.path); db.query('INSERT IGNORE INTO parameter_kode_surat (kode, deskripsi) VALUES ?',[r],()=>res.redirect('/surat'));
    });
});

// UPDATE KONSEPTOR: Tambah Kolom No HP
app.post('/admin/konseptor/tambah', (req, res) => { 
    // Format insert: nama, no_hp
    db.query('INSERT IGNORE INTO parameter_konseptor (nama_konseptor, no_hp) VALUES (?,?)', 
    [req.body.nama_konseptor, req.body.no_hp], 
    () => res.redirect('/surat')); 
});

app.get('/admin/konseptor/hapus/:id', (req, res) => { db.query('DELETE FROM parameter_konseptor WHERE id=?', [req.params.id], () => res.redirect('/surat')); });

// UPDATE IMPORT KONSEPTOR: Handle CSV Kolom 1=Nama, Kolom 2=NoHP
app.post('/admin/konseptor/import', upload.single('file_csv'), (req, res) => {
    if(!req.file) return res.redirect('/surat'); const r=[];
    csv.parseFile(req.file.path).on("data",(d)=>{
        if(d[0]) r.push([d[0], d[1] || '']); // Ambil Nama dan No HP (kalau ada)
    }).on("end",()=>{
        fs.unlinkSync(req.file.path); 
        db.query('INSERT IGNORE INTO parameter_konseptor (nama_konseptor, no_hp) VALUES ?',[r],()=>res.redirect('/surat'));
    });
});

// 7. SURAT MASUK
app.post('/surat-masuk/tambah', (req, res) => {
    const d = req.body;
    const now = new Date();
    const tahun = now.getFullYear();
    let jenis = d.jenis_surat === 'Lainnya' ? d.input_lainnya : d.jenis_surat;

    db.query("SELECT id FROM surat_masuk WHERE TRIM(nomor_surat) = ?", [d.nomor_surat.trim()], (err, resDup) => {
        if (resDup.length > 0) {
            req.session.msg = { type: 'danger', text: `GAGAL: Nomor ${d.nomor_surat} sudah ada.` };
            return res.redirect('/surat');
        }
        db.query("SELECT MAX(no_agenda) as last FROM surat_masuk WHERE YEAR(tanggal_disposisi) = ?", [tahun], (err, resAg) => {
            let nextNo = 1;
            if (resAg && resAg.length > 0 && resAg[0].last !== null) {
                nextNo = parseInt(resAg[0].last) + 1;
            }
            db.query(`INSERT INTO surat_masuk (no_agenda, nomor_surat, kode_surat, sumber_surat, jenis_surat, perihal, ringkasan_perihal, tanggal_surat, tanggal_terima, asal_upt, tingkat_keamanan, operator_id, tanggal_disposisi) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`,
            [nextNo, d.nomor_surat, d.kode_surat, d.sumber_surat, jenis, d.perihal, d.ringkasan_perihal, d.tanggal_surat, d.tanggal_terima, d.asal_upt, d.tingkat_keamanan, req.session.user.id, now], 
            () => { 
                req.session.msg = { type: 'success', text: `Sukses! Agenda Baru: ${String(nextNo).padStart(2,'0')}-${tahun}` }; 
                res.redirect('/surat'); 
            });
        });
    });
});

app.post('/surat-masuk/update', (req, res) => {
    const d = req.body;
    let jenis = d.jenis_surat === 'Lainnya' ? d.input_lainnya : d.jenis_surat;
    db.query("SELECT id FROM surat_masuk WHERE TRIM(nomor_surat) = ? AND id != ?", [d.nomor_surat.trim(), d.id], (err, resDup) => {
        if (resDup.length > 0) { req.session.msg = { type: 'danger', text: 'Gagal Update: Nomor Duplikat.' }; return res.redirect('/surat'); }
        db.query(`UPDATE surat_masuk SET nomor_surat=?, kode_surat=?, sumber_surat=?, jenis_surat=?, perihal=?, ringkasan_perihal=?, tanggal_surat=?, tanggal_terima=?, asal_upt=?, tingkat_keamanan=? WHERE id=?`,
        [d.nomor_surat, d.kode_surat, d.sumber_surat, jenis, d.perihal, d.ringkasan_perihal, d.tanggal_surat, d.tanggal_terima, d.asal_upt, d.tingkat_keamanan, d.id], 
        () => { req.session.msg = { type: 'success', text: 'Update Berhasil' }; res.redirect('/surat'); });
    });
});

app.get('/surat-masuk/edit/:id', (req, res) => { db.query('SELECT * FROM surat_masuk WHERE id=?',[req.params.id],(e,r)=>res.json(r[0]||{})) });
app.get('/surat-masuk/hapus/:id', (req, res) => { db.query('DELETE FROM surat_masuk WHERE id=?',[req.params.id],()=>res.redirect('/surat')) });
app.get('/surat-masuk/cetak-disposisi/:id', (req, res) => { db.query(`SELECT s.*, u.nama as nama_operator FROM surat_masuk s LEFT JOIN users u ON s.operator_id=u.id WHERE s.id=?`,[req.params.id],(e,r)=>res.render('cetak_disposisi',{s:r[0]})) });

// 8. SURAT KELUAR (AUTO NUMBER + KIRIM WA)
app.post('/surat-keluar/tambah', (req, res) => {
    const d = req.body;
    const kode = d.kode_surat || "";
    const tahun = new Date(d.tanggal_surat).getFullYear();
    const prefix = kode.substring(0, 2).toUpperCase();

    // 1. Generate Nomor Otomatis
    db.query(`SELECT nomor_surat FROM surat_keluar WHERE kode_surat LIKE ? AND YEAR(tanggal_surat) = ?`, [`${prefix}%`, tahun], (err, results) => {
        if (err) {
            req.session.msg = { type: 'danger', text: 'DB Error: ' + err.message };
            return res.redirect('/surat?tab=keluar');
        }

        let maxNo = 0;
        if (results && results.length > 0) {
            results.forEach(row => {
                const parts = row.nomor_surat.split('-');
                const lastPart = parts[parts.length - 1];
                const no = parseInt(lastPart);
                if (!isNaN(no) && no > maxNo) maxNo = no;
            });
        }
        const nextNo = maxNo + 1;
        const finalNomorSurat = `WP10.PAS.7-${kode}-${nextNo}`;

        // 2. Insert Data
        db.query(`INSERT INTO surat_keluar (nomor_surat, kode_surat, tujuan_surat, perihal, ringkasan_perihal, tanggal_surat, sumber_surat, konseptor, tembusan, operator_id) VALUES (?,?,?,?,?,?,?,?,?,?)`, 
        [finalNomorSurat, d.kode_surat, d.tujuan_surat, d.perihal, d.ringkasan_perihal, d.tanggal_surat, 'Surat Keluar', d.konseptor, d.tembusan, req.session.user.id], 
        (err2) => {
            if (err2) {
                req.session.msg = { type: 'danger', text: 'Gagal Simpan: ' + err2.message };
                return res.redirect('/surat?tab=keluar');
            }

            // 3. LOGIKA KIRIM WA (Cari No HP Konseptor)
            db.query('SELECT no_hp FROM parameter_konseptor WHERE nama_konseptor = ?', [d.konseptor], (err3, resHP) => {
                if (!err3 && resHP.length > 0 && resHP[0].no_hp) {
                    const noHP = resHP[0].no_hp;
                    // Format Pesan WA
                    const pesanWA = `*NOTIFIKASI SURAT KELUAR*\n\n` +
                                    `Yth. ${d.konseptor},\n` +
                                    `Surat berikut telah diregistrasi:\n\n` +
                                    `📄 *No Surat:* ${finalNomorSurat}\n` +
                                    `📅 *Tanggal:* ${d.tanggal_surat}\n` +
                                    `🏢 *Tujuan:* ${d.tujuan_surat}\n` +
                                    `📝 *Perihal:* ${d.perihal}\n\n` +
                                    `Terima kasih.`;
                    
                    // Panggil Fungsi Kirim
                    kirimNotifikasiWA(noHP, pesanWA);
                }
            });

            req.session.msg = { type: 'success', text: `Berhasil! Nomor Surat: ${finalNomorSurat}` };
            res.redirect('/surat?tab=keluar');
        });
    });
});

app.listen(3000, () => console.log('SIDIBA Ready on port 3000'));