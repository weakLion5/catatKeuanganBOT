const { Telegraf, Markup } = require('telegraf');
const fs = require('fs');
const ExcelJS = require('exceljs');
const db = require('./db');

const token = '8896949750:AAGLKu8Ts5ZckTLcEb3Hp33tHdPjAZbCWys';
const bot = new Telegraf(token);
const userSessions = {};

// ==========================================
// 📱 UI KEYBOARDS
// ==========================================
const getMainKeyboard = () => {
    return Markup.keyboard([
        ['➕ Tambah Pengeluaran', '💰 Input Pemasukan'],
        ['💳 Cek Saldo', '📝 Cek Harian'],
        ['⚙️ Edit Pengeluaran', '⚙️ Edit Saldo'],
        ['📊 Export Rekap', '🗑️ Hapus Sebagian'],
        ['⚠️ Reset Data', '❌ Batal']
    ]).resize();
};

const getCancelKeyboard = () => {
    return Markup.keyboard([['❌ Batal']]).resize();
};

const getDecisionKeyboard = () => {
    return Markup.keyboard([
        ['📝 Tambah Catatan', '⏩ Enggak Usah'],
        ['❌ Batal']
    ]).resize();
};

const getOverdraftKeyboard = () => {
    return Markup.keyboard([
        ['⚠️ Tetap Catat (Minus)', '❌ Batalin Aja']
    ]).resize();
};

// ==========================================
// 🎭 DYNAMIC SALDO COMMENTATOR
// ==========================================
const getSaldoComment = (saldo) => {
    if (saldo < 0) {
        return `\n\n🚨 *WADUH DEFISIT EXTREME!* Saldo lo minus Rp${saldo} bro! Ini sih udah fiks mode ngutang parah. Rem total jajan lo sekarang juga, fokus cari pemasukan biar gak dikejar rentenir! 💀`;
    } else if (saldo <= 1000) {
        return `\n\n😭 *Kondisi Kritis Abis!* Saldo lo tinggal Rp${saldo} doang anjir. Mengenaskan parah! Yuk semangat nyari cuan lagi dan manage duitnya lebih ketat. Roda berputar bro, lo pasti bisa nabung lagi dari nol! (づ￣ ³￣)づ`;
    } else if (saldo <= 300000) {
        return `\n\n⚠️ *Rem Dikit Bro, Jangan Lengah!* Saldo lo Rp${saldo}. Inget kata gue, jangan boros-boros jajan boba atau hal gak jelas dulu. Utamain kebutuhan pokok lo biar gak boncos pas akhir bulan!`;
    } else if (saldo <= 1000000) {
        return `\n\n👍 *Lumayan Aman Sentosa!* Saldo lo terhitung Rp${saldo}. Dompet lo tebel dikit sih sekarang, tapi tetep kontrol diri ya, jangan langsung khilaf foya-foya! Tetep bijak manage *cashflow* lo.`;
    } else {
        return `\n\n🤑 *GOKIL, MODE SULTAN AKTIF!* Saldo lo tembus Rp${saldo}. Parah, elite banget gaya lo! Tapi inget roda berputar bro, jangan lupa sisihin buat tabungan masa depan ya, biar kekayaan lo long-lasting dan gak numpang lewat doang! ✨`;
    }
};

const getFormattedFileName = (titleInfo, ext) => {
    const date = new Date();
    const days = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
    const months = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

    const dayName = days[date.getDay()];
    const d = String(date.getDate()).padStart(2, '0');
    const m = months[date.getMonth()];
    const y = date.getFullYear();
    const h = String(date.getHours()).padStart(2, '0');
    const min = String(date.getMinutes()).padStart(2, '0');

    const tipeRekap = titleInfo.split(' ')[0];
    return `Rekap_Keuangan_${tipeRekap}_${dayName}-${d}-${m}-${y}_${h}-${min}.${ext}`;
};

// Generate TXT
const generateTxt = (data, title, currentSaldo) => {
    let txt = `========================================================================\n`;
    txt += `                     REKAP PENGELUARAN LO\n`;
    txt += `                     Tipe: ${title}\n`;
    txt += `========================================================================\n`;
    txt += `TANGGAL      | BARANG                       | NOMINAL   | CATATAN\n`;
    txt += `------------------------------------------------------------------------\n`;

    let total = 0;
    data.forEach(row => {
        const tgl = row.tanggal.split(' ')[0];
        const [y, m, d] = tgl.split('-');
        const formatTgl = `${d}/${m}/${y.slice(-2)}`;
        
        const namaBarang = row.nama_barang.padEnd(28, ' ').slice(0, 28);
        const nominalStr = `Rp${row.jumlah}`.padEnd(9, ' ');
        const catatanStr = row.deskripsi ? row.deskripsi : '-';
        
        txt += `${formatTgl}     | ${namaBarang} | ${nominalStr} | ${catatanStr}\n`;
        total += row.jumlah;
    });

    txt += `========================================================================\n`;
    txt += `TOTAL PENGELUARAN: Rp${total}\n`;
    txt += `SISA SALDO AKTIF : Rp${currentSaldo}\n`;
    txt += `========================================================================\n`;

    const fileName = getFormattedFileName(title, 'txt');
    fs.writeFileSync(fileName, txt);
    return fileName;
};

// Generate Excel
const generateExcel = async (data, title, currentSaldo) => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Rekap');

    sheet.columns = [
        { header: 'Tanggal', key: 'tanggal', width: 20 },
        { header: 'Nama Barang', key: 'nama_barang', width: 30 },
        { header: 'Jumlah (Rp)', key: 'jumlah', width: 15 },
        { header: 'Catatan', key: 'deskripsi', width: 40 }
    ];

    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1C1C1E' } };
    sheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };

    let total = 0;
    data.forEach(row => {
        sheet.addRow({ 
            tanggal: row.tanggal, 
            nama_barang: row.nama_barang, 
            jumlah: row.jumlah,
            deskripsi: row.deskripsi ? row.deskripsi : '-'
        });
        total += row.jumlah;
    });

    sheet.addRow({});
    const totalRow = sheet.addRow({ tanggal: 'TOTAL PENGELUARAN', nama_barang: '', column: '', jumlah: total, deskripsi: '' });
    totalRow.font = { bold: true };
    totalRow.getCell('jumlah').numFmt = '"Rp"#,##0.00';

    const saldoRow = sheet.addRow({ tanggal: 'SISA SALDO AKTIF', nama_barang: '', column: '', jumlah: currentSaldo, deskripsi: '' });
    saldoRow.font = { bold: true, color: { argb: 'FF007AFF' } };

    const fileName = getFormattedFileName(title, 'xlsx');
    await workbook.xlsx.writeFile(fileName);
    return fileName;
};

const prosesDanKirimRekap = async (ctx, chatId, choice, param) => {
    try {
        const allData = await db.getAllExpenses(chatId);
        let filteredData = [];
        let titleInfo = '';

        allData.forEach(row => {
            const [datePart] = row.tanggal.split(' ');
            const [yyyy, mm, dd] = datePart.split('-');
            const yy = yyyy.slice(-2);
            let isMatch = false;

            if (choice === '1' && param === `${dd}/${mm}/${yy}`) { isMatch = true; titleInfo = `Harian (${param})`; } 
            else if (choice === '2') {
                const [inputMm, inputWeek] = param.split('/');
                const dayInt = parseInt(dd, 10);
                const weekOfMonth = Math.ceil(dayInt / 7).toString();
                if (mm === inputMm && weekOfMonth === inputWeek) { isMatch = true; titleInfo = `Mingguan (Bulan ${inputMm} Minggu ${inputWeek})`; }
            }
            else if (choice === '3' && param === mm) { isMatch = true; titleInfo = `Bulanan (Bulan ${mm})`; }
            else if (choice === '4' && param === yy) { isMatch = true; titleInfo = `Tahunan (20${yy})`; }
            else if (choice === 'semua') { isMatch = true; titleInfo = `Semua Data`; }

            if (isMatch) filteredData.push(row);
        });

        if (filteredData.length === 0) {
            await ctx.reply(`Wah, nggak ada pengeluaran di waktu yang lo cari (${titleInfo}).`, getMainKeyboard());
            return;
        }

        const currentSaldo = await db.getSaldo(chatId);

        const txtFile = generateTxt(filteredData, titleInfo, currentSaldo);
        const xlsxFile = await generateExcel(filteredData, titleInfo, currentSaldo);

        await ctx.replyWithDocument({ source: txtFile }, { caption: 'Ini rekap laporan versi Teks (.txt) lo bro.' });
        await ctx.replyWithDocument({ source: xlsxFile }, { caption: 'Ini rekap laporan versi Excel (.xlsx) detail lo. Silakan di-open!', ...getMainKeyboard() });

        fs.unlinkSync(txtFile);
        fs.unlinkSync(xlsxFile);

    } catch (error) {
        console.error(error);
        await ctx.reply('Ada error pas nge-generate rekap anjir. Cek terminal lo.', getMainKeyboard());
    }
};

const getDataByDateString = async (chatId, targetDateString) => {
    const allData = await db.getAllExpenses(chatId);
    return allData.filter(row => {
        const [datePart] = row.tanggal.split(' ');
        const [yyyy, mm, dd] = datePart.split('-');
        const yy = yyyy.slice(-2);
        return `${dd}/${mm}/${yy}` === targetDateString;
    });
};

// ==========================================
// 🚀 SAMBUTAN /START CUTE & ESTETIK
// ==========================================
bot.start(async (ctx) => {
    const chatId = ctx.chat.id.toString();
    if (userSessions[chatId]) delete userSessions[chatId]; 

    const cuteGifUrl = 'https://media2.giphy.com/media/v1.Y2lkPTc5MGI3NjExZHB0ZXRnZW93N3ZxNXlsbjBsOXl5M2Jucms0amo2ZGc5c3ZudXV5eSZlcD12MV9pbnRlcm5hbF9naWZfYnlfaWQmY3Q9Zw/6hKL8BI8rRNrMRFtAx/giphy.gif';
    
    const welcomeMessage = `(づ｡◕‿‿◕｡)づ *HALO BRO! WELCOME TO BOT KEUANGAN* 💸\n\n` +
        `Biar dompet lu nggak menangis di pojokan dan uang seribuan lu nggak ghaib entah kemana, yuk rajin dicatet! (ﾉ◕ヮ◕)ﾉ✧･ﾟ✧\n\n` +
        `Sekarang bener-bener gampang parah, tinggal *KLIK tombol UI* di bawah chat lu buat mutasi data. Anti ribet, anti pusing! ✨\n\n` +
        `Kalo bingung di tengah jalan, pencet atau ketik /help aja kapan pun ya bro. Gas kelola duit lo!`;

    try {
        await ctx.replyWithAnimation(cuteGifUrl, {
            caption: welcomeMessage,
            parse_mode: 'Markdown',
            ...getMainKeyboard()
        });
    } catch (err) {
        console.error('Gagal ngirim GIF sambutan:', err.message);
        await ctx.reply(welcomeMessage, {
            parse_mode: 'Markdown',
            ...getMainKeyboard()
        });
    }
});

bot.help((ctx) => {
    ctx.reply('Klik tombol di bawah chat lu buat navigasi perintah ya bro:', getMainKeyboard());
});

// ==========================================
// ⚙️ CORE MESSAGE HANDLER (State Machine)
// ==========================================
bot.on('text', async (ctx) => {
    const chatId = ctx.chat.id.toString();
    const text = ctx.message.text.trim();

    if (text.toLowerCase() === '/start' || text.toLowerCase() === '/help') return;

    if (text.toLowerCase() === '!batal' || text.toLowerCase() === '/batal' || text === '❌ Batal') {
        if (userSessions[chatId]) {
            delete userSessions[chatId];
            return ctx.reply('Sip, proses dibatalin bro.', getMainKeyboard());
        } else {
            return ctx.reply('Nggak ada proses yang jalan anjir, apanya yang mau dibatalin?', getMainKeyboard());
        }
    }

    const session = userSessions[chatId];

    // --- STATE IDLE ---
    if (!session) {
        if (text.toLowerCase() === '/tambah' || text === '➕ Tambah Pengeluaran') {
            userSessions[chatId] = { step: 'WAITING_FOR_NAME' };
            return ctx.reply('Nama barangnya apa nih?', getCancelKeyboard());
        } 
        else if (text.toLowerCase() === '/gajian' || text === '💰 Input Pemasukan') {
            userSessions[chatId] = { step: 'WAITING_FOR_GAJIAN_AMOUNT' };
            return ctx.reply('Wih mantap cair! Berapa duit yang masuk? (Angka aja, misal: 1000000)', getCancelKeyboard());
        }
        else if (text.toLowerCase() === '/saldo' || text === '💳 Cek Saldo') {
            const currentSaldo = await db.getSaldo(chatId);
            const comment = getSaldoComment(currentSaldo); 
            return ctx.reply(`💳 *Saldo Lo Saat Ini: Rp${currentSaldo}*${comment}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
        }
        else if (text.toLowerCase() === '/rekap' || text === '📊 Export Rekap') {
            userSessions[chatId] = { step: 'WAITING_FOR_RECAP_TYPE' };
            return ctx.reply(`Mau rekap dokumen yang mana bro?\n\n1. Harian\n2. Mingguan\n3. Bulanan\n4. Tahunan\n5. Semua\n\n(Balas pake angkanya aja, misal: 1)`, getCancelKeyboard());
        }
        else if (text.toLowerCase() === '/cek' || text.toLowerCase() === '/cat' || text === '📝 Cek Harian') {
            userSessions[chatId] = { step: 'WAITING_FOR_CEK_DATE' };
            return ctx.reply('Mau cek pengeluaran tanggal berapa bro?\nFormat: DD/MM/YY (Contoh: 21/06/26)', getCancelKeyboard());
        }
        else if (text.toLowerCase() === '/edit' || text === '⚙️ Edit Pengeluaran') {
            userSessions[chatId] = { step: 'WAITING_FOR_EDIT_DATE' };
            return ctx.reply('Data pengeluaran tanggal berapa yang mau lo edit?\nFormat: DD/MM/YY (Contoh: 21/06/26)', getCancelKeyboard());
        }
        else if (text.toLowerCase() === '/editsaldo' || text === '⚙️ Edit Saldo') {
            const currentSaldo = await db.getSaldo(chatId);
            userSessions[chatId] = { step: 'WAITING_FOR_NEW_SALDO', currentSaldo: currentSaldo };
            return ctx.reply(`💳 Saldo aktif lo sekarang terhitung: *Rp${currentSaldo}*\n\nLu mau ubah/adjust saldo aktif lo jadi berapa sekarang? (Ketik nominal barunya langsung, misal: 18000)`, { parse_mode: 'Markdown', ...getCancelKeyboard() });
        }
        else if (text.toLowerCase() === '/hapus' || text === '🗑️ Hapus Sebagian') {
            userSessions[chatId] = { step: 'WAITING_FOR_DELETE_DATE' };
            return ctx.reply('Data pengeluaran tanggal berapa yang mau lo hapus sebagian?\nFormat: DD/MM/YY (Contoh: 21/06/26)', getCancelKeyboard());
        }
        else if (text.toLowerCase() === '/reset' || text === '⚠️ Reset Data') {
            userSessions[chatId] = { step: 'WAITING_FOR_RESET_CONFIRMATION' };
            return ctx.reply('⚠️ *WARNING BAHAYA!* ⚠️\n\nLu beneran mau ngapus *SELURUH* data pengeluaran dan pemasukan lu dari awal sampe akhir? Proses ini nggak bisa di-undo alias mutlak hilang.\n\nKalo lu beneran yakin pengen reset jadi 0, ketik kalimat di bawah ini persis:\n\n`HAPUS SEMUA DATA GUE`\n\n(Kalo ga yakin, klik Batal aja di bawah).', { parse_mode: 'Markdown', ...getCancelKeyboard() });
        }
        else if (text.toLowerCase() === '/whoami') {
            const anonMessage = `🕵️‍♂️ *CLASSIFIED SYSTEM ADMINISTRATOR* 🕵️‍♂️\n\n` +
                `👤 *Identity:* [REDACTED]\n` +
                `📍 *Location:* Unknown Proxy\n` +
                `💻 *Role:* The Architect\n` +
                `🔒 *Clearance Level:* God Mode (Level 99)\n\n` +
                `_"I know exactly where every single Rupiah goes, but my identity remains a ghost."_ 👁️`;
            
            return ctx.reply(anonMessage, { parse_mode: 'Markdown', ...getMainKeyboard() });
        }
        return ctx.reply('Gue nggak paham perintah lo anjir. Klik aja tombol UI di bawah biar gampang.', getMainKeyboard());
    }

    // ==========================================
    // ALUR RESET DATABASE
    // ==========================================
    if (session.step === 'WAITING_FOR_RESET_CONFIRMATION') {
        if (text === 'HAPUS SEMUA DATA GUE') {
            try {
                await db.resetUserData(chatId);
                await ctx.reply('💥 *DUARRR!* 💥\n\nBeres bro! Semua data, riwayat ngutang, dan *history* gajian lo udah musnah berkeping-keping di cloud. Lembaran baru, saldo Rp0. Jangan boros lagi anjir!', { parse_mode: 'Markdown', ...getMainKeyboard() });
            } catch (err) {
                console.error(err);
                await ctx.reply('Wah ada error pas nyoba ngebakar database lu. Cek terminal!', getMainKeyboard());
            }
        } else {
            await ctx.reply('Kalimat lu salah atau typo. Reset dibatalin demi keamanan, data lu masih utuh 100%.', getMainKeyboard());
        }
        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // ⚙️ ALUR EDIT SALDO AKTIF
    // ==========================================
    if (session.step === 'WAITING_FOR_NEW_SALDO') {
        const newSaldo = parseInt(text, 10);
        if (isNaN(newSaldo)) return ctx.reply('Masukin angka nominal yang bener anjir! Coba lagi:', getCancelKeyboard());

        const current = session.currentSaldo;
        const diff = newSaldo - current;

        try {
            if (diff > 0) {
                await db.addPemasukan(chatId, diff, 'Penyesuaian Saldo Sistem');
            } else if (diff < 0) {
                await db.addExpense(chatId, 'Penyesuaian Saldo Sistem', Math.abs(diff), '-');
            }
            
            const comment = getSaldoComment(newSaldo); 
            await ctx.reply(`Beres anjir! Saldo aktif lu berhasil di-adjust dari *Rp${current}* menjadi:\n\n💳 *Rp${newSaldo}* 💸\n\nRiwayat penyesuaian udah otomatis dicatat sistem ke cloud!${comment}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
        } catch (error) {
            console.error(error);
            await ctx.reply('Error pas nyoba nge-adjust saldo. Cek terminal.', getMainKeyboard());
        }
        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // 💰 ALUR INPUT PEMASUKAN
    // ==========================================
    if (session.step === 'WAITING_FOR_GAJIAN_AMOUNT') {
        const jumlahPemasukan = parseInt(text, 10);
        if (isNaN(jumlahPemasukan) || jumlahPemasukan <= 0) {
            return ctx.reply('Yakali minus atau nol! Harus angka lebih dari 0 anjir. Coba masukin lagi nominal gajian lo:', getCancelKeyboard());
        }

        userSessions[chatId].tempAmount = jumlahPemasukan;
        userSessions[chatId].step = 'WAITING_FOR_GAJIAN_DESC_DECISION';
        return ctx.reply('Mau menambahkan catatan singkat biar lu inget detailnya nggak?', getDecisionKeyboard());
    }

    if (session.step === 'WAITING_FOR_GAJIAN_DESC_DECISION') {
        if (text === '📝 Tambah Catatan') {
            userSessions[chatId].step = 'WAITING_FOR_GAJIAN_DESC_INPUT';
            return ctx.reply('Oke, ketik catatan singkatnya sekarang:', getCancelKeyboard());
        } 
        else if (text === '⏩ Enggak Usah') {
            try {
                await db.addPemasukan(chatId, userSessions[chatId].tempAmount, '-');
                const currentSaldo = await db.getSaldo(chatId);
                const comment = getSaldoComment(currentSaldo);
                await ctx.reply(`Sip! Pemasukan Rp${userSessions[chatId].tempAmount} berhasil nyangkut di Firebase.\n💳 *Saldo Total Lo Sekarang: Rp${currentSaldo}*${comment}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
            } catch (error) {
                await ctx.reply('Error pas masukin saldo.', getMainKeyboard());
            }
            delete userSessions[chatId];
            return;
        } else {
            return ctx.reply('Pencet tombol UI di bawah aja anjir, pilih Tambah Catatan atau Enggak Usah:', getDecisionKeyboard());
        }
    }

    if (session.step === 'WAITING_FOR_GAJIAN_DESC_INPUT') {
        try {
            await db.addPemasukan(chatId, userSessions[chatId].tempAmount, text);
            const currentSaldo = await db.getSaldo(chatId);
            const comment = getSaldoComment(currentSaldo);
            await ctx.reply(`Sip! Pemasukan Rp${userSessions[chatId].tempAmount} (Catatan: ${text}) berhasil masuk Firebase.\n💳 *Saldo Total Lo Sekarang: Rp${currentSaldo}*${comment}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
        } catch (error) {
            await ctx.reply('Error pas masukin saldo.', getMainKeyboard());
        }
        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // ➕ ALUR TAMBAH PENGELUARAN 
    // ==========================================
    if (session.step === 'WAITING_FOR_NAME') {
        userSessions[chatId].namaBarang = text;
        userSessions[chatId].step = 'WAITING_FOR_AMOUNT';
        return ctx.reply(`Oke, *${text}*. Berapa harganya? (Angka aja)`, { parse_mode: 'Markdown', ...getCancelKeyboard() });
    }

    if (session.step === 'WAITING_FOR_AMOUNT') {
        const jumlah = parseInt(text, 10);
        if (isNaN(jumlah) || jumlah <= 0) {
            return ctx.reply('Yakali harganya minus atau nol! Masukin angka yang bener lebih dari 0 anjir. Coba lagi:', getCancelKeyboard());
        }

        userSessions[chatId].tempAmount = jumlah;
        
        db.getSaldo(chatId).then((currentSaldo) => {
            if (jumlah > currentSaldo) {
                userSessions[chatId].step = 'WAITING_FOR_OVERDRAFT_DECISION';
                return ctx.reply(`⚠️ *EHH BUSET!* Saldo lu cuma Rp${currentSaldo} kok ngide ngeluarin Rp${jumlah}?! 💀\n\nIni fix mau dicatet sebagai defisit/ngutang, atau gajadi?`, { parse_mode: 'Markdown', ...getOverdraftKeyboard() });
            } else {
                userSessions[chatId].step = 'WAITING_FOR_EXPENSE_DESC_DECISION';
                return ctx.reply('Mau menambahkan catatan singkat biar lu inget detailnya nggak?', getDecisionKeyboard());
            }
        }).catch(() => {
            return ctx.reply('Gagal ngecek saldo database. Ulangin lagi anjir.', getCancelKeyboard());
        });
        return;
    }

    if (session.step === 'WAITING_FOR_OVERDRAFT_DECISION') {
        if (text === '⚠️ Tetap Catat (Minus)') {
            userSessions[chatId].step = 'WAITING_FOR_EXPENSE_DESC_DECISION';
            return ctx.reply('Nyali lu gede juga milih ngutang/defisit wkwk. Yaudah, mau nambahin catatan singkat biar lu inget detailnya nggak?', getDecisionKeyboard());
        } 
        else if (text === '❌ Batalin Aja') {
            delete userSessions[chatId];
            return ctx.reply('Nah gitu dong sadar diri! 😌 Transaksi dibatalin, uang lu aman.', getMainKeyboard());
        } else {
            return ctx.reply('Pencet tombol UI di bawah aja anjir, pilih Tetap Catat atau Batalin:', getOverdraftKeyboard());
        }
    }

    if (session.step === 'WAITING_FOR_EXPENSE_DESC_DECISION') {
        if (text === '📝 Tambah Catatan') {
            userSessions[chatId].step = 'WAITING_FOR_EXPENSE_DESC_INPUT';
            return ctx.reply('Oke, ketik catatan detail pengeluarannya sekarang:', getCancelKeyboard());
        } 
        else if (text === '⏩ Enggak Usah') {
            try {
                await db.addExpense(chatId, userSessions[chatId].namaBarang, userSessions[chatId].tempAmount, '-');
                const currentSaldo = await db.getSaldo(chatId);
                const comment = getSaldoComment(currentSaldo);
                let warningDefisit = currentSaldo < 0 ? '\n🚨 *AWAS LU LAGI DEFISIT/NGUTANG!*' : comment;
                await ctx.reply(`Mantap! *${userSessions[chatId].namaBarang}* (Rp${userSessions[chatId].tempAmount}) berhasil dicatat. ✅\n💳 Sisa Saldo Lo: Rp${currentSaldo}${warningDefisit}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
            } catch (error) {
                await ctx.reply('Error masukin ke cloud database, coba lagi nanti.', getMainKeyboard());
            }
            delete userSessions[chatId];
            return;
        } else {
            return ctx.reply('Pencet tombol UI di bawah aja anjir, pilih Tambah Catatan atau Enggak Usah:', getDecisionKeyboard());
        }
    }

    if (session.step === 'WAITING_FOR_EXPENSE_DESC_INPUT') {
        try {
            await db.addExpense(chatId, userSessions[chatId].namaBarang, userSessions[chatId].tempAmount, text);
            const currentSaldo = await db.getSaldo(chatId);
            const comment = getSaldoComment(currentSaldo); 
            let warningDefisit = currentSaldo < 0 ? '\n🚨 *AWAS LU LAGI DEFISIT/NGUTANG!*' : comment;
            await ctx.reply(`Mantap! *${userSessions[chatId].namaBarang}* (Rp${userSessions[chatId].tempAmount}) berhasil dicatat. ✅\n📝 Catatan detail: ${text}\n💳 Sisa Saldo Lo: Rp${currentSaldo}${warningDefisit}`, { parse_mode: 'Markdown', ...getMainKeyboard() });
        } catch (error) {
            await ctx.reply('Error masukin ke database, coba lagi nanti.', getMainKeyboard());
        }
        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // 📊 ALUR REKAP & EXPORT
    // ==========================================
    if (session.step === 'WAITING_FOR_RECAP_TYPE') {
        const choice = text;
        if (!['1', '2', '3', '4', '5'].includes(choice)) return ctx.reply('Pilih angkanya aja (1-5). Coba lagi:', getCancelKeyboard());

        if (choice === '5') {
            await ctx.reply('Bentar ya, lagi gue narik dari cloud...');
            await prosesDanKirimRekap(ctx, chatId, 'semua', '');
            delete userSessions[chatId];
            return;
        }

        userSessions[chatId].step = 'WAITING_FOR_RECAP_PARAM';
        userSessions[chatId].recapChoice = choice;

        if (choice === '1') return ctx.reply('Masukin tanggalnya bro. Format DD/MM/YY (Contoh: 21/06/26):', getCancelKeyboard());
        if (choice === '2') return ctx.reply('Masukin bulannya & minggu ke berapa. Format MM/W (Contoh: 05/1):', getCancelKeyboard());
        if (choice === '3') return ctx.reply('Masukin bulannya. Format MM (Contoh: 05):', getCancelKeyboard());
        if (choice === '4') return ctx.reply('Masukin tahunnya. Format YY (Contoh: 26):', getCancelKeyboard());
        return;
    }

    if (session.step === 'WAITING_FOR_RECAP_PARAM') {
        const param = text;
        const choice = userSessions[chatId].recapChoice;
        
        await ctx.reply('Wait, lagi gue generate file-nya...');
        await prosesDanKirimRekap(ctx, chatId, choice, param);
        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // 📝 ALUR CEK HARIAN
    // ==========================================
    if (session.step === 'WAITING_FOR_CEK_DATE') {
        const targetDate = text;
        const filteredData = await getDataByDateString(chatId, targetDate);
        const currentSaldo = await db.getSaldo(chatId);

        if (filteredData.length === 0) {
            delete userSessions[chatId];
            return ctx.reply(`Nggak ada pengeluaran tercatat di tanggal ${targetDate} bro.\n💳 Sisa Saldo Saat Ini: Rp${currentSaldo}`, getMainKeyboard());
        }

        let pesan = `📝 *Detail Pengeluaran: ${targetDate}*\n\n`;
        let totalCek = 0;
        filteredData.forEach((row, i) => {
            const catatan = row.deskripsi !== '-' ? `\n   ↳ _Detail: ${row.deskripsi}_` : '';
            pesan += `${i + 1}. ${row.nama_barang} - Rp${row.jumlah}${catatan}\n`;
            totalCek += row.jumlah;
        });
        
        const comment = getSaldoComment(currentSaldo); 
        pesan += `\n🔥 *Pengeluaran Hari Ini: Rp${totalCek}*`;
        pesan += `\n💳 *Sisa Saldo Saat Ini: Rp${currentSaldo}*${comment}`;
        
        delete userSessions[chatId];
        return ctx.reply(pesan, { parse_mode: 'Markdown', ...getMainKeyboard() });
    }

    // ==========================================
    // ⚙️ ALUR EDIT PENGELUARAN (NOMOR URUT UX)
    // ==========================================
    if (session.step === 'WAITING_FOR_EDIT_DATE') {
        const targetDate = text;
        const filteredData = await getDataByDateString(chatId, targetDate);

        if (filteredData.length === 0) {
            delete userSessions[chatId];
            return ctx.reply(`Kosong bro. Nggak ada pengeluaran di tanggal ${targetDate}.`, getMainKeyboard());
        }

        let pesan = `⚙️ *Pilih Nomor Urut yang mau diedit (Tanggal ${targetDate}):*\n\n`;
        filteredData.forEach((row, index) => { pesan += `[No: ${index + 1}] ${row.nama_barang} - Rp${row.jumlah}\n`; });
        pesan += `\nKetik NOMOR urutnya aja (misal: 1):`;

        userSessions[chatId].step = 'WAITING_FOR_EDIT_ID';
        userSessions[chatId].targetDateData = filteredData;
        return ctx.reply(pesan, { parse_mode: 'Markdown', ...getCancelKeyboard() });
    }

    if (session.step === 'WAITING_FOR_EDIT_ID') {
        const targetIndex = parseInt(text, 10) - 1;
        if (isNaN(targetIndex) || targetIndex < 0 || targetIndex >= userSessions[chatId].targetDateData.length) {
            return ctx.reply('Nomornya nggak ada di list tadi anjir. Coba ketik Nomor yang bener:', getCancelKeyboard());
        }

        // Ambil Firestore ID dibalik layar
        userSessions[chatId].targetActionId = userSessions[chatId].targetDateData[targetIndex].id;
        userSessions[chatId].step = 'WAITING_FOR_EDIT_NEW_NAME';
        return ctx.reply('Sip. Sekarang ketik *Nama Barang* yang baru:', { parse_mode: 'Markdown', ...getCancelKeyboard() });
    }

    if (session.step === 'WAITING_FOR_EDIT_NEW_NAME') {
        userSessions[chatId].newEditName = text;
        userSessions[chatId].step = 'WAITING_FOR_EDIT_NEW_AMOUNT';
        return ctx.reply(`Oke, barangnya diganti jadi *${text}*. Sekarang harganya berapa?`, { parse_mode: 'Markdown', ...getCancelKeyboard() });
    }

    if (session.step === 'WAITING_FOR_EDIT_NEW_AMOUNT') {
        const newAmount = parseInt(text, 10);
        if (isNaN(newAmount) || newAmount <= 0) {
            return ctx.reply('Harga harus angka lebih dari 0 anjir, ga boleh minus! Coba masukin lagi:', getCancelKeyboard());
        }

        const targetId = userSessions[chatId].targetActionId;
        const newName = userSessions[chatId].newEditName;

        try {
            await db.updateExpense(targetId, chatId, newName, newAmount);
            const currentSaldo = await db.getSaldo(chatId);
            await ctx.reply(`Beres! Data cloud berhasil di-update.\n💳 Saldo Lo Sekarang: Rp${currentSaldo} ✅`, getMainKeyboard());
        } catch (err) {
            await ctx.reply('Error pas ngubah data.', getMainKeyboard());
        }

        delete userSessions[chatId];
        return;
    }

    // ==========================================
    // 🗑️ ALUR HAPUS PENGELUARAN (NOMOR URUT UX)
    // ==========================================
    if (session.step === 'WAITING_FOR_DELETE_DATE') {
        const targetDate = text;
        const filteredData = await getDataByDateString(chatId, targetDate);

        if (filteredData.length === 0) {
            delete userSessions[chatId];
            return ctx.reply(`Kosong bro. Nggak ada data yang bisa dihapus di tanggal ${targetDate}.`, getMainKeyboard());
        }

        let pesan = `🗑️ *Pilih Nomor Urut yang mau dihapus permanen (Tanggal ${targetDate}):*\n\n`;
        filteredData.forEach((row, index) => { pesan += `[No: ${index + 1}] ${row.nama_barang} - Rp${row.jumlah}\n`; });
        pesan += `\nKetik NOMOR urutnya aja (misal: 1):`;

        userSessions[chatId].step = 'WAITING_FOR_DELETE_ID';
        userSessions[chatId].targetDateData = filteredData;
        return ctx.reply(pesan, { parse_mode: 'Markdown', ...getCancelKeyboard() });
    }

    if (session.step === 'WAITING_FOR_DELETE_ID') {
        const targetIndex = parseInt(text, 10) - 1;
        if (isNaN(targetIndex) || targetIndex < 0 || targetIndex >= userSessions[chatId].targetDateData.length) {
            return ctx.reply('Nomornya nggak ada di list tadi anjir. Coba ketik Nomor yang bener:', getCancelKeyboard());
        }

        const targetId = userSessions[chatId].targetDateData[targetIndex].id;

        try {
            await db.deleteExpense(targetId, chatId);
            const currentSaldo = await db.getSaldo(chatId);
            await ctx.reply(`Beres! Data udah musnah 🗑️\n💳 Uangnya balik, Saldo Lo Sekarang: Rp${currentSaldo}`, getMainKeyboard());
        } catch (err) {
            await ctx.reply('Error pas ngehapus data.', getMainKeyboard());
        }

        delete userSessions[chatId];
        return;
    }
});

bot.launch().then(() => {
    console.log('Bot Telegraf running: FIREBASE CLOUD EDITION READY! Gas kenceng bro!');
}).catch((err) => {
    console.error('Bot gagal jalan nih:', err);
});

process.once('SIGINT', () => bot.stop('SIGINT'));
process.once('SIGTERM', () => bot.stop('SIGTERM'));