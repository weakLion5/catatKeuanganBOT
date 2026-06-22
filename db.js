const { initializeApp, cert } = require('firebase-admin/app');
const { getFirestore, FieldValue } = require('firebase-admin/firestore');
const serviceAccount = require('./firebase-key.json'); // Pastiin nama filenya bener ya!

initializeApp({
  credential: cert(serviceAccount)
});

const db = getFirestore();

// Helper Waktu Lokal (WIB) biar tanggal di cloud ga ngaco
const getLocalTime = () => {
    const d = new Date();
    const utc = d.getTime() + (d.getTimezoneOffset() * 60000);
    const wib = new Date(utc + (3600000 * 7)); // GMT+7
    const pad = (n) => String(n).padStart(2, '0');
    return `${wib.getFullYear()}-${pad(wib.getMonth()+1)}-${pad(wib.getDate())} ${pad(wib.getHours())}:${pad(wib.getMinutes())}:${pad(wib.getSeconds())}`;
};

const addExpense = async (chat_id, nama_barang, jumlah, deskripsi) => {
    const docRef = await db.collection('pengeluaran').add({
        chat_id: chat_id.toString(),
        nama_barang,
        jumlah,
        deskripsi,
        tanggal: getLocalTime(),
        timestamp: FieldValue.serverTimestamp() // Pake versi modular terbaru
    });
    return docRef.id;
};

const getAllExpenses = async (chat_id) => {
    const snapshot = await db.collection('pengeluaran').where('chat_id', '==', chat_id.toString()).get();
    let data = [];
    snapshot.forEach(doc => {
        data.push({ id: doc.id, ...doc.data() });
    });
    // Sorting manual di memori biar ga kena error index Firestore
    data.sort((a, b) => a.tanggal.localeCompare(b.tanggal));
    return data;
};

const updateExpense = async (id, chat_id, nama_barang, jumlah) => {
    await db.collection('pengeluaran').doc(id).update({
        nama_barang,
        jumlah
    });
    return true;
};

const deleteExpense = async (id, chat_id) => {
    await db.collection('pengeluaran').doc(id).delete();
    return true;
};

const addPemasukan = async (chat_id, jumlah, deskripsi) => {
    const docRef = await db.collection('pemasukan').add({
        chat_id: chat_id.toString(),
        jumlah,
        deskripsi,
        tanggal: getLocalTime(),
        timestamp: FieldValue.serverTimestamp() // Pake versi modular terbaru
    });
    return docRef.id;
};

const getSaldo = async (chat_id) => {
    let totalMasuk = 0;
    let totalKeluar = 0;

    const snapMasuk = await db.collection('pemasukan').where('chat_id', '==', chat_id.toString()).get();
    snapMasuk.forEach(doc => totalMasuk += doc.data().jumlah);

    const snapKeluar = await db.collection('pengeluaran').where('chat_id', '==', chat_id.toString()).get();
    snapKeluar.forEach(doc => totalKeluar += doc.data().jumlah);

    return totalMasuk - totalKeluar;
};

const resetUserData = async (chat_id) => {
    const batch = db.batch();
    
    const snapPengeluaran = await db.collection('pengeluaran').where('chat_id', '==', chat_id.toString()).get();
    snapPengeluaran.forEach(doc => batch.delete(doc.ref));

    const snapPemasukan = await db.collection('pemasukan').where('chat_id', '==', chat_id.toString()).get();
    snapPemasukan.forEach(doc => batch.delete(doc.ref));

    await batch.commit();
    return true;
};

module.exports = { 
    addExpense, getAllExpenses, updateExpense, deleteExpense, 
    addPemasukan, getSaldo, resetUserData
};