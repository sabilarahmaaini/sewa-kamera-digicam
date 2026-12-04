

/** LENSA NOSTALGIA - GOOGLE APPS SCRIPT **/

const ADMIN_WHATSAPP = '6285725648570';
const NAMA_SHEET = 'Pesanan';

const HEADER_PESANAN = [
  'Timestamp',
  'Nama',
  'Telepon',
  'Email',
  'Kamera',
  'Paket',
  'Tanggal Mulai',
  'Durasi',
  'Total Biaya',
  'Metode Pembayaran',
  'Status Pesanan',
  'Order ID',
  'Transaction ID',
  'Payment URL',
  'Status Pembayaran'
];

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Lensa Nostalgia - Rental Kamera Digicam')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(namaFile) {
  return HtmlService.createHtmlOutputFromFile(namaFile).getContent();
}

function getOrderSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NAMA_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(NAMA_SHEET);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADER_PESANAN.length)
      .setValues([HEADER_PESANAN]);
    sheet.getRange(1, 1, 1, HEADER_PESANAN.length)
      .setFontWeight('bold');
  } else {
    // Menambahkan header baru tanpa menggeser kolom lama.
    const jumlahKolom = Math.max(
      sheet.getLastColumn(),
      HEADER_PESANAN.length
    );

    const headerLama = sheet.getRange(1, 1, 1, jumlahKolom)
      .getValues()[0];

    HEADER_PESANAN.forEach(function(header, index) {
      if (!headerLama[index]) {
        sheet.getRange(1, index + 1).setValue(header);
      }
    });
  }

  return sheet;
}

function simpanPesanan(data) {
  if (!data) {
    throw new Error('Data pesanan tidak ditemukan.');
  }

  const nama = String(data.nama || '').trim();
  const telepon = String(data.telepon || '').replace(/\D/g, '');
  const email = String(data.email || '').trim();
  const kamera = String(data.kamera || '').trim();
  const paket = String(data.paket || '').trim();
  const tanggalMulai = String(data.tanggalMulai || '').trim();
  const durasi = Number(data.durasi);
  const metodePembayaran = String(data.metodePembayaran || '').trim();

  if (
    !nama || !telepon || !email || !kamera ||
    !paket || !tanggalMulai || !data.durasi ||
    !metodePembayaran
  ) {
    throw new Error('Semua kolom wajib diisi.');
  }

  if (nama.length < 3) {
    throw new Error('Nama minimal 3 karakter.');
  }

  if (!/^[0-9]{10,13}$/.test(telepon)) {
    throw new Error('Nomor WhatsApp harus 10–13 digit angka.');
  }

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('Format email tidak valid.');
  }

  const tanggalSewa = new Date(tanggalMulai + 'T00:00:00');
  const hariIni = new Date();
  hariIni.setHours(0, 0, 0, 0);

  if (isNaN(tanggalSewa.getTime()) || tanggalSewa < hariIni) {
    throw new Error('Tanggal sewa tidak boleh tanggal lampau.');
  }

  if (!Number.isInteger(durasi) || durasi < 1 || durasi > 14) {
    throw new Error('Durasi harus 1 sampai 14 hari.');
  }

  const daftarKamera = {
    'Sony Cyber-shot DSC-W830': 65000,
    'Canon IXUS 185 Vintage': 70000,
    'Fujifilm FinePix JZ250': 60000,
    'Nikon Coolpix S3700': 75000
  };

  const hargaKamera = daftarKamera[kamera];

  if (!hargaKamera) {
    throw new Error('Pilihan kamera tidak terdaftar.');
  }

  const daftarPaket = [
    'Unit Only',
    'Fullset + Memory & Card Reader'
  ];

  if (!daftarPaket.includes(paket)) {
    throw new Error('Paket penyewaan tidak valid.');
  }

  const daftarMetode = ['Cash', 'QRIS (Simulasi)'];

  if (!daftarMetode.includes(metodePembayaran)) {
    throw new Error('Metode pembayaran tidak valid.');
  }

  const biayaPaket =
    paket === 'Fullset + Memory & Card Reader' ? 15000 : 0;

  const total = (hargaKamera * durasi) + biayaPaket;

  const orderId = 'LN-' +
    Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'yyyyMMdd-HHmmss'
    ) + '-' + Math.floor(100 + Math.random() * 900);

  const statusPesanan = 'Menunggu konfirmasi admin';
  const statusPembayaran = 'Menunggu konfirmasi admin';

  const sheet = getOrderSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    sheet.appendRow([
      new Date(),
      nama,
      "'" + telepon,
      email,
      kamera,
      paket,
      tanggalMulai,
      durasi,
      total,
      metodePembayaran,
      statusPesanan,
      orderId,
      '',
      '',
      statusPembayaran
    ]);
  } finally {
    lock.releaseLock();
  }

  const formatRupiah = function(angka) {
    return 'Rp' + Number(angka).toLocaleString('id-ID');
  };

  const pesanWA = [
    'Halo Admin Lensa Nostalgia, saya ingin konfirmasi pesanan kamera.',
    '',
    'ID Pesanan: ' + orderId,
    'Nama: ' + nama,
    'WhatsApp: ' + telepon,
    'Email: ' + email,
    'Kamera: ' + kamera,
    'Paket: ' + paket,
    'Tanggal mulai: ' + tanggalMulai,
    'Durasi: ' + durasi + ' hari',
    'Metode pembayaran: ' + metodePembayaran,
    'Total biaya: ' + formatRupiah(total),
    'Status pesanan: ' + statusPesanan,
    'Status pembayaran: ' + statusPembayaran,
    '',
    'Mohon konfirmasi ketersediaan kamera dan instruksi pembayaran.',
    'Terima kasih.'
  ].join('\n');

  const whatsappUrl =
    'https://wa.me/' + ADMIN_WHATSAPP +
    '?text=' + encodeURIComponent(pesanWA);

  return {
    ok: true,
    orderId: orderId,
    total: total,
    metodePembayaran: metodePembayaran,
    statusPesanan: statusPesanan,
    statusPembayaran: statusPembayaran,
    whatsappUrl: whatsappUrl,
    tanggalMulai: tanggalMulai,
    durasi: durasi,
    kamera: kamera,
    paket: paket,
    nama: nama,
    telepon: telepon,
    email: email,
    hargaKamera: hargaKamera,
    biayaPaket: biayaPaket
  };
}





