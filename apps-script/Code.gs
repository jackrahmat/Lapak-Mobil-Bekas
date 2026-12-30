const SPREADSHEET_ID_PROPERTY = 'LEAD_SPREADSHEET_ID';
const LEADS_SHEET_NAME = 'Leads';
const DASHBOARD_SHEET_NAME = 'Dashboard';
const STATUSES = ['Baru', 'Dihubungi', 'Jadwal Inspeksi', 'Ditawar', 'Deal', 'Tidak Lanjut'];
const HEADERS = [
  'No. Referensi',
  'Waktu Masuk',
  'Status',
  'Nama Penjual',
  'WhatsApp',
  'Model Mobil',
  'Tahun',
  'Varian',
  'Warna',
  'Transmisi',
  'Bahan Bakar',
  'Jarak Tempuh (km)',
  'Harga Harapan',
  'Kondisi',
  'Status Kecelakaan',
  'BPKB & STNK',
  'Status Pajak',
  'Lokasi',
  'Keterangan'
];

function setup() {
  const properties = PropertiesService.getScriptProperties();
  const existingId = properties.getProperty(SPREADSHEET_ID_PROPERTY);
  if (existingId) {
    return SpreadsheetApp.openById(existingId).getUrl();
  }

  const spreadsheet = SpreadsheetApp.create('Lapak Mobil Bekas - Data Penawaran');
  const dashboard = spreadsheet.getSheets()[0];
  dashboard.setName(DASHBOARD_SHEET_NAME);
  const leads = spreadsheet.insertSheet(LEADS_SHEET_NAME);

  leads.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  leads.setFrozenRows(1);
  leads.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#123047')
    .setFontColor('#ffffff');
  leads.getRange(2, 3, leads.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build()
  );
  leads.getRange(1, 1, leads.getMaxRows(), HEADERS.length).createFilter();
  leads.setColumnWidths(1, HEADERS.length, 150);
  leads.setColumnWidth(19, 300);
  leads.getRange(2, 19, leads.getMaxRows() - 1, 1).setWrap(true);

  dashboard.getRange('A1').setValue('Ringkasan Penawaran Mobil');
  dashboard.getRange('A1:B1')
    .merge()
    .setFontSize(16)
    .setFontWeight('bold')
    .setBackground('#123047')
    .setFontColor('#ffffff');
  dashboard.getRange('A3:B3').setValues([['Status', 'Jumlah']])
    .setFontWeight('bold')
    .setBackground('#dce7eb');
  dashboard.getRange(4, 1, STATUSES.length, 1).setValues(STATUSES.map(status => [status]));
  dashboard.getRange(4, 2, STATUSES.length, 1)
    .setFormulas(STATUSES.map((_, index) => [`=COUNTIF(Leads!C:C,A${index + 4})`]));
  dashboard.getRange('A10:B10').setValues([['Total Lead', '']]).setFontWeight('bold');
  dashboard.getRange('B10').setFormula('=COUNTA(Leads!A:A)-1');
  dashboard.setColumnWidth(1, 220);
  dashboard.setColumnWidth(2, 120);

  properties.setProperty(SPREADSHEET_ID_PROPERTY, spreadsheet.getId());
  return spreadsheet.getUrl();
}

function doGet() {
  return renderPage(
    'Endpoint Lapak Mobil Bekas',
    '<p>Endpoint penerimaan penawaran aktif. Data lead hanya dapat dilihat melalui spreadsheet privat pemilik.</p>',
    ''
  );
}

function doPost(event) {
  const parameters = event && event.parameter ? event.parameter : {};
  if (String(parameters.website || '').trim()) {
    return renderPage('Penawaran tidak dapat diproses', '<p>Silakan coba kembali melalui formulir website.</p>', '');
  }

  let lead;
  try {
    lead = validateLead(parameters);
  } catch (error) {
    return renderPage(
      'Periksa data penawaran',
      '<p>' + escapeHtml(error.message) + '</p><p>Perbaiki data pada formulir lalu kirim kembali.</p>',
      ''
    );
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const spreadsheetId = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_ID_PROPERTY);
    if (!spreadsheetId) {
      throw new Error('Jalankan fungsi setup terlebih dahulu sebelum menerima penawaran.');
    }

    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const leads = spreadsheet.getSheetByName(LEADS_SHEET_NAME);
    if (!leads) {
      throw new Error('Sheet Leads tidak ditemukan. Jalankan kembali fungsi setup.');
    }

    const ticketId = createTicketId();
    leads.appendRow([
      ticketId,
      new Date(),
      'Baru',
      safeCell(lead.sellerName),
      safeCell(lead.sellerPhone),
      safeCell(lead.carModel),
      lead.carYear,
      safeCell(lead.carVariant),
      safeCell(lead.carColor),
      safeCell(lead.transmission),
      safeCell(lead.fuel),
      lead.odometer,
      safeCell(lead.askingPrice),
      safeCell(lead.condition),
      safeCell(lead.accident),
      safeCell(lead.documents),
      safeCell(lead.taxStatus),
      safeCell(lead.location),
      safeCell(lead.description)
    ]);

    const whatsappUrl = 'https://wa.me/6281318698663?text=' +
      encodeURIComponent(buildWhatsAppMessage(lead, ticketId));
    return renderPage(
      'Penawaran tersimpan',
      '<p>Data mobil Anda sudah tercatat dengan nomor referensi:</p><p class="ticket">' +
        escapeHtml(ticketId) +
        '</p><p>Lanjutkan ke WhatsApp untuk mengirim penawaran kepada tim Lapak Mobil Bekas.</p>',
      whatsappUrl
    );
  } finally {
    lock.releaseLock();
  }
}

function validateLead(parameters) {
  const field = (name, label, maxLength, required) => {
    const value = String(parameters[name] || '').trim();
    if (required && !value) {
      throw new Error('Mohon lengkapi: ' + label + '.');
    }
    if (value.length > maxLength) {
      throw new Error(label + ' terlalu panjang.');
    }
    return value;
  };

  const sellerName = field('sellerName', 'nama penjual', 100, true);
  const sellerPhone = field('sellerPhone', 'nomor WhatsApp', 30, true);
  if (!/^[0-9+().\-\s]{7,30}$/.test(sellerPhone)) {
    throw new Error('Format nomor WhatsApp tidak valid.');
  }

  const carYear = Number(field('carYear', 'tahun mobil', 4, true));
  if (!Number.isInteger(carYear) || carYear < 1980 || carYear > new Date().getFullYear() + 1) {
    throw new Error('Tahun mobil tidak valid.');
  }

  const odometer = Number(field('odometer', 'jarak tempuh', 10, true));
  if (!Number.isSafeInteger(odometer) || odometer < 0 || odometer > 10000000) {
    throw new Error('Jarak tempuh tidak valid.');
  }

  return {
    sellerName: sellerName,
    sellerPhone: sellerPhone,
    carModel: field('carModel', 'model mobil', 100, true),
    carYear: carYear,
    carVariant: field('carVariant', 'varian mobil', 100, false),
    carColor: field('carColor', 'warna mobil', 60, false),
    transmission: field('transmission', 'transmisi', 30, true),
    fuel: field('fuel', 'bahan bakar', 30, false),
    odometer: odometer,
    askingPrice: field('askingPrice', 'harga harapan', 40, false),
    condition: field('condition', 'kondisi mobil', 60, true),
    accident: field('accident', 'status kecelakaan', 60, false),
    documents: field('documents', 'status dokumen', 60, false),
    taxStatus: field('taxStatus', 'status pajak', 60, false),
    location: field('location', 'lokasi mobil', 200, true),
    description: field('description', 'keterangan tambahan', 1000, false)
  };
}

function createTicketId() {
  const date = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
  const properties = PropertiesService.getScriptProperties();
  const key = 'LAST_TICKET_' + date;
  const nextNumber = Number(properties.getProperty(key) || '0') + 1;
  properties.setProperty(key, String(nextNumber));
  return 'LMB-' + date + '-' + String(nextNumber).padStart(4, '0');
}

function buildWhatsAppMessage(lead, ticketId) {
  return [
    'Halo Lapak Mobil Bekas, saya ingin menawarkan mobil.',
    '',
    'No. Referensi: ' + ticketId,
    '',
    'DATA PENJUAL',
    'Nama: ' + lead.sellerName,
    'Nomor WhatsApp: ' + lead.sellerPhone,
    'Lokasi mobil: ' + lead.location,
    '',
    'DATA MOBIL',
    'Model: ' + lead.carModel,
    'Tahun: ' + lead.carYear,
    'Varian: ' + (lead.carVariant || '-'),
    'Warna: ' + (lead.carColor || '-'),
    'Transmisi: ' + lead.transmission,
    'Bahan bakar: ' + (lead.fuel || '-'),
    'Jarak tempuh: ' + lead.odometer + ' km',
    'Harga harapan: ' + (lead.askingPrice || '-'),
    'Kondisi: ' + lead.condition,
    'Status kecelakaan: ' + (lead.accident || '-'),
    'BPKB & STNK: ' + (lead.documents || '-'),
    'Status pajak: ' + (lead.taxStatus || '-'),
    '',
    'KETERANGAN:',
    lead.description || '-'
  ].join('\n');
}

function safeCell(value) {
  const text = String(value || '');
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function renderPage(title, body, actionUrl) {
  const action = actionUrl
    ? '<a class="button" href="' + escapeHtml(actionUrl) + '" target="_top" rel="noopener noreferrer">Lanjutkan ke WhatsApp</a>'
    : '';
  return HtmlService.createHtmlOutput(
    '<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<title>' + escapeHtml(title) + '</title><style>' +
      'body{margin:0;padding:32px 18px;background:#f4f7f8;color:#172b3a;font:16px/1.5 Arial,sans-serif}' +
      '.card{max-width:560px;margin:8vh auto;padding:30px;border:1px solid #dce7eb;border-radius:16px;background:#fff;box-shadow:0 12px 32px #12304714}' +
      'h1{margin-top:0;color:#102a3e;font-size:26px}.ticket{font-size:22px;font-weight:800;color:#116a47}' +
      '.button{display:inline-block;margin-top:10px;padding:12px 18px;border-radius:9px;background:#16885a;color:#fff;text-decoration:none;font-weight:700}' +
      '</style></head><body><main class="card"><h1>' + escapeHtml(title) + '</h1>' + body + action + '</main></body></html>'
  ).setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
