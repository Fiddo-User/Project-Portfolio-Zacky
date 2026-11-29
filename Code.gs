/**
 * ============================================================================
 * GOOGLE APPS SCRIPT BACKEND — CREATIVE PORTFOLIO M MUZACKY RISWANDA
 * ============================================================================
 * Membaca data secara dinamis (real-time) dari 8 sheet Spreadsheet:
 * 1. Profil & Tentang   2. Pengalaman          3. Lisensi & Sertifikasi
 * 4. Sukarelawan        5. Penghargaan         6. Organisasi
 * 7. Aktivitas          8. Pendidikan
 * ============================================================================
 */

const SPREADSHEET_ID = "1fg9IY08oKVGDZGivMa22LVUTs_WRkDI6mWeVfberpgo";

/**
 * KONFIGURASI FOTO (Opsional: ganti ID/URL jika ingin memakai file dari Google Drive Anda)
 * Tip Google Drive: Upload foto ke Drive -> Bagikan "Siapa saja yang memiliki link"
 * lalu gunakan format: https://lh3.googleusercontent.com/d/FILE_ID_ANDA
 */
const IMAGE_CONFIG = {
  // Biarkan kosong ("") untuk memakai foto cutout jas transparan & 12 foto GSA bawaan di Index.html.
  // Isi URL baru (misal https://lh3.googleusercontent.com/d/FILE_ID) HANYA jika ingin mengganti foto.
  portraitUrl: "",
  collageUrls: []
};

/**
 * Entry point Web App Google Apps Script
 */
function doGet() {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Creative Portfolio — M Muzacky Riswanda")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper untuk menyertakan file HTML terpisah (seperti bahasa.html) ke dalam Index.html
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Membuka Spreadsheet (otomatis mendeteksi container-bound atau menggunakan SPREADSHEET_ID)
 */
function getTargetSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * Format nilai tanggal dari sel Spreadsheet menjadi "Mon YYYY" (misal: "Jun 2026")
 */
function formatCellDate_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    return months[val.getMonth()] + " " + val.getFullYear();
  }
  return String(val || "").trim();
}

/**
 * Klasifikasi kategori pengalaman secara otomatis untuk tombol filter
 */
function classifyExperience_(org, role) {
  const s = (org + " " + role).toLowerCase();
  if (s.indexOf("google") !== -1) return "google";
  if (s.indexOf("dicoding") !== -1 || s.indexOf("myskill") !== -1 || s.indexOf("ambassador") !== -1) return "community";
  if (s.indexOf("mocca") !== -1 || s.indexOf("3d") !== -1 || s.indexOf("render") !== -1) return "studio";
  return "tech";
}

/**
 * Mengambil seluruh data dari 8 sheet secara live untuk frontend Index.html
 */
function getPortfolioData() {
  const ss = getTargetSpreadsheet_();
  const sheetUrl = ss.getUrl();

  // 1. Profil & Tentang
  const profileSheet = ss.getSheetByName("Profil & Tentang");
  const profileMap = {};
  let aboutRaw = "";
  if (profileSheet) {
    const rows = profileSheet.getDataRange().getValues();
    for (let i = 0; i < rows.length; i++) {
      const k = String(rows[i][0] || "").trim();
      const v = String(rows[i][1] || "").trim();
      if (k && v) profileMap[k] = v;
      if (k.length > 120 && !v) aboutRaw = k;
    }
  }

  // 2. Pengalaman
  const expSheet = ss.getSheetByName("Pengalaman");
  const experiences = [];
  if (expSheet) {
    const rows = expSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const org = String(rows[i][0] || "").trim();
      const role = String(rows[i][1] || "").trim();
      if (!org && !role) continue;
      experiences.push({
        id: String(experiences.length + 1).padStart(2, "0"),
        cat: classifyExperience_(org, role),
        org: org,
        role: role,
        date: String(rows[i][2] || "").trim(),
        loc: String(rows[i][3] || "-").trim(),
        desc: String(rows[i][4] || "-").trim()
      });
    }
  }

  // 3. Lisensi & Sertifikasi
  const certSheet = ss.getSheetByName("Lisensi & Sertifikasi");
  const certifications = [];
  if (certSheet) {
    const rows = certSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const name = String(rows[i][0] || "").trim();
      if (!name) continue;
      certifications.push({
        name: name,
        issuer: String(rows[i][1] || "").trim(),
        issued: formatCellDate_(rows[i][2]),
        expires: formatCellDate_(rows[i][3]),
        credId: String(rows[i][4] || "-").trim()
      });
    }
  }

  // 4. Pendidikan
  const eduSheet = ss.getSheetByName("Pendidikan");
  const education = [];
  if (eduSheet) {
    const rows = eduSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const inst = String(rows[i][0] || "").trim();
      if (!inst) continue;
      education.push({
        institution: inst,
        degree: String(rows[i][1] || "").trim(),
        gpa: String(rows[i][2] || "-").trim(),
        period: String(rows[i][3] || "").trim()
      });
    }
  }

  // 5. Sukarelawan
  const volSheet = ss.getSheetByName("Sukarelawan");
  let volunteering = null;
  if (volSheet) {
    const rows = volSheet.getDataRange().getValues();
    if (rows.length > 1) {
      volunteering = {
        role: String(rows[1][0] || "").trim(),
        org: String(rows[1][1] || "").trim(),
        period: String(rows[1][2] || "").trim(),
        cause: String(rows[1][3] || "").trim(),
        desc: String(rows[1][4] || "").trim()
      };
    }
  }

  // 6. Penghargaan
  const awardSheet = ss.getSheetByName("Penghargaan");
  const awards = [];
  if (awardSheet) {
    const rows = awardSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const title = String(rows[i][0] || "").trim();
      if (!title) continue;
      const dt = formatCellDate_(rows[i][2]);
      const yrMatch = dt.match(/\d{4}/);
      awards.push({
        year: yrMatch ? yrMatch[0] : "2026",
        date: dt,
        title: title,
        issuer: String(rows[i][1] || "").trim(),
        desc: String(rows[i][3] || "-").trim()
      });
    }
  }

  // 7. Organisasi
  const orgSheet = ss.getSheetByName("Organisasi");
  const orgs = [];
  if (orgSheet) {
    const rows = orgSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const name = String(rows[i][0] || "").trim();
      if (!name) continue;
      const period = String(rows[i][2] || "").trim();
      const yrMatches = period.match(/\d{4}/g);
      orgs.push({
        year: yrMatches ? yrMatches[yrMatches.length - 1] : "2025",
        period: period,
        name: name,
        role: String(rows[i][1] || "").trim(),
        desc: String(rows[i][3] || "-").trim()
      });
    }
  }

  // 8. Aktivitas
  const actSheet = ss.getSheetByName("Aktivitas");
  const activities = [];
  if (actSheet) {
    const rows = actSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const content = String(rows[i][1] || "").trim();
      if (!content) continue;
      activities.push({
        type: String(rows[i][0] || "Postingan").trim(),
        content: content,
        time: String(rows[i][2] || "").trim(),
        followers: String(rows[i][3] || "").trim()
      });
    }
  }

  const totalEntries =
    experiences.length + certifications.length + education.length +
    (volunteering ? 1 : 0) + awards.length + orgs.length + activities.length;

  return {
    sheetUrl: sheetUrl,
    images: IMAGE_CONFIG,
    profile: {
      name: profileMap["Nama Lengkap"] || "M Muzacky Riswanda",
      headline: profileMap["Headline"] || "",
      location: profileMap["Lokasi"] || "Pandaan, East Java, Indonesia",
      followers: (profileMap["Pengikut"] || "690").replace(/\D+/g, "") || "690",
      connections: (profileMap["Koneksi"] || "500+").split(" ")[0] || "500+",
      educationMain: profileMap["Pendidikan Utama"] || "Universitas Yudharta Pasuruan",
      linkedinUrl: profileMap["URL Profil"] || "https://id.linkedin.com/in/m-muzacky-riswanda-689181269",
      aboutRaw: aboutRaw
    },
    counts: {
      total: totalEntries,
      experiences: experiences.length,
      certifications: certifications.length
    },
    experiences: experiences,
    certifications: certifications,
    education: education,
    volunteering: volunteering,
    awards: awards,
    orgs: orgs,
    activities: activities
  };
}
