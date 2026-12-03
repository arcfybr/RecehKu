const SHEET_TRANSAKSI = "Transaksi";
const SHEET_USERS = "Users";

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('RecehKu - Catatan Keuangan Pribadi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function hashPassword(password) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password);
  let txtHash = "";
  for (let i = 0; i < rawHash.length; i++) {
    let hashVal = rawHash[i];
    if (hashVal < 0) hashVal += 256;
    if (hashVal.toString(16).length === 1) txtHash += '0';
    txtHash += hashVal.toString(16);
  }
  return txtHash;
}

function siapkanDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let sheetUsers = ss.getSheetByName(SHEET_USERS);
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet(SHEET_USERS);
    sheetUsers.getRange("A1:E1").setValues([["Username", "Email", "Password Hash", "Kode Reset", "Waktu Kadaluarsa"]]);
    sheetUsers.getRange("A1:E1").setFontWeight("bold").setBackground("#e5e7eb");
    sheetUsers.setFrozenRows(1);
  }

  let sheetTx = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sheetTx) {
    sheetTx = ss.insertSheet(SHEET_TRANSAKSI);
    sheetTx.getRange("A1:E1").setValues([["Username", "Tanggal & Waktu", "Jenis", "Nominal", "Keterangan"]]);
    sheetTx.getRange("A1:E1").setFontWeight("bold").setBackground("#f3f4f6");
    sheetTx.getRange("D2:D").setNumberFormat("#,##0");
    sheetTx.setFrozenRows(1);
  }

  return { sheetUsers, sheetTx };
}

// ================= FITUR AUTENTIKASI & PROFIL =================

function daftarAkun(username, email, password) {
  username = username.replace(/^@+/, "").trim().toLowerCase();
  email = email.trim().toLowerCase();

  if (!username || !email || !password) {
    return { status: "error", pesan: "Semua kolom wajib diisi." };
  }
  if (username.includes(" ")) {
    return { status: "error", pesan: "Username tidak boleh mengandung spasi." };
  }
  if (password.length < 6) {
    return { status: "error", pesan: "Password minimal 6 karakter." };
  }

  const { sheetUsers } = siapkanDatabase();
  const lastRow = sheetUsers.getLastRow();

  if (lastRow > 1) {
    const users = sheetUsers.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < users.length; i++) {
      if (users[i][0].toString().toLowerCase() === username) {
        return { status: "error", pesan: "Username sudah dipakai orang lain." };
      }
      if (users[i][1].toString().toLowerCase() === email) {
        return { status: "error", pesan: "Email sudah terdaftar." };
      }
    }
  }

  const passHash = hashPassword(password);
  sheetUsers.appendRow([username, email, passHash, "", ""]);
  SpreadsheetApp.flush();

  return { status: "sukses", pesan: "Pendaftaran berhasil! Silakan login." };
}

function loginUser(username, password) {
  username = username.replace(/^@+/, "").trim().toLowerCase();
  const { sheetUsers } = siapkanDatabase();
  const lastRow = sheetUsers.getLastRow();

  if (lastRow <= 1) {
    return { status: "error", pesan: "Akun tidak ditemukan. Silakan daftar dulu." };
  }

  const users = sheetUsers.getRange(2, 1, lastRow - 1, 3).getValues();
  const inputHash = hashPassword(password);

  for (let i = 0; i < users.length; i++) {
    if (users[i][0].toString().toLowerCase() === username) {
      if (users[i][2] === inputHash) {
        return ambilDataUser(username);
      } else {
        return { status: "error", pesan: "Password salah." };
      }
    }
  }

  return { status: "error", pesan: "Username tidak ditemukan." };
}

function ubahProfil(usernameLama, usernameBaru, passwordLama, passwordBaru) {
  usernameLama = usernameLama.replace(/^@+/, "").trim().toLowerCase();
  usernameBaru = usernameBaru.replace(/^@+/, "").trim().toLowerCase();

  if (!usernameBaru) {
    return { status: "error", pesan: "Username baru tidak boleh kosong." };
  }
  if (usernameBaru.includes(" ")) {
    return { status: "error", pesan: "Username tidak boleh mengandung spasi." };
  }

  const { sheetUsers, sheetTx } = siapkanDatabase();
  const lastRowUsers = sheetUsers.getLastRow();
  if (lastRowUsers <= 1) {
    return { status: "error", pesan: "Database pengguna kosong." };
  }

  const users = sheetUsers.getRange(2, 1, lastRowUsers - 1, 3).getValues();
  let indexUser = -1;

  for (let i = 0; i < users.length; i++) {
    const u = users[i][0].toString().toLowerCase();
    if (u === usernameLama) {
      indexUser = i;
    } else if (u === usernameBaru) {
      return { status: "error", pesan: "Username sudah digunakan akun lain." };
    }
  }

  if (indexUser === -1) {
    return { status: "error", pesan: "Akun tidak ditemukan." };
  }

  if (passwordBaru && passwordBaru.trim() !== "") {
    if (!passwordLama) {
      return { status: "error", pesan: "Masukkan password lama untuk mengganti password." };
    }
    if (users[indexUser][2] !== hashPassword(passwordLama)) {
      return { status: "error", pesan: "Password lama salah." };
    }
    if (passwordBaru.length < 6) {
      return { status: "error", pesan: "Password baru minimal 6 karakter." };
    }
    sheetUsers.getRange(indexUser + 2, 3).setValue(hashPassword(passwordBaru));
  }

  if (usernameBaru !== usernameLama) {
    sheetUsers.getRange(indexUser + 2, 1).setValue(usernameBaru);

    const lastRowTx = sheetTx.getLastRow();
    if (lastRowTx > 1) {
      const txUsers = sheetTx.getRange(2, 1, lastRowTx - 1, 1).getValues();
      let adaPerubahanTx = false;
      for (let j = 0; j < txUsers.length; j++) {
        if (txUsers[j][0].toString().toLowerCase() === usernameLama) {
          txUsers[j][0] = usernameBaru;
          adaPerubahanTx = true;
        }
      }
      if (adaPerubahanTx) {
        sheetTx.getRange(2, 1, lastRowTx - 1, 1).setValues(txUsers);
      }
    }
  }

  SpreadsheetApp.flush();
  const dataTerbaru = ambilDataUser(usernameBaru);
  dataTerbaru.pesan = "Profil berhasil diperbarui!";
  return dataTerbaru;
}

function kirimKodeReset(email) {
  if (!email) {
    return { status: "error", pesan: "Email tidak boleh kosong." };
  }

  email = email.trim().toLowerCase();
  const { sheetUsers } = siapkanDatabase();
  const lastRow = sheetUsers.getLastRow();

  if (lastRow <= 1) {
    return { status: "error", pesan: "Email tidak terdaftar." };
  }

  const users = sheetUsers.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = 0; i < users.length; i++) {
    if (users[i][1].toString().toLowerCase() === email) {
      const kodeOtp = Math.floor(100000 + Math.random() * 900000).toString();
      const kadaluarsa = new Date().getTime() + (15 * 60 * 1000);

      sheetUsers.getRange(i + 2, 4).setValue(kodeOtp);
      sheetUsers.getRange(i + 2, 5).setValue(kadaluarsa);
      SpreadsheetApp.flush();

      try {
        MailApp.sendEmail({
          to: email,
          subject: "Kode Reset Password - RecehKu",
          body: `Halo ${users[i][0]},\n\nKode reset password akun RecehKu Anda adalah: ${kodeOtp}\n\nKode ini berlaku selama 15 menit. Abaikan email ini jika Anda tidak meminta reset password.`
        });
        return { status: "sukses", pesan: "Kode OTP telah dikirim ke email Anda." };
      } catch (e) {
        return { status: "error", pesan: "Gagal mengirim email: " + e.message };
      }
    }
  }

  return { status: "error", pesan: "Email tidak ditemukan di sistem." };
}

function prosesResetPassword(email, kodeOtp, passwordBaru) {
  if (!email) {
    return { status: "error", pesan: "Email tidak valid." };
  }
  email = email.trim().toLowerCase();
  if (passwordBaru.length < 6) {
    return { status: "error", pesan: "Password baru minimal 6 karakter." };
  }

  const { sheetUsers } = siapkanDatabase();
  const lastRow = sheetUsers.getLastRow();

  if (lastRow > 1) {
    const users = sheetUsers.getRange(2, 1, lastRow - 1, 5).getValues();
    const sekarang = new Date().getTime();

    for (let i = 0; i < users.length; i++) {
      if (users[i][1].toString().toLowerCase() === email) {
        const kodeTersimpan = users[i][3].toString();
        const waktuExp = Number(users[i][4]);

        if (!kodeTersimpan || kodeTersimpan !== kodeOtp.trim()) {
          return { status: "error", pesan: "Kode OTP salah." };
        }
        if (sekarang > waktuExp) {
          return { status: "error", pesan: "Kode OTP sudah kadaluarsa. Minta kode baru." };
        }

        const newHash = hashPassword(passwordBaru);
        sheetUsers.getRange(i + 2, 3).setValue(newHash);
        sheetUsers.getRange(i + 2, 4, 1, 2).setValues([["", ""]]);
        SpreadsheetApp.flush();

        return { status: "sukses", pesan: "Password berhasil diubah! Silakan login." };
      }
    }
  }

  return { status: "error", pesan: "Data tidak valid." };
}

// ================= FITUR TRANSAKSI PER USER =================

function ambilDataUser(username) {
  const { sheetTx } = siapkanDatabase();
  const lastRow = sheetTx.getLastRow();

  let totalMasuk = 0;
  let totalKeluar = 0;
  let transaksiUser = [];

  if (lastRow > 1) {
    const allData = sheetTx.getRange(2, 1, lastRow - 1, 5).getValues();

    allData.forEach(row => {
      if (row[0].toString().toLowerCase() === username) {
        const jenis = row[2];
        const nominal = Number(row[3]) || 0;

        if (jenis === "Pemasukan") {
          totalMasuk += nominal;
        } else if (jenis === "Pengeluaran") {
          totalKeluar += nominal;
        }

        transaksiUser.push(row);
      }
    });
  }

  const recentData = transaksiUser.slice(-100);
  const riwayat = recentData.map(row => {
    const isDateObj = row[1] instanceof Date;
    return {
      timestamp: isDateObj ? row[1].getTime() : new Date(row[1]).getTime(),
      tanggal: isDateObj 
        ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), "dd MMM yyyy, HH:mm") 
        : String(row[1]),
      jenis: row[2],
      nominal: Number(row[3]),
      keterangan: row[4]
    };
  }).reverse();

  const saldoAkhir = totalMasuk - totalKeluar;

  return {
    status: "sukses",
    username: username,
    ringkasan: {
      masuk: totalMasuk,
      keluar: totalKeluar,
      saldo: saldoAkhir
    },
    riwayat: riwayat
  };
}

function simpanTransaksi(username, jenis, nominal, keterangan) {
  username = username.trim().toLowerCase();
  if (!username) {
    return { status: "error", pesan: "Sesi tidak valid. Silakan login ulang." };
  }

  const nilaiNominal = Number(nominal);
  if (!nilaiNominal || nilaiNominal <= 0) {
    return { status: "error", pesan: "Nominal harus lebih dari 0." };
  }

  const ketFinal = (keterangan && keterangan.trim() !== "") ? keterangan.trim() : jenis;

  const { sheetTx } = siapkanDatabase();
  const waktuSekarang = new Date();

  sheetTx.appendRow([username, waktuSekarang, jenis, nilaiNominal, ketFinal]);
  SpreadsheetApp.flush();

  return ambilDataUser(username);
}

function hapusTransaksi(username, tanggal, jenis, nominal, keterangan) {
  username = username.trim().toLowerCase();
  const { sheetTx } = siapkanDatabase();
  const lastRow = sheetTx.getLastRow();

  if (lastRow <= 1) {
    return { status: "error", pesan: "Tidak ada data transaksi." };
  }

  const allData = sheetTx.getRange(2, 1, lastRow - 1, 5).getValues();
  
  for (let i = 0; i < allData.length; i++) {
    const row = allData[i];
    const rowUser = row[0].toString().toLowerCase();
    const rowTgl = row[1] instanceof Date 
      ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), "dd MMM yyyy, HH:mm") 
      : String(row[1]);
    const rowJenis = row[2];
    const rowNominal = Number(row[3]);
    const rowKet = row[4];

    if (rowUser === username && rowTgl === tanggal && rowJenis === jenis && rowNominal === Number(nominal) && rowKet === keterangan) {
      sheetTx.deleteRow(i + 2);
      SpreadsheetApp.flush();
      return ambilDataUser(username);
    }
  }

  return { status: "error", pesan: "Transaksi tidak ditemukan di database." };
}