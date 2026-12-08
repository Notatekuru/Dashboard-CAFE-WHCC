/* Microsoft Graph Excel Online integration for Dashboard CAFE WHCC.
 * Delegated Microsoft sign-in; no Microsoft password or client secret is stored here.
 */
(() => {
  const $ = id => document.getElementById(id);
  const scopes = ["User.Read", "Files.ReadWrite"];
  let app = null, appClientId = null, account = null, selectedFile = null, selectedSheet = null;
  let cloudSyncing = false, cloudDirty = false, pushTimer = null, pollTimer = null;

  const status = (message, error = false) => {
    const el = $("msStatus");
    if (!el) return;
    el.textContent = message;
    el.style.color = error ? "#b42318" : "#36546a";
  };
  const clientId = () => $("msClientId").value.trim() || localStorage.getItem("whcc_ms_client_id") || "";

  async function initialize() {
    const id = clientId();
    if (!id) throw new Error("Masukkan Microsoft Application (client) ID terlebih dahulu.");
    if (!window.msal || !window.msal.PublicClientApplication)
      throw new Error("Komponen Microsoft sign-in belum termuat. Muat ulang halaman dan periksa koneksi internet.");
    if (!app || appClientId !== id) {
      app = new msal.PublicClientApplication({
        auth: { clientId: id, authority: "https://login.microsoftonline.com/common", redirectUri: location.origin },
        cache: { cacheLocation: "localStorage", storeAuthStateInCookie: false }
      });
      appClientId = id;
      await app.initialize();
      const redirectResult = await app.handleRedirectPromise();
      account = redirectResult?.account || app.getActiveAccount() || app.getAllAccounts()[0] || null;
      if (account) app.setActiveAccount(account);
    }
    return app;
  }

  async function ensureAccount() {
    const client = await initialize();
    if (!account) account = client.getActiveAccount() || client.getAllAccounts()[0] || null;
    if (!account) {
      const login = await client.loginPopup({ scopes });
      account = login.account;
      client.setActiveAccount(account);
    }
    return account;
  }

  async function token() {
    const client = await initialize();
    const user = await ensureAccount();
    try {
      return (await client.acquireTokenSilent({ scopes, account: user })).accessToken;
    } catch (error) {
      if (error instanceof msal.InteractionRequiredAuthError || error.errorCode === "interaction_required") {
        return (await client.acquireTokenPopup({ scopes, account: user })).accessToken;
      }
      throw error;
    }
  }

  async function graph(path, options = {}) {
    const accessToken = await token();
    const response = await fetch("https://graph.microsoft.com/v1.0" + path, {
      ...options,
      headers: { Authorization: "Bearer " + accessToken, "Content-Type": "application/json", ...(options.headers || {}) }
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) {
      const detail = body?.error?.message || response.statusText || "Permintaan Microsoft Graph gagal";
      throw new Error("Microsoft Graph " + response.status + ": " + detail);
    }
    return body;
  }

  function safeText(value) {
    return String(value ?? "").replace(/[&<>"']/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }[c]));
  }

  async function connect() {
    const id = $("msClientId").value.trim();
    if (!id) throw new Error("Masukkan Application (client) ID dari Microsoft Entra.");
    localStorage.setItem("whcc_ms_client_id", id);
    const user = await ensureAccount();
    status("Terhubung sebagai " + (user.username || user.name) + ". Cari file Excel di OneDrive.");
  }

  async function findFiles() {
    await ensureAccount();
    const term = $("msFileSearch").value.trim();
    if (!term) throw new Error("Masukkan nama workbook atau sebagian nama file.");
    status("Mencari workbook di OneDrive…");
    const result = await graph("/me/drive/root/search(q='" + encodeURIComponent(term) + "')?$select=id,name,webUrl,file&$top=100");
    const files = (result.value || []).filter(item => item.file && /\.xlsx?$/i.test(item.name));
    window._whccFoundExcelFiles = files;
    $("msWorkbook").innerHTML = '<option value="">Pilih workbook…</option>' +
      files.map(file => '<option value="' + safeText(file.id) + '">' + safeText(file.name) + "</option>").join("");
    status(files.length ? files.length + " workbook ditemukan. Pilih satu lalu tekan Gunakan workbook." :
      "File tidak ditemukan. Pastikan workbook sudah diunggah ke OneDrive akun Microsoft yang terhubung.", !files.length);
  }

  async function selectWorkbook() {
    await ensureAccount();
    const id = $("msWorkbook").value;
    const files = window._whccFoundExcelFiles || [];
    selectedFile = files.find(file => file.id === id);
    if (!selectedFile) throw new Error("Pilih workbook dari hasil pencarian terlebih dahulu.");
    const response = await graph("/me/drive/items/" + encodeURIComponent(selectedFile.id) + "/workbook/worksheets?$select=id,name");
    selectedSheet = (response.value || []).find(sheet => sheet.name.toLowerCase() === "data keuangan");
    if (!selectedSheet) {
      selectedSheet = await graph("/me/drive/items/" + encodeURIComponent(selectedFile.id) + "/workbook/worksheets/add", {
        method: "POST", body: JSON.stringify({ name: "Data Keuangan" })
      });
    }
    localStorage.setItem("whcc_ms_file_id", selectedFile.id);
    status("Workbook aktif: " + selectedFile.name + ". Membaca data Excel Online…");
    try {
      await pullFromCloud();
    } catch (error) {
      if (/belum berisi data|belum berisi catatan|tidak memiliki data/i.test(error.message)) {
        await pushToCloud();
      } else throw error;
    }
    startPolling();
  }

  async function pullFromCloud() {
    if (!selectedFile || !selectedSheet) throw new Error("Hubungkan Microsoft dan pilih workbook terlebih dahulu.");
    cloudSyncing = true;
    try {
      const path = "/me/drive/items/" + encodeURIComponent(selectedFile.id) +
        "/workbook/worksheets/" + encodeURIComponent(selectedSheet.id) +
        "/usedRange(valuesOnly=true)?$select=values,rowCount,columnCount";
      const used = await graph(path);
      const matrix = used.values || [];
      if (matrix.length < 2) throw new Error("Sheet Data Keuangan belum berisi catatan.");
      const headers = matrix[0].map(normalizeHeader);
      const dateIndex = headers.findIndex(h => ["idtanggal", "tanggaliso", "tanggal", "date"].includes(h));
      const amountIndex = headers.findIndex(h => ["totaluang", "total", "nominal", "amount"].includes(h));
      if (dateIndex < 0 || amountIndex < 0)
        throw new Error("Header Excel tidak sesuai. Wajib ada kolom tanggal dan Total Uang.");
      const next = {};
      let imported = 0, skipped = 0;
      for (const row of matrix.slice(1)) {
        if (!row || row.every(value => value == null || value === "")) continue;
        const date = parseExcelDate(row[dateIndex]);
        const amount = parseExcelAmount(row[amountIndex]);
        if (!date || !Number.isFinite(amount) || amount < 0) { skipped++; continue; }
        next[date] = Math.round(amount);
        imported++;
      }
      if (!imported) throw new Error("Tidak ada baris data valid. Periksa kolom tanggal dan Total Uang di Excel.");
      data = next;
      cloudDirty = false;
      save();
      render();
      status("Berhasil mengambil " + imported + " baris dari " + selectedFile.name + ". " + skipped + " baris dilewati.");
    } finally {
      cloudSyncing = false;
    }
  }

  async function pushToCloud() {
    if (!selectedFile || !selectedSheet) throw new Error("Hubungkan Microsoft dan pilih workbook terlebih dahulu.");
    const base = "/me/drive/items/" + encodeURIComponent(selectedFile.id) +
      "/workbook/worksheets/" + encodeURIComponent(selectedSheet.id);
    let oldRows = 1;
    try {
      const used = await graph(base + "/usedRange(valuesOnly=true)?$select=rowCount");
      oldRows = Math.max(1, Number(used.rowCount) || 1);
    } catch (_) {}
    const headers = ["ID Tanggal", "Tanggal", "Bulan", "Tahun", "Total Uang", "Selisih", "Persentase"];
    const dates = Object.keys(data).sort();
    const values = [headers, ...dates.map((date, index) => {
      const [year, month, dayNumber] = parts(date);
      const previous = index ? data[dates[index - 1]] : null;
      return [date, dayNumber, BULAN[month - 1], year, data[date],
        previous == null ? "" : data[date] - previous,
        previous > 0 ? (data[date] - previous) / previous : ""];
    })];
    const rowCount = Math.max(oldRows, values.length);
    while (values.length < rowCount) values.push(["", "", "", "", "", "", ""]);
    await graph(base + "/range(address='A1:G" + rowCount + "')", {
      method: "PATCH", body: JSON.stringify({ values })
    });
    cloudDirty = false;
    status("Tersimpan ke Excel Online: " + selectedFile.name + " · " + dates.length + " catatan.");
  }

  function queuePush() {
    if (!selectedFile || !selectedSheet || cloudSyncing) return;
    cloudDirty = true;
    clearTimeout(pushTimer);
    pushTimer = setTimeout(async () => {
      pushTimer = null;
      try { await pushToCloud(); }
      catch (error) {
        status("Data tersimpan di browser; pengiriman ke Excel Online akan dicoba kembali: " + error.message, true);
        pushTimer = setTimeout(() => { pushTimer = null; queuePush(); }, 12000);
      }
    }, 1600);
  }

  async function syncNow() {
    if (!selectedFile || !selectedSheet) throw new Error("Hubungkan Microsoft dan pilih workbook terlebih dahulu.");
    status("Sinkronisasi berjalan: mengambil data dari workbook…");
    await pullFromCloud();
    await pushToCloud();
    status("Sinkronisasi selesai. Website dan Excel Online sudah diperbarui.");
  }

  function startPolling() {
    clearInterval(pollTimer);
    pollTimer = setInterval(async () => {
      if (document.hidden || !selectedFile || cloudSyncing || cloudDirty || pushTimer) return;
      try { await pullFromCloud(); }
      catch (error) { status("Pemeriksaan sinkronisasi gagal: " + error.message, true); }
    }, 60000);
  }

  // Existing dashboard save operations also queue a cloud write after local changes.
  const originalSave = save;
  save = function () {
    originalSave();
    if (selectedFile && !cloudSyncing) queuePush();
  };

  $("msClientId").value = localStorage.getItem("whcc_ms_client_id") || "";
  $("msConnect").addEventListener("click", async () => {
    try { await connect(); } catch (error) { status(error.message, true); }
  });
  $("msFind").addEventListener("click", async () => {
    try { await findFiles(); } catch (error) { status(error.message, true); }
  });
  $("msUse").addEventListener("click", async () => {
    try { await selectWorkbook(); } catch (error) { status(error.message, true); }
  });
  $("msPull").addEventListener("click", async () => {
    try { status("Mengambil data dari Excel Online…"); await pullFromCloud(); } catch (error) { status(error.message, true); }
  });
  $("msPush").addEventListener("click", async () => {
    try { status("Mengirim data website ke Excel Online…"); await pushToCloud(); } catch (error) { status(error.message, true); }
  });
  $("msSync").addEventListener("click", async () => {
    try { await syncNow(); } catch (error) { status("Sinkronisasi gagal: " + error.message, true); }
  });
  $("msDisconnect").addEventListener("click", async () => {
    clearInterval(pollTimer);
    try { if (app && account) await app.logoutPopup({ account }); } catch (_) {}
    account = null; selectedFile = null; selectedSheet = null;
    localStorage.removeItem("whcc_ms_file_id");
    status("Akun Microsoft diputus dari dashboard.");
  });

  // Restore sign-in cache and previously selected workbook when possible.
  (async () => {
    const savedClient = localStorage.getItem("whcc_ms_client_id");
    if (!savedClient) return;
    try {
      await initialize();
      if (account) status("Sesi Microsoft tersedia untuk " + (account.username || account.name) + ". Pilih workbook kembali jika belum aktif.");
    } catch (error) { status("Belum terhubung: " + error.message, true); }
  })();
})();
