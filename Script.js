// Koneksi Google Sheets dilakukan melalui Google Apps Script (Code.gs).
    // Spreadsheet ID diatur pada konstanta SPREADSHEET_ID di Code.gs.
    const isGAS = typeof google !== 'undefined' && google.script && google.script.run;

    const state = {
      owner: { username: 'owner', password: 'owner123', name: 'Owner DZ Cell', konter: 'DZ Cell', photo: '' },
      employees: [],
      transactions: [],
      currentUser: null,
      currentView: 'dashboard',
      charts: { category: null }
    };

    function loadMockData() {
      const today = new Date();
      const fmtDate = (offsetDays) => {
        const d = new Date(today);
        d.setDate(d.getDate() + offsetDays);
        return d.toISOString().split('T')[0];
      };
      state.owner = { username: 'owner', password: 'owner123', name: 'Owner DZ Cell', konter: 'DZ Cell', photo: '' };
      state.employees = [
        { username: 'rina', name: 'Rina Sari', password: '123', shift: 'Pagi', color: 'emerald', active: true, role: 'admin' },
        { username: 'budi', name: 'Budi Pratama', password: '123', shift: 'Malam', color: 'cyan', active: true, role: 'admin' }
      ];
      state.transactions = [
        { id: 'tx_0', type: 'saldo_awal', date: fmtDate(-3), amount: 5000000, category: 'Tunai', note: 'Saldo awal operasional', adminUsername: 'owner', adminName: 'Owner DZ Cell', adminShift: 'Owner', createdAt: Date.now() - 260000000 },
        { id: 'tx_1', type: 'pemasukan', date: fmtDate(0), amount: 450000, category: 'Penjualan Pulsa & Paket Data', note: 'Penjualan paket data pagi', adminUsername: 'rina', adminName: 'Rina Sari', adminShift: 'Pagi', createdAt: Date.now() - 3600000 },
        { id: 'tx_2', type: 'pemasukan', date: fmtDate(0), amount: 275000, category: 'Top Up E-Wallet', note: 'Top up DANA & OVO', adminUsername: 'rina', adminName: 'Rina Sari', adminShift: 'Pagi', createdAt: Date.now() - 1800000 },
        { id: 'tx_3', type: 'pengeluaran', date: fmtDate(-1), amount: 300000, category: 'Deposit Saldo Server / Agen', note: 'Deposit saldo server pulsa', adminUsername: 'owner', adminName: 'Owner DZ Cell', adminShift: 'Owner', createdAt: Date.now() - 86400000 },
        { id: 'tx_4', type: 'pemasukan', date: fmtDate(-1), amount: 620000, category: 'Aksesoris HP', note: 'Charger & tempered glass', adminUsername: 'budi', adminName: 'Budi Pratama', adminShift: 'Malam', createdAt: Date.now() - 90000000 }
      ];
    }

    function callBackend(fnName, ...args) {
      return new Promise((resolve, reject) => {
        if (isGAS) {
          google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[fnName](...args);
        } else {
          setTimeout(() => {
            if (fnName === 'getInitialData') resolve({ ok: true, owner: state.owner, employees: state.employees, transactions: state.transactions });
            else if (fnName === 'addTransaction') resolve({ ok: true, id: 'tx_' + Date.now() });
            else resolve({ ok: true });
          }, 250);
        }
      });
    }

    const formatRp = (num) => new Intl.NumberFormat('id-ID', { style: 'currency', currency: 'IDR', maximumFractionDigits: 0 }).format(Number(num) || 0);
    const todayStr = () => new Date().toISOString().split('T')[0];

    function formatDateIndoShort(dateStr) {
      if (!dateStr) return '-';
      const d = new Date(dateStr + 'T00:00:00');
      if (isNaN(d.getTime())) return dateStr;
      return d.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' });
    }

    function getReportData() {
      const txs = getFilteredTransactions();
      let saldoAwal = 0, pemasukan = 0, saldoKeluar = 0;
      const rekapMap = {};
      txs.forEach(t => {
        const amt = Number(t.amount) || 0;
        const key = String(t.adminUsername || 'unknown').toLowerCase();
        if (!rekapMap[key]) {
          rekapMap[key] = { name: t.adminName || key, shift: t.adminShift || '-', saldoAwal: 0, pemasukan: 0, saldoKeluar: 0 };
        }
        if (t.type === 'saldo_awal') { saldoAwal += amt; rekapMap[key].saldoAwal += amt; }
        else if (t.type === 'pemasukan') { pemasukan += amt; rekapMap[key].pemasukan += amt; }
        else { saldoKeluar += amt; rekapMap[key].saldoKeluar += amt; }
      });
      const rekap = Object.values(rekapMap).map(r => ({ ...r, sisaSaldo: r.saldoAwal + r.pemasukan - r.saldoKeluar }));
      return { txs, saldoAwal, pemasukan, saldoKeluar, sisaSaldo: saldoAwal + pemasukan - saldoKeluar, rekap };
    }

    function exportExcel() {
      const { txs } = getReportData();
      if (!txs.length) return showToast('Tidak ada data transaksi untuk diekspor.', 'error');
      const rows = txs.map((t, i) => ({
        No: i + 1,
        Tanggal: t.date,
        Jenis: t.type === 'saldo_awal' ? 'Saldo Awal' : (t.type === 'pemasukan' ? 'Pemasukan' : 'Saldo Keluar'),
        Kategori: t.category || '-',
        Keterangan: t.note || '-',
        Admin: t.adminName || t.adminUsername || '-',
        Nominal: Number(t.amount) || 0
      }));
      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Transaksi');
      XLSX.writeFile(wb, `Laporan_${(state.owner.konter || 'DZ_Cell').replace(/\s+/g, '_')}_${todayStr()}.xlsx`);
      showToast('Laporan Excel berhasil diunduh!');
    }

    function handlePhotoUpload(event, target) {
      const file = event.target.files?.[0];
      if (!file) return;
      if (!file.type.startsWith('image/')) return showToast('File harus berupa gambar (JPG/PNG).', 'error');
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const canvas = document.createElement('canvas');
          const maxSize = 240;
          let { width, height } = img;
          if (width > height) { if (width > maxSize) { height = Math.round(height * maxSize / width); width = maxSize; } }
          else { if (height > maxSize) { width = Math.round(width * maxSize / height); height = maxSize; } }
          canvas.width = width; canvas.height = height;
          canvas.getContext('2d').drawImage(img, 0, 0, width, height);
          setPhotoPreview(target, canvas.toDataURL('image/jpeg', 0.78), target === 'owner' ? state.owner.name : (document.getElementById('admin-name').value || 'AD'));
        };
        img.src = e.target.result;
      };
      reader.readAsDataURL(file);
    }

    function setPhotoPreview(target, dataUrl, fallbackName = 'U') {
      const preview = document.getElementById(`${target}-photo-preview`);
      const hidden = document.getElementById(`${target}-photo-data`);
      const removeBtn = document.getElementById(`${target}-photo-remove`);
      hidden.value = dataUrl || '';
      if (dataUrl) {
        preview.innerHTML = `<img src="${dataUrl}" alt="Foto Profil" class="w-full h-full object-cover" />`;
        removeBtn.classList.remove('hidden');
      } else {
        preview.innerHTML = (fallbackName || 'U').split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase();
        removeBtn.classList.add('hidden');
      }
    }

    function removePhoto(target) {
      const input = document.getElementById(`${target}-photo-input`);
      if (input) input.value = '';
      setPhotoPreview(target, '', target === 'owner' ? (document.getElementById('owner-name').value || 'OW') : (document.getElementById('admin-name').value || 'AD'));
    }

    function showToast(msg, type = 'success') {
      const container = document.getElementById('toast-container');
      const el = document.createElement('div');
      const colors = type === 'success' ? 'bg-emerald-500 text-white shadow-emerald-500/20' : (type === 'error' ? 'bg-rose-500 text-white shadow-rose-500/20' : 'bg-slate-800 text-white');
      const icon = type === 'success' ? 'fa-circle-check' : (type === 'error' ? 'fa-circle-exclamation' : 'fa-circle-info');
      el.className = `pointer-events-auto flex items-center gap-2.5 px-4 py-3 rounded-2xl shadow-lg text-sm font-medium transform transition-all duration-300 translate-y-2 opacity-0 ${colors}`;
      el.innerHTML = `<i class="fa-solid ${icon}"></i><span>${msg}</span>`;
      container.appendChild(el);
      requestAnimationFrame(() => el.classList.remove('translate-y-2', 'opacity-0'));
      setTimeout(() => { el.classList.add('opacity-0', 'translate-y-2'); setTimeout(() => el.remove(), 300); }, 3000);
    }

    function setLoading(show, text = 'Menyinkronkan data...') {
      const el = document.getElementById('loading-overlay');
      document.getElementById('loading-text').textContent = text;
      el.classList.toggle('hidden', !show);
      el.classList.toggle('flex', show);
    }

    function toggleTheme() {
      const isDark = document.documentElement.classList.toggle('dark');
      document.getElementById('theme-icon').className = isDark ? 'fa-solid fa-sun text-sm' : 'fa-solid fa-moon text-sm';
      localStorage.setItem('dzcell_theme', isDark ? 'dark' : 'light');
      if (state.currentUser) renderCharts();
    }

    function togglePassword(inputId, btn) {
      const input = document.getElementById(inputId);
      const isPass = input.type === 'password';
      input.type = isPass ? 'text' : 'password';
      btn.querySelector('i').className = isPass ? 'fa-solid fa-eye-slash text-sm' : 'fa-solid fa-eye text-sm';
    }

    function toggleSidebar(open) {
      document.getElementById('sidebar').classList.toggle('-translate-x-full', !open);
      document.getElementById('sidebar-backdrop').classList.toggle('hidden', !open);
    }

    function startClock() {
      const el = document.getElementById('live-clock');
      const update = () => {
        const now = new Date();
        el.textContent = now.toLocaleDateString('id-ID', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }) +
          ' • ' + now.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      };
      update();
      setInterval(update, 1000);
    }

    async function init() {
      if (localStorage.getItem('dzcell_theme') === 'dark') {
        document.documentElement.classList.add('dark');
        document.getElementById('theme-icon').className = 'fa-solid fa-sun text-sm';
      }
      startClock();
      const badge = document.getElementById('env-badge');
      if (isGAS) {
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-sky-500 animate-pulse"></span> Terhubung ke Google Sheets`;
        await refreshData(false);
      } else {
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-amber-500"></span> Mode Preview (Demo)`;
        loadMockData();
      }
    }

    async function refreshData(showFeedback = false) {
      const icon = document.getElementById('refresh-icon');
      if (icon) icon.classList.add('fa-spin');
      try {
        const res = await callBackend('getInitialData');
        if (res && res.ok) {
          state.owner = res.owner || state.owner;
          state.employees = res.employees || [];
          state.transactions = res.transactions || [];
          if (state.currentUser) { updateHeaderUser(); renderAll(); }
          if (showFeedback) showToast('Data berhasil disinkronkan!');
        } else { showToast(res?.error || 'Gagal memuat data', 'error'); }
      } catch (err) { showToast('Koneksi gagal: ' + err.message, 'error'); }
      finally { if (icon) icon.classList.remove('fa-spin'); }
    }

    document.getElementById('login-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const u = document.getElementById('login-username').value.trim().toLowerCase();
      const p = document.getElementById('login-password').value;
      if (u === 'owner' && p === String(state.owner.password)) {
        state.currentUser = { role: 'owner', username: 'owner', name: state.owner.name, shift: 'Owner' };
      } else {
        const found = state.employees.find(emp => emp.username === u && String(emp.password) === p);
        if (!found) return showToast('Username atau password salah!', 'error');
        if (!found.active) return showToast('Akun admin ini sedang dinonaktifkan.', 'error');
        state.currentUser = { role: 'admin', username: found.username, name: found.name, shift: found.shift || 'Admin' };
      }
      document.getElementById('login-screen').classList.add('hidden');
      document.getElementById('app-screen').classList.remove('hidden');
      updateHeaderUser();
      navigate('dashboard');
      showToast(`Selamat datang, ${state.currentUser.name}!`);
    });

    function logout() {
      state.currentUser = null;
      document.getElementById('app-screen').classList.add('hidden');
      document.getElementById('login-screen').classList.remove('hidden');
      document.getElementById('login-password').value = '';
    }

    function updateHeaderUser() {
      const u = state.currentUser;
      const isOwner = u.role === 'owner';
      document.getElementById('sidebar-konter').textContent = state.owner.konter || 'DZ Cell';
      document.getElementById('user-name').textContent = u.name;
      document.getElementById('user-role').textContent = isOwner ? 'Owner • Full Access' : `Admin • Shift ${u.shift}`;
      const avatarEl = document.getElementById('user-avatar');
      avatarEl.className = `w-10 h-10 rounded-xl font-bold flex items-center justify-center text-sm shrink-0 ${isOwner ? 'bg-sky-500/20 text-sky-600 dark:text-sky-400' : 'bg-emerald-500/20 text-emerald-600 dark:text-emerald-400'}`;
      const photo = isOwner ? state.owner.photo : (state.employees.find(e => e.username === u.username)?.photo || '');
      if (photo) avatarEl.innerHTML = `<img src="${photo}" alt="${u.name}" class="w-full h-full object-cover rounded-xl" />`;
      else avatarEl.textContent = (u.name || 'U').split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase();

      // Navigator Admin & Profil SELALU tampil untuk Owner maupun Admin
      document.getElementById('nav-admins-btn').classList.remove('hidden');
      document.getElementById('nav-settings-btn').classList.remove('hidden');
      document.getElementById('bottom-nav-admins-btn').classList.remove('hidden');
      document.getElementById('bottom-nav-settings-btn').classList.remove('hidden');
      const navSettingsLabel = document.getElementById('nav-settings-label');
      if (navSettingsLabel) navSettingsLabel.textContent = isOwner ? 'Profil Owner' : 'Profil Saya';

      const headerAddBtn = document.getElementById('header-add-btn');
      if (headerAddBtn) {
        headerAddBtn.className = `px-3.5 sm:px-4 py-2.5 rounded-xl text-white text-xs sm:text-sm font-semibold shadow-md flex items-center gap-2 transition active:scale-[0.98] ${isOwner ? 'bg-sky-500 hover:bg-sky-600 shadow-sky-500/20' : 'bg-emerald-500 hover:bg-emerald-600 shadow-emerald-500/20'}`;
      }
      const bottomAddBtn = document.getElementById('bottom-add-btn');
      if (bottomAddBtn) {
        bottomAddBtn.className = `-mt-8 mx-1 w-14 h-14 shrink-0 rounded-2xl text-white shadow-lg ring-4 ring-slate-50 dark:ring-slate-950 flex items-center justify-center active:scale-95 transition ${isOwner ? 'bg-gradient-to-br from-sky-400 to-blue-600 shadow-sky-500/35' : 'bg-gradient-to-br from-emerald-400 to-teal-500 shadow-emerald-500/35'}`;
      }
      const balanceCard = document.getElementById('kpi-balance-card');
      if (balanceCard) {
        balanceCard.className = `col-span-2 sm:col-span-1 p-4 sm:p-5 rounded-2xl text-white shadow-lg relative overflow-hidden ${isOwner ? 'bg-gradient-to-br from-sky-400 to-blue-600 shadow-sky-500/25' : 'bg-gradient-to-br from-emerald-400 to-teal-500 shadow-emerald-500/25'}`;
      }
      const roleBadge = document.getElementById('role-badge');
      if (roleBadge) {
        roleBadge.textContent = isOwner ? 'Owner' : 'Admin';
        roleBadge.className = `hidden sm:inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider ${isOwner ? 'bg-sky-500/15 text-sky-600 dark:text-sky-400' : 'bg-emerald-500/15 text-emerald-600 dark:text-emerald-400'}`;
      }
    }

    function navigate(view) {
      if (!state.currentUser) return;
      const isOwner = state.currentUser?.role === 'owner';
      state.currentView = view;
      toggleSidebar(false);
      const titles = {
        dashboard: 'Beranda',
        transactions: 'Daftar Transaksi',
        admins: isOwner ? 'Akun Admin' : 'Daftar Admin',
        settings: isOwner ? 'Profil Owner' : 'Profil Saya'
      };
      document.getElementById('page-title').textContent = titles[view] || 'Beranda';
      ['dashboard', 'transactions', 'admins', 'settings'].forEach(v => {
        const el = document.getElementById(`view-${v}`);
        if (el) el.classList.toggle('hidden', v !== view);
      });
      document.querySelectorAll('.nav-btn').forEach(btn => {
        const active = btn.dataset.nav === view;
        const activeCls = isOwner ? 'bg-sky-500/10 text-sky-600 dark:text-sky-400 font-semibold' : 'bg-emerald-500/10 text-emerald-600 dark:text-emerald-400 font-semibold';
        btn.className = `nav-btn w-full flex items-center gap-3 px-3.5 py-2.5 rounded-xl text-sm transition ${active ? activeCls : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium'}`;
      });
      document.querySelectorAll('.bottom-nav-btn').forEach(btn => {
        const active = btn.dataset.bottomNav === view;
        const activeCls = isOwner ? 'text-sky-600 dark:text-sky-400 bg-sky-500/10 font-semibold' : 'text-emerald-600 dark:text-emerald-400 bg-emerald-500/10 font-semibold';
        btn.className = `bottom-nav-btn flex-1 flex flex-col items-center justify-center gap-1 py-1.5 rounded-xl text-[11px] transition ${active ? activeCls : 'text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-200 font-medium'}`;
      });
      renderAll();
    }

    function renderAll() {
      if (state.currentView === 'dashboard') { renderKPIs(); renderCharts(); renderRecentTransactions(); }
      else if (state.currentView === 'transactions') renderTransactions();
      else if (state.currentView === 'admins') renderAdmins();
      else if (state.currentView === 'settings') renderProfileView();
    }

    function getVisibleTransactions() {
      if (!state.currentUser) return [];
      const sorted = [...state.transactions].sort((a, b) => (b.date.localeCompare(a.date)) || (b.createdAt - a.createdAt));
      return state.currentUser.role === 'owner' ? sorted : sorted.filter(t => t.adminUsername === state.currentUser.username);
    }

    function renderKPIs() {
      const txs = getVisibleTransactions();
      let saldoAwal = 0, initCount = 0, income = 0, expense = 0, inCount = 0, outCount = 0;
      txs.forEach(t => {
        const amt = Number(t.amount) || 0;
        if (t.type === 'saldo_awal') { saldoAwal += amt; initCount++; }
        else if (t.type === 'pemasukan') { income += amt; inCount++; }
        else { expense += amt; outCount++; }
      });
      document.getElementById('kpi-balance').textContent = formatRp(saldoAwal + income - expense);
      document.getElementById('kpi-init').textContent = formatRp(saldoAwal);
      document.getElementById('kpi-init-count').textContent = `${initCount} transaksi`;
      document.getElementById('kpi-income').textContent = formatRp(income);
      document.getElementById('kpi-income-count').textContent = `${inCount} transaksi`;
      document.getElementById('kpi-expense').textContent = formatRp(expense);
      document.getElementById('kpi-expense-count').textContent = `${outCount} transaksi`;
    }

    function renderCharts() {
      const isDark = document.documentElement.classList.contains('dark');
      const textColor = isDark ? '#94a3b8' : '#64748b';
      const catMap = {};
      getVisibleTransactions().forEach(t => { const k = t.category || 'Lainnya'; catMap[k] = (catMap[k] || 0) + Number(t.amount); });
      const catLabels = Object.keys(catMap);
      const catValues = Object.values(catMap);
      if (state.charts.category) state.charts.category.destroy();
      state.charts.category = new Chart(document.getElementById('category-chart'), {
        type: 'doughnut',
        data: {
          labels: catLabels.length ? catLabels : ['Belum ada data'],
          datasets: [{ data: catValues.length ? catValues : [1], backgroundColor: catValues.length ? ['#0ea5e9', '#38bdf8', '#6366f1', '#0284c7', '#f43f5e', '#8b5cf6', '#60a5fa'] : ['#334155'], borderWidth: 0 }]
        },
        options: { responsive: true, maintainAspectRatio: false, cutout: '68%', plugins: { legend: { position: 'bottom', labels: { color: textColor, boxWidth: 10, font: { size: 11 } } } } }
      });
    }

    function renderRecentTransactions() {
      const list = document.getElementById('recent-tx-list');
      const items = getVisibleTransactions().slice(0, 5);
      if (!items.length) { list.innerHTML = `<div class="p-8 text-center text-sm text-slate-400">Belum ada transaksi tercatat.</div>`; return; }
      list.innerHTML = items.map(t => {
        const isInit = t.type === 'saldo_awal', isIn = t.type === 'pemasukan';
        const iconBg = isInit ? 'bg-indigo-500/10 text-indigo-500' : (isIn ? 'bg-sky-500/10 text-sky-500' : 'bg-rose-500/10 text-rose-500');
        const iconName = isInit ? 'fa-wallet' : (isIn ? 'fa-arrow-down' : 'fa-arrow-up');
        const amtColor = isInit ? 'text-indigo-600 dark:text-indigo-400' : (isIn ? 'text-sky-600 dark:text-sky-400' : 'text-rose-600 dark:text-rose-400');
        const prefix = isInit ? '' : (isIn ? '+' : '-');
        return `<div class="p-4 flex items-center justify-between gap-3 hover:bg-slate-50 dark:hover:bg-slate-800/40 transition">
          <div class="flex items-center gap-3 min-w-0">
            <div class="w-10 h-10 rounded-xl shrink-0 flex items-center justify-center ${iconBg}"><i class="fa-solid ${iconName} text-sm"></i></div>
            <div class="min-w-0">
              <p class="text-sm font-semibold truncate">${t.category || 'Tanpa Kategori'}</p>
              <p class="text-xs text-slate-500 dark:text-slate-400 truncate">${t.date} • ${t.note || '-'} • ${t.adminName || t.adminUsername}</p>
            </div>
          </div>
          <p class="text-sm font-bold shrink-0 ${amtColor}">${prefix}${formatRp(t.amount)}</p>
        </div>`;
      }).join('');
    }

    function getFilteredTransactions() {
      const q = document.getElementById('filter-search').value.toLowerCase();
      const type = document.getElementById('filter-type').value;
      const date = document.getElementById('filter-date').value;
      return getVisibleTransactions().filter(t => {
        if (type !== 'all' && t.type !== type) return false;
        if (date && t.date !== date) return false;
        if (q && !`${t.category} ${t.note} ${t.adminName} ${t.adminUsername}`.toLowerCase().includes(q)) return false;
        return true;
      });
    }

    function renderTransactions() {
      const filtered = getFilteredTransactions();
      const tbody = document.getElementById('tx-table-body');
      const mobileList = document.getElementById('tx-mobile-list');
      const empty = document.getElementById('tx-empty');
      if (!filtered.length) { tbody.innerHTML = ''; if (mobileList) mobileList.innerHTML = ''; empty.classList.remove('hidden'); return; }
      empty.classList.add('hidden');
      if (mobileList) {
        mobileList.innerHTML = filtered.map(t => {
          const isInit = t.type === 'saldo_awal', isIn = t.type === 'pemasukan';
          const iconBg = isInit ? 'bg-indigo-500/10 text-indigo-500' : (isIn ? 'bg-sky-500/10 text-sky-500' : 'bg-rose-500/10 text-rose-500');
          const iconName = isInit ? 'fa-wallet' : (isIn ? 'fa-arrow-down' : 'fa-arrow-up');
          const amtColor = isInit ? 'text-indigo-600 dark:text-indigo-400' : (isIn ? 'text-sky-600 dark:text-sky-400' : 'text-rose-600 dark:text-rose-400');
          const prefix = isInit ? '' : (isIn ? '+' : '-');
          return `<div class="p-3.5 flex flex-col gap-2.5">
            <div class="flex items-start justify-between gap-3">
              <div class="flex items-center gap-3 min-w-0">
                <div class="w-10 h-10 rounded-xl shrink-0 flex items-center justify-center ${iconBg}"><i class="fa-solid ${iconName} text-sm"></i></div>
                <div class="min-w-0"><p class="font-semibold text-sm truncate">${t.category || '-'}</p><p class="text-[11px] text-slate-500 dark:text-slate-400 truncate">${t.note || 'Tidak ada catatan'}</p></div>
              </div>
              <p class="text-sm font-bold shrink-0 ${amtColor}">${prefix}${formatRp(t.amount)}</p>
            </div>
            <div class="flex items-center justify-between pt-1 border-t border-slate-100 dark:border-slate-800/80">
              <div class="flex items-center gap-2 text-[11px] text-slate-500 dark:text-slate-400"><span><i class="fa-regular fa-calendar mr-1"></i>${t.date}</span><span>•</span><span class="font-medium">${t.adminName || t.adminUsername}</span></div>
              <div class="flex items-center gap-1">
                <button onclick="openTxModal('${t.id}')" class="px-2.5 py-1 rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 text-[11px] font-semibold"><i class="fa-solid fa-pen-to-square mr-1"></i>Edit</button>
                <button onclick="confirmDeleteTx('${t.id}')" class="px-2.5 py-1 rounded-lg bg-rose-500/10 text-rose-600 dark:text-rose-400 text-[11px] font-semibold"><i class="fa-solid fa-trash"></i></button>
              </div>
            </div>
          </div>`;
        }).join('');
      }
      tbody.innerHTML = filtered.map(t => {
        const isInit = t.type === 'saldo_awal', isIn = t.type === 'pemasukan';
        const amtColor = isInit ? 'text-indigo-600 dark:text-indigo-400' : (isIn ? 'text-sky-600 dark:text-sky-400' : 'text-rose-600 dark:text-rose-400');
        const prefix = isInit ? '' : (isIn ? '+' : '-');
        return `<tr class="hover:bg-slate-50 dark:hover:bg-slate-800/40 transition">
          <td class="py-3.5 px-4 whitespace-nowrap text-xs text-slate-500 dark:text-slate-400">${t.date}</td>
          <td class="py-3.5 px-4"><p class="font-semibold text-sm">${t.category || '-'}</p><p class="text-xs text-slate-500 dark:text-slate-400">${t.note || 'Tidak ada catatan'}</p></td>
          <td class="py-3.5 px-4 whitespace-nowrap"><span class="inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-medium bg-slate-100 dark:bg-slate-800">${t.adminName || t.adminUsername}</span></td>
          <td class="py-3.5 px-4 whitespace-nowrap text-right font-bold ${amtColor}">${prefix}${formatRp(t.amount)}</td>
          <td class="py-3.5 px-4 whitespace-nowrap text-center">
            <button onclick="openTxModal('${t.id}')" class="p-2 rounded-lg hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-500 hover:text-sky-500 transition"><i class="fa-solid fa-pen-to-square text-xs"></i></button>
            <button onclick="confirmDeleteTx('${t.id}')" class="p-2 rounded-lg hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-500 hover:text-rose-500 transition"><i class="fa-solid fa-trash text-xs"></i></button>
          </td>
        </tr>`;
      }).join('');
    }

    function resetFilters() {
      document.getElementById('filter-search').value = '';
      document.getElementById('filter-type').value = 'all';
      document.getElementById('filter-date').value = '';
      renderTransactions();
    }

    function getCategoryList(type) {
      const map = {
        saldo_awal: ['Tunai', 'Deposit', 'Lainnya'],
        pemasukan: ['Penjualan Pulsa & Paket Data', 'Voucher Fisik & Perdana', 'Top Up E-Wallet', 'Transfer & Tarik Tunai (Admin)', 'Aksesoris HP', 'Pemasukan Lainnya'],
        pengeluaran: ['Deposit Saldo Server / Agen', 'Belanja Stok Voucher & Aksesoris', 'Operasional (Listrik / Internet / ATK)', 'Gaji / Konsumsi Karyawan', 'Transaksi Konsumen', 'Setoran ke Owner', 'Pengeluaran Lainnya']
      };
      return map[type] || [];
    }

    function setTxType(type) {
      document.getElementById('tx-type').value = type;
      const inactiveCls = 'py-2 rounded-lg text-[11px] sm:text-xs font-semibold text-slate-500 hover:text-slate-800 dark:hover:text-white transition';
      document.getElementById('type-btn-init').className = type === 'saldo_awal' ? 'py-2 rounded-lg text-[11px] sm:text-xs font-semibold bg-indigo-500 text-white shadow-sm transition' : inactiveCls;
      document.getElementById('type-btn-in').className = type === 'pemasukan' ? 'py-2 rounded-lg text-[11px] sm:text-xs font-semibold bg-sky-500 text-white shadow-sm transition' : inactiveCls;
      document.getElementById('type-btn-out').className = type === 'pengeluaran' ? 'py-2 rounded-lg text-[11px] sm:text-xs font-semibold bg-rose-500 text-white shadow-sm transition' : inactiveCls;
      const datalist = document.getElementById('category-suggestions');
      if (datalist) datalist.innerHTML = getCategoryList(type).map(c => `<option value="${c}"></option>`).join('');
    }

    function openCategoryPopup() {
      const type = document.getElementById('tx-type').value || 'pemasukan';
      const currentVal = document.getElementById('tx-category').value.trim();
      const categories = getCategoryList(type);
      const labels = { saldo_awal: 'Kategori Saldo Awal', pemasukan: 'Kategori Pemasukan', pengeluaran: 'Kategori Pengeluaran' };
      const activeBadge = { saldo_awal: 'bg-indigo-500/10 border-indigo-500 text-indigo-600 dark:text-indigo-400', pemasukan: 'bg-sky-500/10 border-sky-500 text-sky-600 dark:text-sky-400', pengeluaran: 'bg-rose-500/10 border-rose-500 text-rose-600 dark:text-rose-400' };
      const dotColor = { saldo_awal: 'bg-indigo-500', pemasukan: 'bg-sky-500', pengeluaran: 'bg-rose-500' };
      document.getElementById('category-modal-title').textContent = labels[type] || 'Pilih Kategori';
      document.getElementById('custom-category-input').value = categories.includes(currentVal) ? '' : currentVal;
      document.getElementById('category-popup-list').innerHTML = categories.map(cat => {
        const selected = cat === currentVal;
        return `<button type="button" onclick="selectCategory('${cat.replace(/'/g, "\\'")}')"
          class="w-full px-4 py-3 rounded-2xl border text-left text-sm font-semibold flex items-center justify-between gap-3 transition active:scale-[0.98] ${selected ? activeBadge[type] : 'bg-slate-50 dark:bg-slate-800/70 border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'}">
          <span class="flex items-center gap-3 min-w-0"><span class="w-2.5 h-2.5 rounded-full shrink-0 ${dotColor[type]}"></span><span class="truncate">${cat}</span></span>
          ${selected ? '<i class="fa-solid fa-circle-check text-sm shrink-0"></i>' : '<i class="fa-solid fa-chevron-right text-[10px] text-slate-400 shrink-0"></i>'}
        </button>`;
      }).join('');
      const modal = document.getElementById('category-modal');
      modal.classList.remove('hidden'); modal.classList.add('flex');
    }

    function selectCategory(val) { document.getElementById('tx-category').value = val; closeCategoryPopup(); }
    function applyCustomCategory() {
      const val = document.getElementById('custom-category-input').value.trim();
      if (!val) return showToast('Ketik nama kategori terlebih dahulu.', 'error');
      selectCategory(val);
    }
    function closeCategoryPopup() { const m = document.getElementById('category-modal'); m.classList.add('hidden'); m.classList.remove('flex'); }

    function exportPDF() {
      try {
        const { txs, saldoAwal, pemasukan, saldoKeluar, sisaSaldo } = getReportData();
        if (!txs.length) return showToast('Tidak ada data transaksi untuk diekspor.', 'error');
        const { jsPDF } = window.jspdf;
        const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
        const pageW = doc.internal.pageSize.getWidth(), pageH = doc.internal.pageSize.getHeight(), margin = 14;
        doc.setFillColor(14, 165, 233); doc.rect(0, 0, pageW, 34, 'F');
        doc.setTextColor(255, 255, 255); doc.setFont('helvetica', 'bold'); doc.setFontSize(18);
        doc.text('LAPORAN TRANSAKSI KAS', margin, 15);
        doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
        doc.text(`${state.owner.konter || 'DZ Cell'} - Pencatatan & Monitoring Keuangan`, margin, 23);
        const now = new Date();
        doc.setFontSize(9);
        doc.text(`Dicetak: ${now.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' })}, ${now.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' })}`, pageW - margin, 14, { align: 'right' });
        doc.text(`Oleh: ${state.currentUser.name} (${state.currentUser.role === 'owner' ? 'Owner' : 'Admin'})`, pageW - margin, 21, { align: 'right' });
        const cardGap = 6, cardW = (pageW - margin * 2 - cardGap * 3) / 4, cardY = 42, cardH = 22;
        [
          { label: 'SALDO AWAL', value: formatRp(saldoAwal), color: [79, 70, 229] },
          { label: 'PEMASUKAN', value: formatRp(pemasukan), color: [2, 132, 199] },
          { label: 'SALDO KELUAR', value: formatRp(saldoKeluar), color: [225, 29, 72] },
          { label: 'SISA SALDO', value: formatRp(sisaSaldo), color: [3, 105, 161] }
        ].forEach((c, i) => {
          const x = margin + i * (cardW + cardGap);
          doc.setFillColor(248, 250, 252); doc.setDrawColor(226, 232, 240); doc.roundedRect(x, cardY, cardW, cardH, 3, 3, 'FD');
          doc.setTextColor(100, 116, 139); doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.text(c.label, x + 5, cardY + 7.5);
          doc.setTextColor(...c.color); doc.setFontSize(13); doc.text(c.value, x + 5, cardY + 16);
        });
        doc.autoTable({
          startY: cardY + cardH + 8, margin: { left: margin, right: margin, bottom: 16 },
          head: [['NO', 'Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Admin', 'Nominal']],
          body: txs.map((t, i) => [i + 1, formatDateIndoShort(t.date), t.type === 'saldo_awal' ? 'Saldo Awal' : (t.type === 'pemasukan' ? 'Pemasukan' : 'Saldo Keluar'), t.category || '-', t.note || '-', t.adminName || t.adminUsername || '-', formatRp(t.amount)]),
          theme: 'grid', headStyles: { fillColor: [0, 0, 0], textColor: [255, 255, 255], fontSize: 9, halign: 'center' }, bodyStyles: { fontSize: 8.5 }
        });
        const totalPages = doc.internal.getNumberOfPages();
        for (let i = 1; i <= totalPages; i++) {
          doc.setPage(i); doc.setFontSize(8); doc.setTextColor(100, 116, 139);
          doc.text(`${state.owner.konter || 'DZ Cell'} — Laporan Transaksi Kas`, margin, pageH - 6);
          doc.text(`Halaman ${i} dari ${totalPages}`, pageW - margin, pageH - 6, { align: 'right' });
        }
        doc.save(`Laporan_Transaksi_${(state.owner.konter || 'DZ_Cell').replace(/\s+/g, '_')}_${todayStr()}.pdf`);
        showToast('Laporan PDF berhasil diunduh!');
      } catch (err) { showToast('Gagal ekspor PDF: ' + err.message, 'error'); }
    }

    function openTxModal(id = '') {
      const modal = document.getElementById('tx-modal');
      document.getElementById('tx-id').value = id;
      if (id) {
        const tx = state.transactions.find(t => t.id === id);
        document.getElementById('tx-modal-title').textContent = 'Edit Transaksi';
        setTxType(tx.type); document.getElementById('tx-date').value = tx.date; document.getElementById('tx-amount').value = tx.amount;
        document.getElementById('tx-category').value = tx.category; document.getElementById('tx-note').value = tx.note;
      } else {
        document.getElementById('tx-modal-title').textContent = 'Catat Transaksi Baru';
        setTxType('pemasukan'); document.getElementById('tx-date').value = todayStr();
        document.getElementById('tx-amount').value = ''; document.getElementById('tx-category').value = ''; document.getElementById('tx-note').value = '';
      }
      modal.classList.remove('hidden'); modal.classList.add('flex');
    }
    function closeTxModal() { const m = document.getElementById('tx-modal'); m.classList.add('hidden'); m.classList.remove('flex'); }

    document.getElementById('tx-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const id = document.getElementById('tx-id').value;
      const payload = {
        type: document.getElementById('tx-type').value,
        date: document.getElementById('tx-date').value,
        amount: Number(document.getElementById('tx-amount').value) || 0,
        category: document.getElementById('tx-category').value.trim(),
        note: document.getElementById('tx-note').value.trim(),
        adminUsername: state.currentUser.username,
        adminName: state.currentUser.name,
        adminShift: state.currentUser.shift,
        createdAt: Date.now()
      };
      if (!payload.category) return showToast('Pilih kategori terlebih dahulu.', 'error');
      setLoading(true, id ? 'Memperbarui transaksi...' : 'Menyimpan transaksi...');
      try {
        if (id) {
          const res = await callBackend('updateTransaction', id, payload);
          if (res.ok) {
            const idx = state.transactions.findIndex(t => t.id === id);
            if (idx >= 0) state.transactions[idx] = { ...state.transactions[idx], ...payload };
            showToast('Transaksi diperbarui!');
            closeTxModal(); renderAll();
          }
        } else {
          const res = await callBackend('addTransaction', payload);
          if (res.ok) {
            state.transactions.unshift({ ...payload, id: res.id || ('tx_' + Date.now()) });
            showToast('Transaksi berhasil dicatat!');
            closeTxModal(); renderAll();
          }
        }
      } finally { setLoading(false); }
    });

    function confirmDeleteTx(id) {
      openConfirmModal('Hapus transaksi ini secara permanen?', async () => {
        setLoading(true, 'Menghapus transaksi...');
        try {
          const res = await callBackend('deleteTransaction', id);
          if (res.ok) { state.transactions = state.transactions.filter(t => t.id !== id); showToast('Transaksi dihapus.'); renderAll(); }
        } finally { setLoading(false); }
      });
    }

    function renderProfileView() {
      const u = state.currentUser, isOwner = u?.role === 'owner';
      const emp = isOwner ? null : state.employees.find(e => e.username === u.username);
      document.getElementById('profile-view-title').textContent = isOwner ? 'Profil Owner & Konter' : 'Profil Saya (Admin)';
      document.getElementById('profile-view-subtitle').textContent = isOwner ? 'Perbarui foto profil, nama konter, dan kredensial login Owner' : `Perbarui foto profil, nama, shift, dan password akun @${u.username}`;
      document.getElementById('profile-name-label').textContent = isOwner ? 'Nama Owner' : 'Nama Lengkap Admin';
      document.getElementById('profile-password-label').textContent = isOwner ? 'Password Baru Owner' : 'Password Baru';
      document.getElementById('profile-shift-wrapper').classList.toggle('hidden', isOwner);
      const konterInput = document.getElementById('owner-konter');
      konterInput.value = state.owner.konter || ''; konterInput.disabled = !isOwner;
      if (isOwner) {
        document.getElementById('owner-name').value = state.owner.name || '';
        document.getElementById('owner-password').value = state.owner.password || '';
        setPhotoPreview('owner', state.owner.photo || '', state.owner.name || 'OW');
      } else {
        document.getElementById('owner-name').value = emp?.name || u.name || '';
        document.getElementById('owner-password').value = emp?.password || '';
        document.getElementById('profile-shift').value = emp?.shift || u.shift || 'Pagi';
        setPhotoPreview('owner', emp?.photo || '', emp?.name || u.name || 'AD');
      }
      document.getElementById('owner-photo-preview').className = `w-20 h-20 rounded-2xl font-bold text-xl flex items-center justify-center overflow-hidden border border-slate-200 dark:border-slate-700 shrink-0 ${isOwner ? 'bg-sky-500/15 text-sky-600 dark:text-sky-400' : 'bg-emerald-500/15 text-emerald-600 dark:text-emerald-400'}`;
      document.getElementById('profile-cam-icon').className = `fa-solid fa-camera ${isOwner ? 'text-sky-500' : 'text-emerald-500'}`;
      document.getElementById('profile-save-btn').className = `px-5 py-2.5 rounded-xl text-white text-sm font-semibold shadow-md transition ${isOwner ? 'bg-sky-500 hover:bg-sky-600 shadow-sky-500/20' : 'bg-emerald-500 hover:bg-emerald-600 shadow-emerald-500/20'}`;
    }

    document.getElementById('owner-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const isOwner = state.currentUser?.role === 'owner';
      if (isOwner) {
        const payload = { konter: document.getElementById('owner-konter').value.trim(), name: document.getElementById('owner-name').value.trim(), password: document.getElementById('owner-password').value, photo: document.getElementById('owner-photo-data').value || '' };
        setLoading(true, 'Menyimpan profil owner...');
        try {
          const res = await callBackend('saveOwnerProfile', payload);
          if (res.ok) { state.owner = { ...state.owner, ...payload }; state.currentUser.name = payload.name; updateHeaderUser(); showToast('Profil Owner diperbarui!'); }
        } finally { setLoading(false); }
      } else {
        const existing = state.employees.find(x => x.username === state.currentUser.username) || {};
        const emp = { ...existing, username: state.currentUser.username, name: document.getElementById('owner-name').value.trim(), password: document.getElementById('owner-password').value, shift: document.getElementById('profile-shift').value, photo: document.getElementById('owner-photo-data').value || '', active: existing.active !== false, konter: state.owner.konter || 'DZ Cell', createdByOwner: state.owner.name, isSelfProfileUpdate: true };
        setLoading(true, 'Menyimpan profil admin...');
        try {
          const res = await callBackend('saveAdminAccount', emp, state.currentUser.role);
          if (res.ok) {
            const idx = state.employees.findIndex(x => x.username === emp.username);
            if (idx >= 0) state.employees[idx] = { ...state.employees[idx], ...emp };
            state.currentUser.name = emp.name; state.currentUser.shift = emp.shift;
            updateHeaderUser(); showToast('Profil Admin diperbarui!');
          } else { showToast(res?.error || 'Gagal menyimpan profil.', 'error'); }
        } finally { setLoading(false); }
      }
    });

    function renderAdmins() {
      const isOwner = state.currentUser?.role === 'owner';
      const titleEl = document.getElementById('admins-view-title');
      const subEl = document.getElementById('admins-view-subtitle');
      const addBtn = document.getElementById('btn-add-admin');
      if (titleEl) titleEl.textContent = isOwner ? 'Manajemen Akun Admin' : 'Daftar Semua Admin';
      if (subEl) subEl.textContent = isOwner ? 'Kelola staf yang dapat mencatat transaksi harian' : 'Menampilkan seluruh akun admin terdaftar (hanya lihat)';
      if (addBtn) { addBtn.classList.toggle('hidden', !isOwner); addBtn.classList.toggle('flex', isOwner); }
      const grid = document.getElementById('admins-grid');
      if (!state.employees.length) {
        grid.innerHTML = `<div class="col-span-full p-8 text-center rounded-2xl border border-dashed border-slate-300 dark:border-slate-700 text-slate-400">Belum ada akun admin.${isOwner ? ' Klik "Tambah Admin" untuk membuat.' : ''}</div>`;
        return;
      }
      grid.innerHTML = state.employees.map(emp => {
        const isMe = state.currentUser?.username === emp.username;
        return `<div class="p-5 rounded-2xl bg-white dark:bg-slate-900 border ${isMe ? 'border-emerald-400/70 ring-1 ring-emerald-400/30' : 'border-slate-200 dark:border-slate-800'} shadow-sm flex flex-col justify-between gap-4">
          <div class="flex items-start justify-between gap-3">
            <div class="flex items-center gap-3">
              <div class="w-11 h-11 rounded-xl bg-emerald-500/15 text-emerald-600 dark:text-emerald-400 font-bold flex items-center justify-center overflow-hidden shrink-0">
                ${emp.photo ? `<img src="${emp.photo}" alt="${emp.name}" class="w-full h-full object-cover" />` : (emp.name || emp.username).slice(0, 2).toUpperCase()}
              </div>
              <div>
                <div class="flex items-center gap-1.5"><h4 class="font-bold text-sm">${emp.name}</h4>${isMe ? '<span class="px-1.5 py-0.5 rounded bg-emerald-500 text-white text-[9px] font-bold uppercase">Anda</span>' : ''}</div>
                <p class="text-xs text-slate-500 dark:text-slate-400">@${emp.username} • Shift ${emp.shift || '-'}</p>
              </div>
            </div>
            <span class="px-2.5 py-1 rounded-full text-[11px] font-semibold ${emp.active ? 'bg-emerald-500/10 text-emerald-600 dark:text-emerald-400' : 'bg-rose-500/10 text-rose-500'}">${emp.active ? 'Aktif' : 'Nonaktif'}</span>
          </div>
          ${isOwner ? `<div class="flex gap-2 pt-3 border-t border-slate-200 dark:border-slate-800">
            <button onclick="openAdminModal('${emp.username}')" class="flex-1 py-2 rounded-xl bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-xs font-semibold transition"><i class="fa-solid fa-pen mr-1"></i>Edit</button>
            <button onclick="confirmDeleteAdmin('${emp.username}')" class="flex-1 py-2 rounded-xl bg-rose-500/10 hover:bg-rose-500/20 text-rose-600 dark:text-rose-400 text-xs font-semibold transition"><i class="fa-solid fa-trash mr-1"></i>Hapus</button>
          </div>` : ''}
        </div>`;
      }).join('');
    }

    function openAdminModal(username = '') {
      if (state.currentUser?.role !== 'owner') return showToast('Akses ditolak: hanya Owner yang dapat mengelola akun admin.', 'error');
      const modal = document.getElementById('admin-modal'), uInput = document.getElementById('admin-username');
      document.getElementById('admin-photo-input').value = '';
      if (username) {
        const emp = state.employees.find(e => e.username === username);
        document.getElementById('admin-modal-title').textContent = 'Edit Akun Admin';
        uInput.value = emp.username; uInput.readOnly = true;
        document.getElementById('admin-name').value = emp.name; document.getElementById('admin-password').value = emp.password;
        document.getElementById('admin-shift').value = emp.shift || 'Pagi'; document.getElementById('admin-active').checked = emp.active !== false;
        setPhotoPreview('admin', emp.photo || '', emp.name || emp.username);
      } else {
        document.getElementById('admin-modal-title').textContent = 'Tambah Akun Admin';
        uInput.value = ''; uInput.readOnly = false;
        document.getElementById('admin-name').value = ''; document.getElementById('admin-password').value = '';
        document.getElementById('admin-shift').value = 'Pagi'; document.getElementById('admin-active').checked = true;
        setPhotoPreview('admin', '', 'AD');
      }
      modal.classList.remove('hidden'); modal.classList.add('flex');
    }
    function closeAdminModal() { const m = document.getElementById('admin-modal'); m.classList.add('hidden'); m.classList.remove('flex'); }

    document.getElementById('admin-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      if (state.currentUser?.role !== 'owner') return showToast('Akses ditolak: hanya Owner yang dapat menyimpan akun admin.', 'error');
      const emp = {
        username: document.getElementById('admin-username').value.trim().toLowerCase(),
        name: document.getElementById('admin-name').value.trim(),
        password: document.getElementById('admin-password').value,
        shift: document.getElementById('admin-shift').value,
        active: document.getElementById('admin-active').checked,
        photo: document.getElementById('admin-photo-data').value || '',
        konter: state.owner.konter || 'DZ Cell',
        createdByOwner: state.owner.name
      };
      setLoading(true, 'Menyimpan akun admin...');
      try {
        const res = await callBackend('saveAdminAccount', emp, state.currentUser.role);
        if (res.ok) {
          const idx = state.employees.findIndex(x => x.username === emp.username);
          if (idx >= 0) state.employees[idx] = { ...state.employees[idx], ...emp };
          else state.employees.push(emp);
          if (state.currentUser?.username === emp.username) updateHeaderUser();
          showToast('Akun admin disimpan!'); closeAdminModal(); renderAdmins();
        } else { showToast(res?.error || 'Gagal menyimpan akun admin.', 'error'); }
      } finally { setLoading(false); }
    });

    function confirmDeleteAdmin(username) {
      if (state.currentUser?.role !== 'owner') return showToast('Akses ditolak: hanya Owner yang dapat menghapus akun admin.', 'error');
      openConfirmModal(`Hapus akun admin "@${username}"?`, async () => {
        setLoading(true, 'Menghapus akun admin...');
        try {
          const res = await callBackend('deleteAdminAccount', username, state.currentUser.role);
          if (res.ok) { state.employees = state.employees.filter(e => e.username !== username); showToast('Akun admin dihapus.'); renderAdmins(); }
        } finally { setLoading(false); }
      });
    }

    let confirmCallback = null;
    function openConfirmModal(msg, onYes) {
      document.getElementById('confirm-message').textContent = msg; confirmCallback = onYes;
      const modal = document.getElementById('confirm-modal'); modal.classList.remove('hidden'); modal.classList.add('flex');
    }
    function closeConfirmModal() {
      const modal = document.getElementById('confirm-modal'); modal.classList.add('hidden'); modal.classList.remove('flex'); confirmCallback = null;
    }
    document.getElementById('confirm-yes-btn').addEventListener('click', () => { const cb = confirmCallback; closeConfirmModal(); if (cb) cb(); });

    window.addEventListener('DOMContentLoaded', init);
