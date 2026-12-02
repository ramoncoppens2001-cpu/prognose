(async () => {
  const p = Object.fromEntries(location.hash.slice(1).split('&').map(s => s.split('=')));
  try {
    localStorage.clear(); S.hist = null;
    if (p.hist){ for (const naam of ['Prognose 12 2022 - geanonimiseerd.xlsx', 'Prognose 12 2023 - geanonimiseerd.xlsx', 'Prognose 12 2024 - geanonimiseerd.xlsm', 'Prognose 12 2025 - geanonimiseerd.xlsm']) histVerwerk(leesXlsx(await haal(naam), naam)); }
    if (p.bron === 'echt'){ const naam = decodeURIComponent(p.bestand || 'Prognose 2026 - geanonimiseerd.xlsm'); const wb = leesXlsx(await haal(naam), naam); start(wb, null, 'tab'); }
    else laadVoorbeeld();
    naarStap(p.stap || 'data');
    if (p.na) (0, eval)(decodeURIComponent(p.na));
    if (p.alleen){ const el = document.querySelector(decodeURIComponent(p.alleen)); document.querySelectorAll('#s-data .blad > *').forEach(x => { if (x !== el && !x.contains(el)) x.style.display = 'none'; }); document.querySelector('.voetbalk').style.display = 'none'; }
  } catch (e) { document.body.insertAdjacentHTML('afterbegin', '<pre style="background:#fee;position:fixed;z-index:999;top:0">' + e.stack + '</pre>'); }
  try { localStorage.clear(); } catch (e) {}
})();
