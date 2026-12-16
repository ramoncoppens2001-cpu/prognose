// Versie 2.8.2 (build c): gefactureerd = som van de kolom Invoiced amount, bij elke status (zoals Excel).
(async () => {
  try {
    zeg('versie ' + VERSIE.nr + ' build ' + BUILD);
    laadVoorbeeld();
    zeg('VOORBEELD: ' + vast());
    const ex = S.m.regels.filter(o => o.invExtra);
    zeg('extra: ' + ex.length + ' regels, samen ' + ex.reduce((s,o)=>s+o.invExtra,0).toFixed(2) + ' | statussen ' + [...new Set(ex.map(o=>o.statusTekst))].join('/') + ' | rijen ' + ex.map(o=>o.rij).join(','));
    const kolom = S.m.regels.filter(o => o.invoiced && o.factuurdatum && o.factuurdatum.getUTCFullYear() === S.m.jaar).reduce((s,o)=>s+o.invoiced,0);
    zeg('som kolom Invoiced amount (datum in jaar) ' + kolom.toFixed(2) + ' | tool inv ' + optellen(S.m.regels).tot.inv.toFixed(2));
    const t = groepeer(S.m.regels,'team').reduce((s,g)=>s+g.inv,0); zeg('per team inv samen ' + t.toFixed(2));
    stappen();
    popGefactureerd(document.querySelector('.tinfo') || document.body); zeg('pop ok ' + /som van de kolom/.test(document.querySelector('#pop').innerText));
    toonHandleiding(); sluitVenster();
    const wb = leesXlsx(await haal('Prognose 2026 - geanonimiseerd.xlsm'), 'proef.xlsx');
    start(wb, null, 'bestand'); const a = optellen(S.m.regels);
    const k2 = S.m.regels.filter(o => o.invoiced && o.factuurdatum && o.factuurdatum.getUTCFullYear() === S.m.jaar).reduce((s,o)=>s+o.invoiced,0);
    zeg('2026 kopie: regels ' + S.m.regels.length + ' | inv ' + a.tot.inv.toFixed(2) + ' | som kolom ' + k2.toFixed(2) + ' | sec ' + a.tot.sec.toFixed(0) + ' | acc ' + a.tot.acc.toFixed(0) + ' | aansluiting afwijk ' + (aansluiting(S.m)||{}).afwijk);
  } catch (e) { zeg('FOUT ' + e.message + '\n' + e.stack); }
  klaar();
})();
