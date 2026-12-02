// Versie 2.7: startscherm, Instellingen, geen rapport/export meer. Vaste uitkomsten van de voorbeelddata en de 2026-kopie.
(async () => {
  try {
    zeg('versie ' + VERSIE.nr + ' build ' + BUILD + ' | afgeschermd ' + AFGESCHERMD + ' | pad ' + (BRON_BESTAND ? 'ja (' + BRON_BESTAND.length + ' tekens)' : 'nee'));
    zeg('start: stap ' + S.stap + ' | stappen verborgen ' + document.querySelector('#stappen').classList.contains('verborgen') + ' | instellingen verborgen ' + document.querySelector('#knopInst').classList.contains('verborgen')
      + ' | knop openen ' + !!document.querySelector('[data-open-bron]') + ' | voetbalk verborgen ' + document.querySelector('#s-data .voetbalk').classList.contains('verborgen'));
    zeg('weg: rapport-scherm ' + !document.querySelector('#s-rapport') + ' | excel-knoppen ' + document.querySelectorAll('[data-excel]').length + ' | functies ' + ['exporteerExcel','bouwRapport','histDownload','diagDownload','R'].filter(n => { try { return typeof eval(n) !== 'undefined'; } catch(e){ return false; } }).join(',') + ' (moet leeg)');
    laadVoorbeeld();
    zeg('na voorbeeld: stap ' + S.stap + ' | VOORBEELD: ' + vast());
    zeg('instteller "' + document.querySelector('#instTeller').textContent + '" | wijz zichtbaar ' + !document.querySelector('#knopWijz').classList.contains('verborgen'));
    stappen();
    document.querySelector('#knopInst').click(); zeg('tandwiel: stap ' + S.stap + ' | kop ' + document.querySelector('#dataBlad h1').innerText + ' | knoppen ' + [...document.querySelectorAll('#dataBlad .dataintro button')].map(b => b.innerText).join('/'));
    document.querySelector('#knopInst').click(); zeg('tandwiel terug: stap ' + S.stap);
    naarStap('pijplijn'); document.querySelector('#knopInst').click(); document.querySelector('#knopNaarOverzicht').click(); zeg('voetknop terug: stap ' + S.stap);
    toonHandleiding(); const h = document.querySelector('#vensters').innerText;
    zeg('handleiding: Instellingen ' + /Instellingen/.test(h) + ' | rapport weg ' + !/rapport|Excel-export|downloaden/i.test(h) + ' | Data-stap weg ' + !/Data-stap/.test(h)); sluitVenster();
    toonOver(); zeg('over: ' + document.querySelector('#vensters .vkop p').innerText); sluitVenster();
    // opslag dicht, zoals in SharePoint: de melding
    const wb = leesXlsx(await haal('Prognose 2026 - geanonimiseerd.xlsm'), 'proef.xlsx');
    start(wb, null, 'bestand'); zeg('2026: regels ' + S.m.regels.length + ' | inv ' + optellen(S.m.regels).tot.inv.toFixed(0) + ' | raam ' + (S.m.raam ? S.m.raam.afspraken.length + '/' + S.m.raam.notities.length : '-') + ' | stand "' + S.stand + '"');
  } catch (e) { zeg('FOUT ' + e.message + '\n' + e.stack); }
  klaar();
})();

