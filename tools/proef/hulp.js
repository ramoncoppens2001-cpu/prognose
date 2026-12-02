window.requestAnimationFrame = cb => setTimeout(() => cb(performance.now()), 0);   // zonder venster tekent Chrome niet altijd een beeld
const __uit = [];
const zeg = (...a) => __uit.push(a.join(' '));
const haal = naam => new Promise((ok, mis) => { const x = new XMLHttpRequest(); x.open('GET', '../../voorbeelden/' + encodeURIComponent(naam)); x.responseType = 'arraybuffer'; x.onload = () => ok(x.response); x.onerror = () => mis(new Error('kan ' + naam + ' niet laden')); x.send(); });
const klaar = () => { zeg('diag fouten: ' + DIAG.fouten.length + (DIAG.fouten.length ? ' ' + JSON.stringify(DIAG.fouten.map(f => f.t || f.bericht || f)).slice(0, 600) : '')); zeg('paginafouten: ' + JSON.stringify(window.__fouten)); try { localStorage.clear(); } catch (e) {} document.getElementById('testuit').textContent = __uit.join('\n'); if (parent !== window) parent.postMessage(__uit.join('\n'), '*'); };
const vast = () => { const a = optellen(S.m.regels); const an = aansluiting(S.m); return 'regels ' + S.m.regels.length + ' | inv ' + a.tot.inv.toFixed(2) + ' | sec ' + a.tot.sec.toFixed(2) + ' | acc ' + a.tot.acc.toFixed(2) + ' | totaal ' + a.totaal.toFixed(2) + ' | aansluiting afwijk ' + (an ? an.afwijk : 'geen') + ' | aandacht ' + controleGroepen(S.ctrl).map(g => g.code + ':' + g.regels.map(o => o.rij).join(',')).join(';'); };
const stappen = () => { for (const st of STAPPEN){ if ((st === 'wijzigingen' && !S.wijz) || (st === 'raam' && !S.m.raam)) continue; naarStap(st); zeg('  stap ' + st + ': ' + document.querySelector('#s-' + st).innerText.length + ' tekens, breedte ' + document.documentElement.scrollWidth + '/' + innerWidth); } };


