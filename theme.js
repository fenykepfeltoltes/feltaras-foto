/* A téma már betöltéskor (villanás nélkül); az app a Beállításokban írja. v0.5.4: külön fájlban, a CSP miatt
   (a tartalombiztonsági szabály nem enged az oldalba ágyazott szkriptet). */
try { document.documentElement.dataset.theme = localStorage.getItem('ts-theme') || 'light'; }
catch (e) { document.documentElement.dataset.theme = 'light'; }
