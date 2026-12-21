// ==UserScript==
// @name         ATS All Add-on WebApp SAP 
// @namespace    http://tampermonkey.net/
// @version      1.1.2
// @description  Tutti gli script della WebApp in un solo file: moduli separati, attivabili dal menu utente, plant e preferenze salvati su Drive
// @author       Daniele Izzo
// @match        http://172.18.20.20/*
// @match        http://172.18.20.20:8095/*
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @require      https://cdn.jsdelivr.net/npm/papaparse@5.3.0/papaparse.min.js
// @grant        GM_xmlhttpRequest
// @grant        GM_download
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_registerMenuCommand
// @grant        unsafeWindow
// @connect      script.google.com
// @connect      script.googleusercontent.com
// @connect      docs.google.com
// @connect      googleusercontent.com
// ==/UserScript==
/* global XLSX, Papa, vds, grn */

(function () {
'use strict';

/* ################################################################
   1. CONFIGURAZIONE  (l'unica parte da toccare di solito)
################################################################ */

// URL /exec della Web App creata con Config_AddOn.gs.
// Finché resta vuoto, la configurazione viene salvata solo su questo PC.
const CONFIG_API_URL = 'https://script.google.com/macros/s/AKfycbztr1u8z684KanMMYzl-qSonwbg9En4PtJBsMZBSCBZcCj1p2RpLmxYCyT6OFLZf6AldQ/exec';

// Campi che cambiano da un magazzino all'altro. Nuovo plant = nuova voce qui.
const PLANTS = {
    CE71: {
        magazzino: '71',
        email:     'OperativoBollettazione71@atsgruppo.eu',
        bp:        '',                          // Business Partner preselezionato
        commessa:  ''                           // Commessa preselezionata
    },
    CE14: {
        magazzino: '14',
        email:     'OperativoBollettazione14@atsgruppo.eu',
        bp:        'C000021 – FASTWEB SPA',
        commessa:  'VODAFONE-NTD'
    }
};

/* ################################################################
   2. CONFIG DI POSTAZIONE  (copia locale + Drive)
################################################################ */
const AddOn = (function () {
    const K_CFG = 'addon_config', K_PEND = 'addon_da_inviare', K_SYNC = 'addon_ultima_sync';
    const SYNC_OGNI = 10 * 60 * 1000;
    const driveAttivo = /^https:\/\/script\.google\.com\//.test(CONFIG_API_URL);

    const leggi = () => Object.assign({ postazione: '', plant: '', moduli: {} }, GM_getValue(K_CFG, null) || {});
    let cfg = leggi();
    let revisione = 0; // aumenta a ogni salvataggio: scarta le letture Drive partite prima

    function chiamaDrive(method, body) {
        return new Promise((resolve, reject) => {
            GM_xmlhttpRequest({
                method,
                url: CONFIG_API_URL,
                headers: body ? { 'Content-Type': 'application/json' } : {},
                data: body ? JSON.stringify(body) : undefined,
                timeout: 15000,
                onload: res => {
                    let r;
                    try { r = JSON.parse(res.responseText); }
                    catch (e) { return reject(new Error('risposta non valida dalla Apps Script')); }
                    if (r.success) resolve(r); else reject(new Error(r.error || 'errore Apps Script'));
                },
                onerror: () => reject(new Error('errore di rete')),
                ontimeout: () => reject(new Error('timeout'))
            });
        });
    }

    const leggiPostazioni = async () => (await chiamaDrive('GET')).postazioni || {};

    async function inviaADrive() {
        if (!driveAttivo) return false;
        const mia = revisione;
        await chiamaDrive('POST', { postazione: cfg.postazione, plant: cfg.plant, moduli: cfg.moduli });
        if (mia === revisione) GM_setValue(K_PEND, false);
        return true;
    }

    // Salva subito in locale, poi su Drive. Se Drive non risponde, ritenta al prossimo caricamento.
    async function salva(nuova) {
        revisione++;
        cfg = { postazione: nuova.postazione, plant: nuova.plant, moduli: nuova.moduli };
        GM_setValue(K_CFG, cfg);
        GM_setValue(K_PEND, true);
        return inviaADrive();
    }

    // Il file su Drive comanda: se lo modifichi a mano, la postazione si allinea
    // (la modifica vale dal caricamento di pagina successivo).
    async function sincronizza() {
        if (!driveAttivo || !cfg.postazione) return;
        if (GM_getValue(K_PEND, false)) { await inviaADrive(); return; }
        if (Date.now() - GM_getValue(K_SYNC, 0) < SYNC_OGNI) return;
        const mia = revisione;
        const remota = (await leggiPostazioni())[cfg.postazione];
        if (mia !== revisione || GM_getValue(K_PEND, false)) return;
        GM_setValue(K_SYNC, Date.now());
        if (!remota) { await inviaADrive(); return; }
        GM_setValue(K_CFG, { postazione: cfg.postazione, plant: remota.plant || cfg.plant, moduli: remota.moduli || {} });
    }

    return {
        driveAttivo, leggiPostazioni, salva, sincronizza,
        config: () => cfg,           // quella in uso in questa pagina
        configSalvata: leggi,        // l'ultima salvata
        moduloAttivo: id => cfg.moduli[id] !== false, // i moduli nuovi nascono attivi
        profiloPlant: () => PLANTS[cfg.plant] || null,
        apriPannello: () => {}                        // assegnata nella sezione 4
    };
})();

/* ################################################################
   3. MODULI  (ognuno isolato: stesso codice degli script originali)
################################################################ */
const MODULI = [];


/* ================================================================================
   MODULO: GRN: Estrazione MOD + Etichette 10x10 / 10x5   (origine: 36.0)
================================================================================ */
MODULI.push({
id: 'grn-mod',
nome: 'GRN: Estrazione MOD + Etichette 10x10 / 10x5',
descrizione: 'Export seriali e lotti, etichette, CDC, ubicazioni, ricerca righe, export alla conferma',
pagine: ['http://172.18.20.20/GRN/*', 'http://172.18.20.20:8095/GRN/*'],
avvia() {
/* global grn */

(function () {
    'use strict';

    function sleep(ms) {
        return new Promise(res => setTimeout(res, ms));
    }
    // ===== DOWNLOAD CSV GOOGLE SHEET (GM_xmlhttpRequest, senza proxy) =====
    // Va diretto a docs.google.com: niente CORS e usa la sessione Google del browser
    function gmGetSheetCsv(url) {
        return new Promise((resolve, reject) => {
            GM_xmlhttpRequest({
                method: 'GET',
                url,
                headers: { 'Cache-Control': 'no-cache' },
                onload: res => {
                    const txt = res.responseText || '';
                    if (res.status !== 200) return reject(new Error(`HTTP ${res.status} su ${url}`));
                    if (/^\s*<(!doctype|html)/i.test(txt)) return reject(new Error('Risposta HTML (login Google?): foglio non accessibile'));
                    resolve(txt);
                },
                onerror: () => reject(new Error(`Errore di rete su ${url}`)),
                ontimeout: () => reject(new Error(`Timeout su ${url}`)),
                timeout: 20000
            });
        });
    }
    // ===== CACHE CDC DA GOOGLE SHEET =====
let cdcMapCache = null;
let cdcMapLoading = false;
let cdcMapTimestamp = 0;
const CDC_CACHE_TTL = 5 * 60 * 1000;
let reapplySearchFn = null;

async function loadCdcMap(forceRefresh = false) {
    const now = Date.now();
    if (cdcMapCache && !forceRefresh && (now - cdcMapTimestamp) < CDC_CACHE_TTL) {
        return cdcMapCache;
    }
    if (cdcMapLoading) {
        await new Promise(res => {
            const check = setInterval(() => {
                if (!cdcMapLoading) { clearInterval(check); res(); }
            }, 200);
        });
        return cdcMapCache;
    }
    cdcMapLoading = true;
    const sheetId = '15GNL3FmZVNyK9kjl5G0nHp2OBQlhgaSUMW9C5hRFZIQ';
    const gid = '894500886';
    const driveUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=csv&gid=${gid}&t=${now}`;
    return new Promise((resolve) => {
        gmGetSheetCsv(driveUrl)
            .then(csvText => {
                const map = {};
                const lines = csvText.split('\n');
                lines.forEach((line, idx) => {
                    if (idx === 0) return;
                    const cols = [];
                    let current = '';
                    let inQuotes = false;
                    for (let i = 0; i < line.length; i++) {
                        const ch = line[i];
                        if (ch === '"') { inQuotes = !inQuotes; }
                        else if (ch === ',' && !inQuotes) { cols.push(current.trim()); current = ''; }
                        else { current += ch; }
                    }
                    cols.push(current.trim());
                    const po = (cols[0] || '').replace(/^"|"$/g, '').trim();
                    const cdc = (cols[1] || '').replace(/^"|"$/g, '').trim();
                    if (po) map[po] = cdc;
                });
                cdcMapCache = map;
                cdcMapTimestamp = Date.now();
                cdcMapLoading = false;
                console.log('✅ CDC Map caricata:', Object.keys(map).length, 'voci');
                resolve(map);
            })
            .catch(err => {
                console.warn('⚠️ Errore caricamento CDC map:', err);
                cdcMapCache = cdcMapCache || {};
                cdcMapLoading = false;
                resolve(cdcMapCache);
            });
    });
}

// ===== UBICAZIONI DA GOOGLE SHEET (colonna B "Codice ubicazione") =====
const UBI_SHEET_ID = '1QIJ3gxABnQCxJV7m41Ze5TexYUQwmcdn8pmnULCBNEo';
const UBI_GID = '0';
let ubiListPromise = null;

function parseCsvLine(line) {
    const cols = [];
    let cur = '', inQ = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') {
            if (inQ && line[i + 1] === '"') { cur += '"'; i++; }
            else inQ = !inQ;
        } else if (ch === ',' && !inQ) { cols.push(cur); cur = ''; }
        else cur += ch;
    }
    cols.push(cur);
    return cols.map(c => c.trim());
}

function loadUbicazioni(forceRefresh = false) {
    if (ubiListPromise && !forceRefresh) return ubiListPromise;
    const driveUrl = `https://docs.google.com/spreadsheets/d/${UBI_SHEET_ID}/export?format=csv&gid=${UBI_GID}&t=${Date.now()}`;
    ubiListPromise = gmGetSheetCsv(driveUrl)
        .then(txt => {
            const seen = new Set();
            const list = [];
            txt.split(/\r?\n/).forEach((line, i) => {
                if (i === 0 || !line.trim()) return; // salta intestazione
                const codice = parseCsvLine(line)[1] || '';
                if (codice && !seen.has(codice)) { seen.add(codice); list.push(codice); }
            });
            console.log('✅ Ubicazioni caricate:', list.length);
            return list;
        })
        .catch(err => {
            console.warn('⚠️ Errore caricamento ubicazioni:', err);
            ubiListPromise = null; // riprova al prossimo click
            return [];
        });
    return ubiListPromise;
}

function setUbicazioneBtn(btn, valore) {
    btn.dataset.ubi = valore || '';
    btn.textContent = valore || '📍Ubicazione';
    btn.title = valore ? `Ubicazione: ${valore} (clic per cambiare)` : 'Inserisci ubicazione';
    btn.style.borderColor = valore ? '#28a745' : '#6c757d';
}

// Popup di ricerca (case sensitive) sulla colonna "Codice ubicazione"
async function apriSceltaUbicazione(btn, storageKey, onScelta) {
    document.getElementById('ubi-overlay')?.remove();

    const overlay = document.createElement('div');
    overlay.id = 'ubi-overlay';
    overlay.style.cssText = 'position:fixed; inset:0; background:rgba(0,0,0,.5); z-index:99999; display:flex; align-items:flex-start; justify-content:center; padding-top:8vh;';

    const box = document.createElement('div');
    box.style.cssText = 'background:#fff; border-radius:8px; width:92vw; max-width:420px; max-height:80vh; display:flex; flex-direction:column; font-family:system-ui,sans-serif; box-shadow:0 6px 20px rgba(0,0,0,.3);';
    box.innerHTML = `
        <div style="padding:10px; border-bottom:1px solid #ddd; display:flex; gap:6px; align-items:center;">
            <input id="ubi-search" type="text" autocomplete="off" placeholder="Cerca ubicazione (maiuscole/minuscole contano)"
                   style="flex:1; padding:8px 10px; font-size:16px; border:2px solid #17a2b8; border-radius:6px; box-sizing:border-box; outline:none;">
            <button id="ubi-close" style="padding:6px 10px; font-size:18px; border:none; background:#eee; border-radius:6px; cursor:pointer;">✖</button>
        </div>
        <div id="ubi-info" style="padding:4px 10px; font-size:12px; color:#666;">Caricamento…</div>
        <ul id="ubi-list" style="list-style:none; margin:0; padding:0; overflow-y:auto; flex:1;"></ul>
        <div style="padding:8px 10px; border-top:1px solid #ddd; text-align:right;">
            <button id="ubi-clear" style="padding:6px 12px; font-size:14px; border:none; background:#dc3545; color:#fff; border-radius:6px; cursor:pointer;">Rimuovi ubicazione</button>
        </div>`;
    overlay.appendChild(box);
    document.body.appendChild(overlay);

    const input = box.querySelector('#ubi-search');
    const ul = box.querySelector('#ubi-list');
    const info = box.querySelector('#ubi-info');
    const close = () => overlay.remove();
    const scegli = valore => {
        setUbicazioneBtn(btn, valore);
        if (valore) sessionStorage.setItem(storageKey, valore);
        else sessionStorage.removeItem(storageKey);
        close();
        if (typeof onScelta === 'function') onScelta(valore);
    };

    overlay.addEventListener('click', e => { if (e.target === overlay) close(); });
    box.querySelector('#ubi-close').onclick = close;
    box.querySelector('#ubi-clear').onclick = () => scegli('');
    input.value = btn.dataset.ubi || '';
    setTimeout(() => { input.focus(); input.select(); }, 50);

    const lista = await loadUbicazioni();
    const MAX = 200;
    let risultati = [];

    const render = () => {
        const q = input.value.trim();
        risultati = q ? lista.filter(u => u.includes(q)) : lista; // case sensitive
        info.textContent = lista.length === 0
            ? '⚠️ Lista ubicazioni non disponibile'
            : `${risultati.length} risultati${risultati.length > MAX ? ` (mostrati i primi ${MAX})` : ''}`;
        ul.innerHTML = '';
        risultati.slice(0, MAX).forEach(u => {
            const li = document.createElement('li');
            li.textContent = u;
            li.style.cssText = 'padding:10px 12px; font-size:16px; border-bottom:1px solid #eee; cursor:pointer;';
            if (u === btn.dataset.ubi) li.style.background = '#e8f5e9';
            li.onclick = () => scegli(u);
            ul.appendChild(li);
        });
    };

    input.addEventListener('input', render);
    input.addEventListener('keydown', e => {
        if (e.key === 'Escape') close();
        if (e.key === 'Enter' && risultati.length > 0) {
            e.preventDefault();
            // Enter: corrispondenza esatta se presente, altrimenti il primo risultato
            const q = input.value.trim();
            scegli(risultati.includes(q) ? q : risultati[0]);
        }
    });
    render();
}



    async function waitForSerials(timeout = 10000) {
        let elapsed = 0, interval = 500;
        while (document.querySelectorAll("div[id^='dropdown-'] ul > li").length === 0 && elapsed < timeout) {
            await sleep(interval);
            elapsed += interval;
        }
    }

function toCSV(rows) {
    const escape = v => {
        const str = String(v ?? '');
        return `"=""${str.replace(/"/g, '""')}"""`;
    };

    const header = rows[0].map(v => `"${String(v ?? '').replace(/"/g, '""')}"`).join(';');
    const dataRows = rows.slice(1).map(r => r.map(escape).join(';')).join('\n');

    return 'sep=;\n' + header + '\n' + dataRows;
}

    function findDivTextByLabel(root, label) {
        const divs = root.querySelectorAll('div');
        for (const d of divs) {
            const t = (d.innerText || '').replace(/\s+/g, ' ').trim();
            if (t.startsWith(label)) {
                return t.slice(label.length).trim();
            }
        }
        return '';
    }

function getDataFromLi(li) {
    const dropdown = li.querySelector("div[id^='dropdown-']");
    if (dropdown) dropdown.style.display = 'block';

    let articolo = '';
    let codiceBP = '';
    let pn = '';

    const headerContainer = li.querySelector("div[style*='display: flex']");
    if (headerContainer) {
        const codeDiv = headerContainer.querySelector("div:nth-of-type(2)");
        if (codeDiv) {
            const txt = codeDiv.childNodes[0]?.textContent.trim() || '';
            const parts = txt.split('|').map(p => p.trim());
            if (parts.length >= 1) articolo = parts[0] || '';
            if (parts.length >= 2) {
                codiceBP = parts[1] || '';
                pn = parts[parts.length - 1] || '';
            }
        }
    }

    let descrizione = findDivTextByLabel(li, 'Descrizione:');
    if (descrizione.includes('Rif:')) {
        descrizione = descrizione.split('Rif:')[0].trim();
    }

    let riferimento = '';
    if (headerContainer) {
        const firstDiv = headerContainer.querySelector("div:first-child span b");
        if (firstDiv) {
            riferimento = firstDiv.textContent.trim();
        }
    }

    let riferimentoOrdine = '';
    const divRifOrd = Array.from(li.querySelectorAll('div')).find(d => d.querySelector('button[onclick*="modificaRiferimentoCliente"]'));
    if (divRifOrd) {
        const button = divRifOrd.querySelector('button');
        if (button && button.nextSibling) {
            riferimentoOrdine = (button.nextSibling.textContent || '').replace(/\s+/g,'').trim();
        }
    }

    let posizione = '';
    const divPosizione = Array.from(li.querySelectorAll('div')).find(d => {
        const strongTag = d.querySelector('b, strong');
        return strongTag && /Posizione:/i.test(strongTag.textContent);
    });
    if (divPosizione) {
        const match = divPosizione.textContent.match(/Posizione:\s*(.+)/i);
        if (match) posizione = match[1].trim();
    }

    let cdc = '';
    const divCDC = Array.from(li.querySelectorAll('div')).find(d => {
        const text = (d.innerText || '').replace(/\s+/g, ' ').trim();
        return text.startsWith('CDC :');
    });
    if (divCDC) {
        const text = divCDC.innerText.replace(/\s+/g, ' ').trim();
        cdc = text.slice('CDC :'.length).trim();
    }

    const serialRows = li.querySelectorAll("div[id^='dropdown-'] ul > li");
    const serials = [];

    serialRows.forEach(sr => {
        let quantita = '', seriale = '', stato = '';
        // ===== MODIFICA: rileva tipo (Seriale o Lotto) =====
        let tipo = 'Seriale'; // default

        // Esclude la sezione distinta nativa (bom-section-*): contiene "Lotto:" dei figli
        const isInBom = el => !!el.closest("[id^='bom-section-']");

        Array.from(sr.querySelectorAll('strong')).filter(str => !isInBom(str)).forEach(str => {
            const label = (str.textContent || '').toLowerCase();
            let parentText = (str.parentElement.innerText || '');
            str.parentElement.querySelectorAll('.ubi-btn').forEach(b => { parentText = parentText.replace(b.innerText || '', ''); });
            parentText = parentText.replace(/\s+/g, ' ').trim();

            if (label.includes('quantità') || label.includes('qtà')) {
                quantita = parentText.replace(/.*(?:Quantità|Qtà):?\s*/i, '').trim();
            }
            if (label.includes('seriale')) {
                tipo = 'Seriale';
                const m = parentText.match(/Seriale[\s:]+(.+?)(?=\s*Stato|$)/i);
                if (m) seriale = m[1].trim();
            }
            if (label.includes('lotto')) {
                tipo = 'Lotto';
                const m = parentText.match(/Lotto[\s:]+(.+?)(?=\s*Stato|$)/i);
                if (m) seriale = m[1].trim();
            }
            if (label.includes('stato logico')) {
                let statoTemp = parentText.replace(/.*Stato Logico:\s*/i, '').trim();
                if (statoTemp.includes('Ubicazione:')) {
                    statoTemp = statoTemp.split('Ubicazione:')[0].trim();
                }
                stato = statoTemp;
            }
        });

        if (!seriale) {
            const srClone = sr.cloneNode(true);
            srClone.querySelectorAll("[id^='bom-section-'], select, .ubi-cdc-box, .ubi-btn").forEach(b => b.remove());
            const txt = (srClone.textContent || '').replace(/[\u200B-\u200D\uFEFF]/g, '');
            const mS = txt.match(/Seriale[\s:]+(.+?)(?=\s*Stato|$)/i);
            const mL = txt.match(/Lotto[\s:]+(.+?)(?=\s*Stato|$)/i);
            if (mS) { seriale = mS[1].trim(); tipo = 'Seriale'; }
            else if (mL) { seriale = mL[1].trim(); tipo = 'Lotto'; }
        }

        if (seriale) {
            const cdcSelect = sr.querySelector('.cdc-select');
            const cdcValue = cdcSelect ? cdcSelect.value : '';
            const ubiValue = sr.querySelector('.ubi-btn')?.dataset.ubi || '';
            serials.push({ quantita, seriale, stato, ubicazioneDestinazione: ubiValue, cdc: cdcValue, tipo });
        }
    });

    return {
        pn, articolo, codiceBP, descrizione, riferimento, riferimentoOrdine,
        riferimentoPulito: riferimento ? riferimento.trim().substring(0, 4) : '',
        posizione, serials, cdc
    };
}

// ===== MODIFICA: estraiRighe restituisce rowsSeriali e rowsLotti separati =====
function estraiRighe() {
    const header = [
        'Part Number', 'Articolo', 'Codice BP', 'Descrizione',
        'Riferimento Riga', 'Riferimento Ordine', 'Quantità', 'Seriale', 'Stato Logico', 'UbicazioneDestinazione', 'UbicazionePrelievo'
    ];

    const outSeriali = [header];
    const outLotti   = [header];

    let ubicazionePrelievo = '';

    console.log('🔍 Cerco whsDefault...');

    let whsDefaultSpan = document.getElementById('whsDefault');
    console.log('Metodo 1 (getElementById):', whsDefaultSpan);

    if (!whsDefaultSpan) {
        whsDefaultSpan = document.querySelector('#whsDefault');
        console.log('Metodo 2 (querySelector):', whsDefaultSpan);
    }

    if (!whsDefaultSpan) {
        const allDivs = document.querySelectorAll('div');
        for (const div of allDivs) {
            if (div.innerHTML.includes('Magazzino')) {
                console.log('Trovato div con Magazzino:', div.innerHTML);
                const span = div.querySelector('span');
                if (span) {
                    whsDefaultSpan = span;
                    console.log('Trovato span dentro div Magazzino:', span);
                    break;
                }
            }
        }
    }

    if (whsDefaultSpan) {
        ubicazionePrelievo = whsDefaultSpan.textContent.trim();
        console.log(' Ubicazione Prelievo trovata:', ubicazionePrelievo);
    } else {
        console.warn('⚠️ Span whsDefault NON trovato con nessun metodo');
    }

    const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
    let totalSeriali = 0;
    let totalLotti = 0;

    righe.forEach(li => {
        const data = getDataFromLi(li);

        data.serials.forEach(seriale => {
            const row = [
                data.pn || '',
                data.articolo || '',
                data.codiceBP || '',
                data.descrizione,
                data.riferimentoPulito,
                data.riferimentoOrdine,
                seriale.quantita || '',
                seriale.seriale || '',
                seriale.stato || '',
                seriale.ubicazioneDestinazione || '',
                ubicazionePrelievo
            ];

            if (seriale.tipo === 'Lotto') {
                outLotti.push(row);
                totalLotti++;
            } else {
                outSeriali.push(row);
                totalSeriali++;
            }
        });
    });

    console.log(' Totale seriali esportati:', totalSeriali);
    console.log(' Totale lotti esportati:', totalLotti);
    console.log(' Ubicazione Prelievo finale:', ubicazionePrelievo);

    return { rowsSeriali: outSeriali, totalSeriali, rowsLotti: outLotti, totalLotti };
}

    function downloadExcel(rows, fileName) {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);

    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = range.s.r + 1; R <= range.e.r; ++R) {
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const addr = XLSX.utils.encode_cell({ r: R, c: C });
            if (!ws[addr]) continue;
            ws[addr].t = 's';
            ws[addr].v = String(ws[addr].v);
        }
    }

    ws['!cols'] = rows[0].map((_, c) => {
        const maxLen = Math.max(...rows.map(r => String(r[c] ?? '').length));
        return { wch: Math.min(maxLen + 2, 40) };
    });

    XLSX.utils.book_append_sheet(wb, ws, 'Seriali');

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob(
        [wbout],
        { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
    );

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.click();
    URL.revokeObjectURL(url);
}

// ===== MODIFICA: downloadCSV scarica file separati per Seriali e Lotti =====
async function downloadCSV() {
    await waitForSerials();
    const { rowsSeriali, totalSeriali, rowsLotti, totalLotti } = estraiRighe();

    if (totalSeriali === 0 && totalLotti === 0) {
        alert('Nessun seriale o lotto trovato!');
        return;
    }

    const commessa = document.querySelector('#commessaTestata')?.value || 'SenzaCommessa';
    const riferimento = document.querySelector('#Riferimento')?.value?.trim() || 'SenzaRif';
    const grnNumber = document.getElementById('numeroGRN')?.textContent?.trim() || '';
    const base = `${commessa} DDT Nr. ${riferimento}${grnNumber ? ' - GRN ' + grnNumber : ''}`;

    // --- FILE SERIALI ---
    if (totalSeriali > 0) {
        downloadExcel(rowsSeriali, `${base} - SERIALI.xlsx`);

        const csvSeriali = toCSV(rowsSeriali);
        GM_download({
            url: "data:text/csv;charset=utf-8," + encodeURIComponent(csvSeriali),
            name: `${base} - SERIALI.csv`,
            saveAs: true
        });

        // Invia a Google Drive
        const base64Seriali = btoa(unescape(encodeURIComponent(csvSeriali)));
        const scriptUrl = "https://script.google.com/macros/s/AKfycbzr0H4pihMD_EKLyzEEBRPLitb7K5ZNlr3mm5hyVj0KHryrPb9_3-Y7Zuy7wT9sNY_jTA/exec";
        GM_xmlhttpRequest({
            method: "POST",
            url: scriptUrl,
            headers: { "Content-Type": "application/json" },
            data: JSON.stringify({ fileName: `${base} - SERIALI.csv`, content: base64Seriali }),
            onload: function (response) {
                try {
                    const data = JSON.parse(response.responseText);
                    if (data.success) console.log("✅ SERIALI caricati su Drive:", data.url);
                    else console.error("❌ Errore Drive SERIALI:", data.error);
                } catch (err) {
                    console.log("⚠️ Risposta non JSON (SERIALI), upload presumibilmente completato.");
                }
            },
            onerror: function (err) {
                console.log("⚠️ Errore rete SERIALI verso Apps Script ignorato:", err);
            }
        });
    }

    // --- FILE LOTTI ---
    if (totalLotti > 0) {
        downloadExcel(rowsLotti, `${base} - LOTTI.xlsx`);

        const csvLotti = toCSV(rowsLotti);
        GM_download({
            url: "data:text/csv;charset=utf-8," + encodeURIComponent(csvLotti),
            name: `${base} - LOTTI.csv`,
            saveAs: true
        });

        // Invia a Google Drive
        const base64Lotti = btoa(unescape(encodeURIComponent(csvLotti)));
        const scriptUrl = "https://script.google.com/macros/s/AKfycbzr0H4pihMD_EKLyzEEBRPLitb7K5ZNlr3mm5hyVj0KHryrPb9_3-Y7Zuy7wT9sNY_jTA/exec";
        GM_xmlhttpRequest({
            method: "POST",
            url: scriptUrl,
            headers: { "Content-Type": "application/json" },
            data: JSON.stringify({ fileName: `${base} - LOTTI.csv`, content: base64Lotti }),
            onload: function (response) {
                try {
                    const data = JSON.parse(response.responseText);
                    if (data.success) console.log("✅ LOTTI caricati su Drive:", data.url);
                    else console.error("❌ Errore Drive LOTTI:", data.error);
                } catch (err) {
                    console.log("⚠️ Risposta non JSON (LOTTI), upload presumibilmente completato.");
                }
            },
            onerror: function (err) {
                console.log("⚠️ Errore rete LOTTI verso Apps Script ignorato:", err);
            }
        });
    }

    alert(`Estrazione completata!\nSeriali esportati: ${totalSeriali}\nLotti esportati: ${totalLotti}`);
}

    function printAllLabels() {
        const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
        if (righe.length === 0) {
            alert('Nessuna riga trovata!');
            return;
        }

        const allLabels = [];
        righe.forEach(li => {
            const data = getDataFromLi(li);
            data.serials.forEach(s => {
                allLabels.push({
                    codiceBP: data.codiceBP || '',
                    articolo: data.articolo || '',
                    po: data.riferimentoOrdine || data.riferimento || '',
                    pn: data.pn || '',
                    posizione: data.posizione || '',
                    seriale: s.seriale || '',
                    cdc: s.cdc || data.cdc || '',
                    ubicazioneDestinazione: s.ubicazioneDestinazione || ''
                });
            });
        });

        if (allLabels.length === 0) {
            alert('Nessun seriale trovato per la stampa delle etichette!');
            return;
        }

        printLabels(allLabels);
    }

    function getJsBarcodeLib() {
    return `
!function(t){var e={};function n(r){if(e[r])return e[r].exports;var o=e[r]={i:r,l:!1,exports:{}};return t[r].call(o.exports,o,o.exports,n),o.l=!0,o.exports}n.m=t,n.c=e,n.d=function(t,e,r){n.o(t,e)||Object.defineProperty(t,e,{enumerable:!0,get:r})},n.r=function(t){"undefined"!=typeof Symbol&&Symbol.toStringTag&&Object.defineProperty(t,Symbol.toStringTag,{value:"Module"}),Object.defineProperty(t,"__esModule",{value:!0})},n.t=function(t,e){if(1&e&&(t=n(t)),8&e)return t;if(4&e&&"object"==typeof t&&t&&t.__esModule)return t;var r=Object.create(null);if(n.r(r),Object.defineProperty(r,"default",{enumerable:!0,value:t}),2&e&&"string"!=typeof t)for(var o in t)n.d(r,o,function(e){return t[e]}.bind(null,o));return r},n.n=function(t){var e=t&&t.__esModule?function(){return t.default}:function(){return t};return n.d(e,"a",e),e},n.o=function(t,e){return Object.prototype.hasOwnProperty.call(t,e)},n.p="",n(n.s=15)}([function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});e.default=function t(e,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.data=e,this.text=n.text||e,this.options=n}},function(t,e,n){"use strict";var r;function o(t,e,n){return e in t?Object.defineProperty(t,e,{value:n,enumerable:!0,configurable:!0,writable:!0}):t[e]=n,t}Object.defineProperty(e,"__esModule",{value:!0});var i=e.SET_A=0,a=e.SET_B=1,u=e.SET_C=2,f=(e.SHIFT=98,e.START_A=103),c=e.START_B=104,s=e.START_C=105;e.MODULO=103,e.STOP=106,e.FNC1=207,e.SET_BY_CODE=(o(r={},f,i),o(r,c,a),o(r,s,u),r),e.SWAP={101:i,100:a,99:u},e.A_START_CHAR=String.fromCharCode(208),e.B_START_CHAR=String.fromCharCode(209),e.C_START_CHAR=String.fromCharCode(210),e.A_CHARS="[\0-_È-Ï]",e.B_CHARS="[ -È-Ï]",e.C_CHARS="(Ï*[0-9]{2}Ï*)",e.BARS=[11011001100,11001101100,11001100110,10010011e3,10010001100,10001001100,10011001e3,10011000100,10001100100,11001001e3,11001000100,11000100100,10110011100,10011011100,10011001110,10111001100,10011101100,10011100110,11001110010,11001011100,11001001110,11011100100,11001110100,11101101110,11101001100,11100101100,11100100110,11101100100,11100110100,11100110010,11011011e3,11011000110,11000110110,10100011e3,10001011e3,10001000110,10110001e3,10001101e3,10001100010,11010001e3,11000101e3,11000100010,10110111e3,10110001110,10001101110,10111011e3,10111000110,10001110110,11101110110,11010001110,11000101110,11011101e3,11011100010,11011101110,11101011e3,11101000110,11100010110,11101101e3,11101100010,11100011010,11101111010,11001000010,11110001010,1010011e4,10100001100,1001011e4,10010000110,10000101100,10000100110,1011001e4,10110000100,1001101e4,10011000010,10000110100,10000110010,11000010010,1100101e4,11110111010,11000010100,10001111010,10100111100,10010111100,10010011110,10111100100,10011110100,10011110010,11110100100,11110010100,11110010010,11011011110,11011110110,11110110110,10101111e3,10100011110,10001011110,10111101e3,10111100010,11110101e3,11110100010,10111011110,10111101110,11101011110,11110101110,11010000100,1101001e4,11010011100,1100011101011]},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});e.SIDE_BIN="101",e.MIDDLE_BIN="01010",e.BINARIES={L:["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"],G:["0100111","0110011","0011011","0100001","0011101","0111001","0000101","0010001","0001001","0010111"],R:["1110010","1100110","1101100","1000010","1011100","1001110","1010000","1000100","1001000","1110100"],O:["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"],E:["0100111","0110011","0011011","0100001","0011101","0111001","0000101","0010001","0001001","0010111"]},e.EAN2_STRUCTURE=["LL","LG","GL","GG"],e.EAN5_STRUCTURE=["GGLLL","GLGLL","GLLGL","GLLLG","LGGLL","LLGGL","LLLGG","LGLGL","LGLLG","LLGLG"],e.EAN13_STRUCTURE=["LLLLLL","LLGLGG","LLGGLG","LLGGGL","LGLLGG","LGGLLG","LGGGLL","LGLGLG","LGLGGL","LGGLGL"]},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=n(2);e.default=function(t,e,n){var o=t.split("").map((function(t,n){return r.BINARIES[e[n]]})).map((function(e,n){return e?e[t[n]]:""}));if(n){var i=t.length-1;o=o.map((function(t,e){return e<i?t+n:t}))}return o.join("")}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0);var a=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"encode",value:function(){for(var t="110",e=0;e<this.data.length;e++){var n=parseInt(this.data[e]).toString(2);n=u(n,4-n.length);for(var r=0;r<n.length;r++)t+="0"==n[r]?"100":"110"}return{data:t+="1001",text:this.text}}},{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]+$/)}}]),e}(((r=i)&&r.__esModule?r:{default:r}).default);function u(t,e){for(var n=0;n<e;n++)t="0"+t;return t}e.default=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0),a=(r=i)&&r.__esModule?r:{default:r},u=n(1);var f=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e);var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t.substring(1),n));return r.bytes=t.split("").map((function(t){return t.charCodeAt(0)})),r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return/^[\x00-\x7F\xC8-\xD3]+$/.test(this.data)}},{key:"encode",value:function(){var t=this.bytes,n=t.shift()-105,r=u.SET_BY_CODE[n];if(void 0===r)throw new RangeError("The encoding does not start with a start character.");!0===this.shouldEncodeAsEan128()&&t.unshift(u.FNC1);var o=e.next(t,1,r);return{text:this.text===this.data?this.text.replace(/[^\x20-\x7E]/g,""):this.text,data:e.getBar(n)+o.result+e.getBar((o.checksum+n)%u.MODULO)+e.getBar(u.STOP)}}},{key:"shouldEncodeAsEan128",value:function(){var t=this.options.ean128||!1;return"string"==typeof t&&(t="true"===t.toLowerCase()),t}}],[{key:"getBar",value:function(t){return u.BARS[t]?u.BARS[t].toString():""}},{key:"correctIndex",value:function(t,e){if(e===u.SET_A){var n=t.shift();return n<32?n+64:n-32}return e===u.SET_B?t.shift()-32:10*(t.shift()-48)+t.shift()-48}},{key:"next",value:function(t,n,r){if(!t.length)return{result:"",checksum:0};var o=void 0,i=void 0;if(t[0]>=200){i=t.shift()-105;var a=u.SWAP[i];void 0!==a?o=e.next(t,n+1,a):(r!==u.SET_A&&r!==u.SET_B||i!==u.SHIFT||(t[0]=r===u.SET_A?t[0]>95?t[0]-96:t[0]:t[0]<32?t[0]+96:t[0]),o=e.next(t,n+1,r))}else i=e.correctIndex(t,r),o=e.next(t,n+1,r);var f=i*n;return{result:e.getBar(i)+o.result,checksum:f+o.checksum}}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.mod10=function(t){for(var e=0,n=0;n<t.length;n++){var r=parseInt(t[n]);(n+t.length)%2==0?e+=r:e+=2*r%10+Math.floor(2*r/10)}return(10-e%10)%10},e.mod11=function(t){for(var e=0,n=[2,3,4,5,6,7],r=0;r<t.length;r++){var o=parseInt(t[t.length-1-r]);e+=n[r%n.length]*o}return(11-e%11)%11}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=Object.assign||function(t){for(var e=1;e<arguments.length;e++){var n=arguments[e];for(var r in n)Object.prototype.hasOwnProperty.call(n,r)&&(t[r]=n[r])}return t};e.default=function(t,e){return r({},t,e)}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),o=n(2),i=a(n(3));function a(t){return t&&t.__esModule?t:{default:t}}var u=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e);var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return r.fontSize=!n.flat&&n.fontSize>10*n.width?10*n.width:n.fontSize,r.guardHeight=n.height+r.fontSize/2+n.textMargin,r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),r(e,[{key:"encode",value:function(){return this.options.flat?this.encodeFlat():this.encodeGuarded()}},{key:"leftText",value:function(t,e){return this.text.substr(t,e)}},{key:"leftEncode",value:function(t,e){return(0,i.default)(t,e)}},{key:"rightText",value:function(t,e){return this.text.substr(t,e)}},{key:"rightEncode",value:function(t,e){return(0,i.default)(t,e)}},{key:"encodeGuarded",value:function(){var t={fontSize:this.fontSize},e={height:this.guardHeight};return[{data:o.SIDE_BIN,options:e},{data:this.leftEncode(),text:this.leftText(),options:t},{data:o.MIDDLE_BIN,options:e},{data:this.rightEncode(),text:this.rightText(),options:t},{data:o.SIDE_BIN,options:e}]}},{key:"encodeFlat",value:function(){return{data:[o.SIDE_BIN,this.leftEncode(),o.MIDDLE_BIN,this.rightEncode(),o.SIDE_BIN].join(""),text:this.text}}}]),e}(a(n(0)).default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}();e.checksum=u;var o=i(n(3));function i(t){return t&&t.__esModule?t:{default:t}}var a=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),-1!==t.search(/^[0-9]{11}$/)&&(t+=u(t));var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return r.displayValue=n.displayValue,n.fontSize>10*n.width?r.fontSize=10*n.width:r.fontSize=n.fontSize,r.guardHeight=n.height+r.fontSize/2+n.textMargin,r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),r(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{12}$/)&&this.data[11]==u(this.data)}},{key:"encode",value:function(){return this.options.flat?this.flatEncoding():this.guardedEncoding()}},{key:"flatEncoding",value:function(){var t="";return t+="101",t+=(0,o.default)(this.data.substr(0,6),"LLLLLL"),t+="01010",t+=(0,o.default)(this.data.substr(6,6),"RRRRRR"),{data:t+="101",text:this.text}}},{key:"guardedEncoding",value:function(){var t=[];return this.displayValue&&t.push({data:"00000000",text:this.text.substr(0,1),options:{textAlign:"left",fontSize:this.fontSize}}),t.push({data:"101"+(0,o.default)(this.data[0],"L"),options:{height:this.guardHeight}}),t.push({data:(0,o.default)(this.data.substr(1,5),"LLLLL"),text:this.text.substr(1,5),options:{fontSize:this.fontSize}}),t.push({data:"01010",options:{height:this.guardHeight}}),t.push({data:(0,o.default)(this.data.substr(6,5),"RRRRR"),text:this.text.substr(6,5),options:{fontSize:this.fontSize}}),t.push({data:(0,o.default)(this.data[11],"R")+"101",options:{height:this.guardHeight}}),this.displayValue&&t.push({data:"00000000",text:this.text.substr(11,1),options:{textAlign:"right",fontSize:this.fontSize}}),t}}]),e}(i(n(0)).default);function u(t){var e,n=0;for(e=1;e<11;e+=2)n+=parseInt(t[e]);for(e=0;e<11;e+=2)n+=3*parseInt(t[e]);return(10-n%10)%10}e.default=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(31),a=n(0);function u(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}function f(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}var c=function(t){function e(){return u(this,e),f(this,(e.__proto__||Object.getPrototypeOf(e)).apply(this,arguments))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return-1!==this.data.search(/^([0-9]{2})+$/)}},{key:"encode",value:function(){var t=this,e=this.data.match(/.{2}/g).map((function(e){return t.encodePair(e)})).join("");return{data:i.START_BIN+e+i.END_BIN,text:this.text}}},{key:"encodePair",value:function(t){var e=i.BINARIES[t[1]];return i.BINARIES[t[0]].split("").map((function(t,n){return("1"===t?"111":"1")+("1"===e[n]?"000":"0")})).join("")}}]),e}(((r=a)&&r.__esModule?r:{default:r}).default);e.default=c},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){var e=["width","height","textMargin","fontSize","margin","marginTop","marginBottom","marginLeft","marginRight"];for(var n in e)e.hasOwnProperty(n)&&(n=e[n],"string"==typeof t[n]&&(t[n]=parseInt(t[n],10)));"string"==typeof t.displayValue&&(t.displayValue="false"!=t.displayValue);return t}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r={width:2,height:100,format:"auto",displayValue:!0,fontOptions:"",font:"monospace",text:void 0,textAlign:"center",textPosition:"bottom",textMargin:2,fontSize:20,background:"#ffffff",lineColor:"#000000",margin:10,marginTop:void 0,marginBottom:void 0,marginLeft:void 0,marginRight:void 0,valid:function(){}};e.default=r},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.getTotalWidthOfEncodings=e.calculateEncodingAttributes=e.getBarcodePadding=e.getEncodingHeight=e.getMaximumHeightOfEncodings=void 0;var r,o=n(7),i=(r=o)&&r.__esModule?r:{default:r};function a(t,e){return e.height+(e.displayValue&&t.text.length>0?e.fontSize+e.textMargin:0)+e.marginTop+e.marginBottom}function u(t,e,n){if(n.displayValue&&e<t){if("center"==n.textAlign)return Math.floor((t-e)/2);if("left"==n.textAlign)return 0;if("right"==n.textAlign)return Math.floor(t-e)}return 0}function f(t,e,n){var r;if(n)r=n;else{if("undefined"==typeof document)return 0;r=document.createElement("canvas").getContext("2d")}r.font=e.fontOptions+" "+e.fontSize+"px "+e.font;var o=r.measureText(t);return o?o.width:0}e.getMaximumHeightOfEncodings=function(t){for(var e=0,n=0;n<t.length;n++)t[n].height>e&&(e=t[n].height);return e},e.getEncodingHeight=a,e.getBarcodePadding=u,e.calculateEncodingAttributes=function(t,e,n){for(var r=0;r<t.length;r++){var o,c=t[r],s=(0,i.default)(e,c.options);o=s.displayValue?f(c.text,s,n):0;var l=c.data.length*s.width;c.width=Math.ceil(Math.max(o,l)),c.height=a(c,s),c.barcodePadding=u(o,l,s)}},e.getTotalWidthOfEncodings=function(t){for(var e=0,n=0;n<t.length;n++)e+=t[n].width;return e}},function(t,e,n){"use strict";function r(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}function o(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}function i(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}Object.defineProperty(e,"__esModule",{value:!0});var a=function(t){function e(t,n){r(this,e);var i=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return i.name="InvalidInputException",i.symbology=t,i.input=n,i.message='"'+i.input+'" is not a valid input for '+i.symbology,i}return i(e,Error),e}(),u=function(t){function e(){r(this,e);var t=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return t.name="InvalidElementException",t.message="Not supported type to render on",t}return i(e,Error),e}(),f=function(t){function e(){r(this,e);var t=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return t.name="NoElementException",t.message="No element to render on.",t}return i(e,Error),e}();e.InvalidInputException=a,e.InvalidElementException=u,e.NoElementException=f},function(t,e,n){"use strict";var r=p(n(16)),o=p(n(7)),i=p(n(41)),a=p(n(42)),u=p(n(43)),f=p(n(11)),c=p(n(49)),s=n(14),l=p(n(12));function p(t){return t&&t.__esModule?t:{default:t}}var d=function(){},h=function(t,e,n){var r=new d;if(void 0===t)throw Error("No element to render on was provided.");return r._renderProperties=(0,u.default)(t),r._encodings=[],r._options=l.default,r._errorHandler=new c.default(r),void 0!==e&&((n=n||{}).format||(n.format=_()),r.options(n)[n.format](e,n).render()),r};for(var y in h.getModule=function(t){return r.default[t]},r.default)r.default.hasOwnProperty(y)&&b(r.default,y);function b(t,e){d.prototype[e]=d.prototype[e.toUpperCase()]=d.prototype[e.toLowerCase()]=function(n,r){var i=this;return i._errorHandler.wrapBarcodeCall((function(){r.text=void 0===r.text?void 0:""+r.text;var a=(0,o.default)(i._options,r);a=(0,f.default)(a);var u=t[e],c=v(n,u,a);return i._encodings.push(c),i}))}}function v(t,e,n){var r=new e(t=""+t,n);if(!r.valid())throw new s.InvalidInputException(r.constructor.name,t);var a=r.encode();a=(0,i.default)(a);for(var u=0;u<a.length;u++)a[u].options=(0,o.default)(n,a[u].options);return a}function _(){return r.default.CODE128?"CODE128":Object.keys(r.default)[0]}function g(t,e,n){e=(0,i.default)(e);for(var r=0;r<e.length;r++)e[r].options=(0,o.default)(n,e[r].options),(0,a.default)(e[r].options);(0,a.default)(n),new(0,t.renderer)(t.element,e,n).render(),t.afterRender&&t.afterRender()}d.prototype.options=function(t){return this._options=(0,o.default)(this._options,t),this},d.prototype.blank=function(t){var e=new Array(t+1).join("0");return this._encodings.push({data:e}),this},d.prototype.init=function(){var t;if(this._renderProperties)for(var e in Array.isArray(this._renderProperties)||(this._renderProperties=[this._renderProperties]),this._renderProperties){t=this._renderProperties[e];var n=(0,o.default)(this._options,t.options);"auto"==n.format&&(n.format=_()),this._errorHandler.wrapBarcodeCall((function(){var e=v(n.value,r.default[n.format.toUpperCase()],n);g(t,e,n)}))}},d.prototype.render=function(){if(!this._renderProperties)throw new s.NoElementException;if(Array.isArray(this._renderProperties))for(var t=0;t<this._renderProperties.length;t++)g(this._renderProperties[t],this._encodings,this._options);else g(this._renderProperties,this._encodings,this._options);return this},d.prototype._defaults=l.default,"undefined"!=typeof window&&(window.JsBarcode=h),"undefined"!=typeof jQuery&&(jQuery.fn.JsBarcode=function(t,e){var n=[];return jQuery(this).each((function(){n.push(this)})),h(n,t,e)}),t.exports=h},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=n(17),o=n(18),i=n(24),a=n(30),u=n(33),f=n(38),c=n(39),s=n(40);e.default={CODE39:r.CODE39,CODE128:o.CODE128,CODE128A:o.CODE128A,CODE128B:o.CODE128B,CODE128C:o.CODE128C,EAN13:i.EAN13,EAN8:i.EAN8,EAN5:i.EAN5,EAN2:i.EAN2,UPC:i.UPC,UPCE:i.UPCE,ITF14:a.ITF14,ITF:a.ITF,MSI:u.MSI,MSI10:u.MSI10,MSI11:u.MSI11,MSI1010:u.MSI1010,MSI1110:u.MSI1110,pharmacode:f.pharmacode,codabar:c.codabar,GenericBarcode:s.GenericBarcode}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.CODE39=void 0;var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0);var a=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),t=t.toUpperCase(),n.mod43&&(t+=function(t){return u[t]}(function(t){for(var e=0,n=0;n<t.length;n++)e+=s(t[n]);return e%=43}(t))),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"encode",value:function(){for(var t=c("*"),e=0;e<this.data.length;e++)t+=c(this.data[e])+"0";return{data:t+=c("*"),text:this.text}}},{key:"valid",value:function(){return-1!==this.data.search(/^[0-9A-Z\-\.\ \$\/\+\%]+$/)}}]),e}(((r=i)&&r.__esModule?r:{default:r}).default),u=["0","1","2","3","4","5","6","7","8","9","A","B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R","S","T","U","V","W","X","Y","Z","-","."," ","$","/","+","%","*"],f=[20957,29783,23639,30485,20951,29813,23669,20855,29789,23645,29975,23831,30533,22295,30149,24005,21623,29981,23837,22301,30023,23879,30545,22343,30161,24017,21959,30065,23921,22385,29015,18263,29141,17879,29045,18293,17783,29021,18269,17477,17489,17681,20753,35770];function c(t){return function(t){return f[t].toString(2)}(s(t))}function s(t){return u.indexOf(t)}e.CODE39=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.CODE128C=e.CODE128B=e.CODE128A=e.CODE128=void 0;var r=u(n(19)),o=u(n(21)),i=u(n(22)),a=u(n(23));function u(t){return t&&t.__esModule?t:{default:t}}e.CODE128=r.default,e.CODE128A=o.default,e.CODE128B=i.default,e.CODE128C=a.default},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=i(n(5)),o=i(n(20));function i(t){return t&&t.__esModule?t:{default:t}}function a(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}var u=function(t){function e(t,n){if(function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),/^[\x00-\x7F\xC8-\xD3]+$/.test(t))var r=a(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,(0,o.default)(t),n));else r=a(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return a(r)}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(r.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=n(1),o=function(t){return t.match(new RegExp("^"+r.A_CHARS+"*"))[0].length},i=function(t){return t.match(new RegExp("^"+r.B_CHARS+"*"))[0].length},a=function(t){return t.match(new RegExp("^"+r.C_CHARS+"*"))[0]};function u(t,e){var n=e?r.A_CHARS:r.B_CHARS,o=t.match(new RegExp("^("+n+"+?)(([0-9]{2}){2,})([^0-9]|$)"));if(o)return o[1]+String.fromCharCode(204)+f(t.substring(o[1].length));var i=t.match(new RegExp("^"+n+"+"))[0];return i.length===t.length?t:i+String.fromCharCode(e?205:206)+u(t.substring(i.length),!e)}function f(t){var e=a(t),n=e.length;if(n===t.length)return t;t=t.substring(n);var r=o(t)>=i(t);return e+String.fromCharCode(r?206:205)+u(t,r)}e.default=function(t){var e=void 0;if(a(t).length>=2)e=r.C_START_CHAR+f(t);else{var n=o(t)>i(t);e=(n?r.A_START_CHAR:r.B_START_CHAR)+u(t,n)}return e.replace(/[\xCD\xCE]([^])[\xCD\xCE]/,(function(t,e){return String.fromCharCode(203)+e}))}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(5),a=(r=i)&&r.__esModule?r:{default:r},u=n(1);var f=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.A_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.A_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(5),a=(r=i)&&r.__esModule?r:{default:r},u=n(1);var f=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.B_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.B_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(5),a=(r=i)&&r.__esModule?r:{default:r},u=n(1);var f=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.C_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.C_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.UPCE=e.UPC=e.EAN2=e.EAN5=e.EAN8=e.EAN13=void 0;var r=c(n(25)),o=c(n(26)),i=c(n(27)),a=c(n(28)),u=c(n(9)),f=c(n(29));function c(t){return t&&t.__esModule?t:{default:t}}e.EAN13=r.default,e.EAN8=o.default,e.EAN5=i.default,e.EAN2=a.default,e.UPC=u.default,e.UPCE=f.default},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=function t(e,n,r){null===e&&(e=Function.prototype);var o=Object.getOwnPropertyDescriptor(e,n);if(void 0===o){var i=Object.getPrototypeOf(e);return null===i?void 0:t(i,n,r)}if("value"in o)return o.value;var a=o.get;return void 0!==a?a.call(r):void 0},a=n(2),u=n(8),f=(r=u)&&r.__esModule?r:{default:r};var c=function(t){return(10-t.substr(0,12).split("").map((function(t){return+t})).reduce((function(t,e,n){return n%2?t+3*e:t+e}),0)%10)%10},s=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),-1!==t.search(/^[0-9]{12}$/)&&(t+=c(t));var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return r.lastChar=n.lastChar,r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{13}$/)&&+this.data[12]===c(this.data)}},{key:"leftText",value:function(){return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"leftText",this).call(this,1,6)}},{key:"leftEncode",value:function(){var t=this.data.substr(1,6),n=a.EAN13_STRUCTURE[this.data[0]];return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"leftEncode",this).call(this,t,n)}},{key:"rightText",value:function(){return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"rightText",this).call(this,7,6)}},{key:"rightEncode",value:function(){var t=this.data.substr(7,6);return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"rightEncode",this).call(this,t,"RRRRRR")}},{key:"encodeGuarded",value:function(){var t=i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"encodeGuarded",this).call(this);return this.options.displayValue&&(t.unshift({data:"000000000000",text:this.text.substr(0,1),options:{textAlign:"left",fontSize:this.fontSize}}),this.options.lastChar&&(t.push({data:"00"}),t.push({data:"00000",text:this.options.lastChar,options:{fontSize:this.fontSize}}))),t}}]),e}(f.default);e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=function t(e,n,r){null===e&&(e=Function.prototype);var o=Object.getOwnPropertyDescriptor(e,n);if(void 0===o){var i=Object.getPrototypeOf(e);return null===i?void 0:t(i,n,r)}if("value"in o)return o.value;var a=o.get;return void 0!==a?a.call(r):void 0},a=n(8),u=(r=a)&&r.__esModule?r:{default:r};var f=function(t){return(10-t.substr(0,7).split("").map((function(t){return+t})).reduce((function(t,e,n){return n%2?t+e:t+3*e}),0)%10)%10},c=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),-1!==t.search(/^[0-9]{7}$/)&&(t+=f(t)),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{8}$/)&&+this.data[7]===f(this.data)}},{key:"leftText",value:function(){return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"leftText",this).call(this,0,4)}},{key:"leftEncode",value:function(){var t=this.data.substr(0,4);return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"leftEncode",this).call(this,t,"LLLL")}},{key:"rightText",value:function(){return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"rightText",this).call(this,4,4)}},{key:"rightEncode",value:function(){var t=this.data.substr(4,4);return i(e.prototype.__proto__||Object.getPrototypeOf(e.prototype),"rightEncode",this).call(this,t,"RRRR")}}]),e}(u.default);e.default=c},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),o=n(2),i=u(n(3)),a=u(n(0));function u(t){return t&&t.__esModule?t:{default:t}}var f=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),r(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{5}$/)}},{key:"encode",value:function(){var t,e=o.EAN5_STRUCTURE[(t=this.data,t.split("").map((function(t){return+t})).reduce((function(t,e,n){return n%2?t+9*e:t+3*e}),0)%10)];return{data:"1011"+(0,i.default)(this.data,e,"01"),text:this.text}}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),o=n(2),i=a(n(3));function a(t){return t&&t.__esModule?t:{default:t}}var u=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),r(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{2}$/)}},{key:"encode",value:function(){var t=o.EAN2_STRUCTURE[parseInt(this.data)%4];return{data:"1011"+(0,i.default)(this.data,t,"01"),text:this.text}}}]),e}(a(n(0)).default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),o=u(n(3)),i=u(n(0)),a=n(9);function u(t){return t&&t.__esModule?t:{default:t}}function f(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}var c=["XX00000XXX","XX10000XXX","XX20000XXX","XXX00000XX","XXXX00000X","XXXXX00005","XXXXX00006","XXXXX00007","XXXXX00008","XXXXX00009"],s=[["EEEOOO","OOOEEE"],["EEOEOO","OOEOEE"],["EEOOEO","OOEEOE"],["EEOOOE","OOEEEO"],["EOEEOO","OEOOEE"],["EOOEEO","OEEOOE"],["EOOOEE","OEEEOO"],["EOEOEO","OEOEOE"],["EOEOOE","OEOEEO"],["EOOEOE","OEEOEO"]],l=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e);var r=f(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));if(r.isValid=!1,-1!==t.search(/^[0-9]{6}$/))r.middleDigits=t,r.upcA=p(t,"0"),r.text=n.text||""+r.upcA[0]+t+r.upcA[r.upcA.length-1],r.isValid=!0;else{if(-1===t.search(/^[01][0-9]{7}$/))return f(r);if(r.middleDigits=t.substring(1,t.length-1),r.upcA=p(r.middleDigits,t[0]),r.upcA[r.upcA.length-1]!==t[t.length-1])return f(r);r.isValid=!0}return r.displayValue=n.displayValue,n.fontSize>10*n.width?r.fontSize=10*n.width:r.fontSize=n.fontSize,r.guardHeight=n.height+r.fontSize/2+n.textMargin,r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),r(e,[{key:"valid",value:function(){return this.isValid}},{key:"encode",value:function(){return this.options.flat?this.flatEncoding():this.guardedEncoding()}},{key:"flatEncoding",value:function(){var t="";return t+="101",t+=this.encodeMiddleDigits(),{data:t+="010101",text:this.text}}},{key:"guardedEncoding",value:function(){var t=[];return this.displayValue&&t.push({data:"00000000",text:this.text[0],options:{textAlign:"left",fontSize:this.fontSize}}),t.push({data:"101",options:{height:this.guardHeight}}),t.push({data:this.encodeMiddleDigits(),text:this.text.substring(1,7),options:{fontSize:this.fontSize}}),t.push({data:"010101",options:{height:this.guardHeight}}),this.displayValue&&t.push({data:"00000000",text:this.text[7],options:{textAlign:"right",fontSize:this.fontSize}}),t}},{key:"encodeMiddleDigits",value:function(){var t=this.upcA[0],e=this.upcA[this.upcA.length-1],n=s[parseInt(e)][parseInt(t)];return(0,o.default)(this.middleDigits,n)}}]),e}(i.default);function p(t,e){for(var n=parseInt(t[t.length-1]),r=c[n],o="",i=0,u=0;u<r.length;u++){var f=r[u];o+="X"===f?t[i++]:f}return""+(o=""+e+o)+(0,a.checksum)(o)}e.default=l},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.ITF14=e.ITF=void 0;var r=i(n(10)),o=i(n(32));function i(t){return t&&t.__esModule?t:{default:t}}e.ITF=r.default,e.ITF14=o.default},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});e.START_BIN="1010",e.END_BIN="11101",e.BINARIES=["00110","10001","01001","11000","00101","10100","01100","00011","10010","01010"]},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(10),a=(r=i)&&r.__esModule?r:{default:r};var u=function(t){var e=t.substr(0,13).split("").map((function(t){return parseInt(t,10)})).reduce((function(t,e,n){return t+e*(3-n%2*2)}),0);return 10*Math.ceil(e/10)-e},f=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),-1!==t.search(/^[0-9]{13}$/)&&(t+=u(t)),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[0-9]{14}$/)&&+this.data[13]===u(this.data)}}]),e}(a.default);e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.MSI1110=e.MSI1010=e.MSI11=e.MSI10=e.MSI=void 0;var r=f(n(4)),o=f(n(34)),i=f(n(35)),a=f(n(36)),u=f(n(37));function f(t){return t&&t.__esModule?t:{default:t}}e.MSI=r.default,e.MSI10=o.default,e.MSI11=i.default,e.MSI1010=a.default,e.MSI1110=u.default},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=n(4),i=(r=o)&&r.__esModule?r:{default:r},a=n(6);var u=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t+(0,a.mod10)(t),n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(i.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=n(4),i=(r=o)&&r.__esModule?r:{default:r},a=n(6);var u=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t+(0,a.mod11)(t),n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(i.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=n(4),i=(r=o)&&r.__esModule?r:{default:r},a=n(6);var u=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),t+=(0,a.mod10)(t),t+=(0,a.mod10)(t),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(i.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=n(4),i=(r=o)&&r.__esModule?r:{default:r},a=n(6);var u=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),t+=(0,a.mod11)(t),t+=(0,a.mod10)(t),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(i.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.pharmacode=void 0;var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0);var a=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e);var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return r.number=parseInt(t,10),r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"encode",value:function(){for(var t=this.number,e="";!isNaN(t)&&0!=t;)t%2==0?(e="11100"+e,t=(t-2)/2):(e="100"+e,t=(t-1)/2);return{data:e=e.slice(0,-2),text:this.text}}},{key:"valid",value:function(){return this.number>=3&&this.number<=131070}}]),e}(((r=i)&&r.__esModule?r:{default:r}).default);e.pharmacode=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.codabar=void 0;var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0);var a=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),0===t.search(/^[0-9\-\$\:\.\+\/]+$/)&&(t="A"+t+"A");var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t.toUpperCase(),n));return r.text=r.options.text||r.text.replace(/[A-D]/g,""),r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return-1!==this.data.search(/^[A-D][0-9\-\$\:\.\+\/]+[A-D]$/)}},{key:"encode",value:function(){for(var t=[],e=this.getEncodings(),n=0;n<this.data.length;n++)t.push(e[this.data.charAt(n)]),n!==this.data.length-1&&t.push("0");return{text:this.text,data:t.join("")}}},{key:"getEncodings",value:function(){return{0:"101010011",1:"101011001",2:"101001011",3:"110010101",4:"101101001",5:"110101001",6:"100101011",7:"100101101",8:"100110101",9:"110100101","-":"101001101",$:"101100101",":":"1101011011","/":"1101101011",".":"1101101101","+":"1011011011",A:"1011001001",B:"1001001011",C:"1010010011",D:"1010011001"}}}]),e}(((r=i)&&r.__esModule?r:{default:r}).default);e.codabar=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.GenericBarcode=void 0;var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(0);var a=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"encode",value:function(){return{data:"10101010101010101010101010101010101010101",text:this.text}}},{key:"valid",value:function(){return!0}}]),e}(((r=i)&&r.__esModule?r:{default:r}).default);e.GenericBarcode=a},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){var e=[];return function t(n){if(Array.isArray(n))for(var r=0;r<n.length;r++)t(n[r]);else n.text=n.text||"",n.data=n.data||"",e.push(n)}(t),e}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){return t.marginTop=t.marginTop||t.margin,t.marginBottom=t.marginBottom||t.margin,t.marginRight=t.marginRight||t.margin,t.marginLeft=t.marginLeft||t.margin,t}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r="function"==typeof Symbol&&"symbol"==typeof Symbol.iterator?function(t){return typeof t}:function(t){return t&&"function"==typeof Symbol&&t.constructor===Symbol&&t!==Symbol.prototype?"symbol":typeof t},o=u(n(44)),i=u(n(45)),a=n(14);function u(t){return t&&t.__esModule?t:{default:t}}function f(t){if("string"==typeof t)return function(t){var e=document.querySelectorAll(t);if(0===e.length)return;for(var n=[],r=0;r<e.length;r++)n.push(f(e[r]));return n}(t);if(Array.isArray(t)){for(var e=[],n=0;n<t.length;n++)e.push(f(t[n]));return e}if("undefined"!=typeof HTMLCanvasElement&&t instanceof HTMLImageElement)return u=t,{element:c=document.createElement("canvas"),options:(0,o.default)(u),renderer:i.default.CanvasRenderer,afterRender:function(){u.setAttribute("src",c.toDataURL())}};if(t&&t.nodeName&&"svg"===t.nodeName.toLowerCase()||"undefined"!=typeof SVGElement&&t instanceof SVGElement)return{element:t,options:(0,o.default)(t),renderer:i.default.SVGRenderer};if("undefined"!=typeof HTMLCanvasElement&&t instanceof HTMLCanvasElement)return{element:t,options:(0,o.default)(t),renderer:i.default.CanvasRenderer};if(t&&t.getContext)return{element:t,renderer:i.default.CanvasRenderer};if(t&&"object"===(void 0===t?"undefined":r(t))&&!t.nodeName)return{element:t,renderer:i.default.ObjectRenderer};throw new a.InvalidElementException;var u,c}e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=i(n(11)),o=i(n(12));function i(t){return t&&t.__esModule?t:{default:t}}e.default=function(t){var e={};for(var n in o.default)o.default.hasOwnProperty(n)&&(t.hasAttribute("jsbarcode-"+n.toLowerCase())&&(e[n]=t.getAttribute("jsbarcode-"+n.toLowerCase())),t.hasAttribute("data-"+n.toLowerCase())&&(e[n]=t.getAttribute("data-"+n.toLowerCase())));return e.value=t.getAttribute("jsbarcode-value")||t.getAttribute("data-value"),e=(0,r.default)(e)}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=a(n(46)),o=a(n(47)),i=a(n(48));function a(t){return t&&t.__esModule?t:{default:t}}e.default={CanvasRenderer:r.default,SVGRenderer:o.default,ObjectRenderer:i.default}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(7),a=(r=i)&&r.__esModule?r:{default:r},u=n(13);var f=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.canvas=e,this.encodings=n,this.options=r}return o(t,[{key:"render",value:function(){if(!this.canvas.getContext)throw new Error("The browser does not support canvas.");this.prepareCanvas();for(var t=0;t<this.encodings.length;t++){var e=(0,a.default)(this.options,this.encodings[t].options);this.drawCanvasBarcode(e,this.encodings[t]),this.drawCanvasText(e,this.encodings[t]),this.moveCanvasDrawing(this.encodings[t])}this.restoreCanvas()}},{key:"prepareCanvas",value:function(){var t=this.canvas.getContext("2d");t.save(),(0,u.calculateEncodingAttributes)(this.encodings,this.options,t);var e=(0,u.getTotalWidthOfEncodings)(this.encodings),n=(0,u.getMaximumHeightOfEncodings)(this.encodings);this.canvas.width=e+this.options.marginLeft+this.options.marginRight,this.canvas.height=n,t.clearRect(0,0,this.canvas.width,this.canvas.height),this.options.background&&(t.fillStyle=this.options.background,t.fillRect(0,0,this.canvas.width,this.canvas.height)),t.translate(this.options.marginLeft,0)}},{key:"drawCanvasBarcode",value:function(t,e){var n,r=this.canvas.getContext("2d"),o=e.data;n="top"==t.textPosition?t.marginTop+t.fontSize+t.textMargin:t.marginTop,r.fillStyle=t.lineColor;for(var i=0;i<o.length;i++){var a=i*t.width+e.barcodePadding;"1"===o[i]?r.fillRect(a,n,t.width,t.height):o[i]&&r.fillRect(a,n,t.width,t.height*o[i])}}},{key:"drawCanvasText",value:function(t,e){var n,r,o=this.canvas.getContext("2d"),i=t.fontOptions+" "+t.fontSize+"px "+t.font;t.displayValue&&(r="top"==t.textPosition?t.marginTop+t.fontSize-t.textMargin:t.height+t.textMargin+t.marginTop+t.fontSize,o.font=i,"left"==t.textAlign||e.barcodePadding>0?(n=0,o.textAlign="left"):"right"==t.textAlign?(n=e.width-1,o.textAlign="right"):(n=e.width/2,o.textAlign="center"),o.fillText(e.text,n,r))}},{key:"moveCanvasDrawing",value:function(t){this.canvas.getContext("2d").translate(t.width,0)}},{key:"restoreCanvas",value:function(){this.canvas.getContext("2d").restore()}}]),t}();e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(7),a=(r=i)&&r.__esModule?r:{default:r},u=n(13);var f="http://www.w3.org/2000/svg",c=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.svg=e,this.encodings=n,this.options=r,this.document=r.xmlDocument||document}return o(t,[{key:"render",value:function(){var t=this.options.marginLeft;this.prepareSVG();for(var e=0;e<this.encodings.length;e++){var n=this.encodings[e],r=(0,a.default)(this.options,n.options),o=this.createGroup(t,r.marginTop,this.svg);this.setGroupOptions(o,r),this.drawSvgBarcode(o,r,n),this.drawSVGText(o,r,n),t+=n.width}}},{key:"prepareSVG",value:function(){for(;this.svg.firstChild;)this.svg.removeChild(this.svg.firstChild);(0,u.calculateEncodingAttributes)(this.encodings,this.options);var t=(0,u.getTotalWidthOfEncodings)(this.encodings),e=(0,u.getMaximumHeightOfEncodings)(this.encodings),n=t+this.options.marginLeft+this.options.marginRight;this.setSvgAttributes(n,e),this.options.background&&this.drawRect(0,0,n,e,this.svg).setAttribute("style","fill:"+this.options.background+";")}},{key:"drawSvgBarcode",value:function(t,e,n){var r,o=n.data;r="top"==e.textPosition?e.fontSize+e.textMargin:0;for(var i=0,a=0,u=0;u<o.length;u++)a=u*e.width+n.barcodePadding,"1"===o[u]?i++:i>0&&(this.drawRect(a-e.width*i,r,e.width*i,e.height,t),i=0);i>0&&this.drawRect(a-e.width*(i-1),r,e.width*i,e.height,t)}},{key:"drawSVGText",value:function(t,e,n){var r,o,i=this.document.createElementNS(f,"text");e.displayValue&&(i.setAttribute("style","font:"+e.fontOptions+" "+e.fontSize+"px "+e.font),o="top"==e.textPosition?e.fontSize-e.textMargin:e.height+e.textMargin+e.fontSize,"left"==e.textAlign||n.barcodePadding>0?(r=0,i.setAttribute("text-anchor","start")):"right"==e.textAlign?(r=n.width-1,i.setAttribute("text-anchor","end")):(r=n.width/2,i.setAttribute("text-anchor","middle")),i.setAttribute("x",r),i.setAttribute("y",o),i.appendChild(this.document.createTextNode(n.text)),t.appendChild(i))}},{key:"setSvgAttributes",value:function(t,e){var n=this.svg;n.setAttribute("width",t+"px"),n.setAttribute("height",e+"px"),n.setAttribute("x","0px"),n.setAttribute("y","0px"),n.setAttribute("viewBox","0 0 "+t+" "+e),n.setAttribute("xmlns",f),n.setAttribute("version","1.1"),n.setAttribute("style","transform: translate(0,0)")}},{key:"createGroup",value:function(t,e,n){var r=this.document.createElementNS(f,"g");return r.setAttribute("transform","translate("+t+", "+e+")"),n.appendChild(r),r}},{key:"setGroupOptions",value:function(t,e){t.setAttribute("style","fill:"+e.lineColor+";")}},{key:"drawRect",value:function(t,e,n,r,o){var i=this.document.createElementNS(f,"rect");return i.setAttribute("x",t),i.setAttribute("y",e),i.setAttribute("width",n),i.setAttribute("height",r),o.appendChild(i),i}}]),t}();e.default=c},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}();var o=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.object=e,this.encodings=n,this.options=r}return r(t,[{key:"render",value:function(){this.object.encodings=this.encodings}}]),t}();e.default=o},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}();var o=function(){function t(e){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.api=e}return r(t,[{key:"handleCatch",value:function(t){if("InvalidInputException"!==t.name)throw t;if(this.api._options.valid===this.api._defaults.valid)throw t.message;this.api._options.valid(!1),this.api.render=function(){}}},{key:"wrapBarcodeCall",value:function(t){try{var e=t.apply(void 0,arguments);return this.api._options.valid(!0),e}catch(t){return this.handleCatch(t),this.api}}}]),t}();e.default=o}]);
`;
}

    function getQRCodeLib() {
    return `
var QRCode;!function(){function a(a){this.mode=c.MODE_8BIT_BYTE,this.data=a,this.parsedData=[];for(var b=[],d=0,e=this.data.length;e>d;d++){var f=this.data.charCodeAt(d);f>65536?(b[0]=240|(1835008&f)>>>18,b[1]=128|(258048&f)>>>12,b[2]=128|(4032&f)>>>6,b[3]=128|63&f):f>2048?(b[0]=224|(61440&f)>>>12,b[1]=128|(4032&f)>>>6,b[2]=128|63&f):f>128?(b[0]=192|(1984&f)>>>6,b[1]=128|63&f):b[0]=f,this.parsedData=this.parsedData.concat(b)}this.parsedData.length!=this.data.length&&(this.parsedData.unshift(191),this.parsedData.unshift(187),this.parsedData.unshift(239))}function b(a,b){this.typeNumber=a,this.errorCorrectLevel=b,this.modules=null,this.moduleCount=0,this.dataCache=null,this.dataList=[]}function i(a,b){if(void 0==a.length)throw new Error(a.length+"/"+b);for(var c=0;c<a.length&&0==a[c];)c++;this.num=new Array(a.length-c+b);for(var d=0;d<a.length-c;d++)this.num[d]=a[d+c]}function j(a,b){this.totalCount=a,this.dataCount=b}function k(){this.buffer=[],this.length=0}function m(){return"undefined"!=typeof CanvasRenderingContext2D}function n(){var a=!1,b=navigator.userAgent;return/android/i.test(b)&&(a=!0,aMat=b.toString().match(/android ([0-9]\.[0-9])/i),aMat&&aMat[1]&&(a=parseFloat(aMat[1]))),a}function r(a,b){for(var c=1,e=s(a),f=0,g=l.length;g>=f;f++){var h=0;switch(b){case d.L:h=l[f][0];break;case d.M:h=l[f][1];break;case d.Q:h=l[f][2];break;case d.H:h=l[f][3]}if(h>=e)break;c++}if(c>l.length)throw new Error("Too long data");return c}function s(a){var b=encodeURI(a).toString().replace(/\%[0-9a-fA-F]{2}/g,"a");return b.length+(b.length!=a?3:0)}a.prototype={getLength:function(){return this.parsedData.length},write:function(a){for(var b=0,c=this.parsedData.length;c>b;b++)a.put(this.parsedData[b],8)}},b.prototype={addData:function(b){var c=new a(b);this.dataList.push(c),this.dataCache=null},isDark:function(a,b){if(0>a||this.moduleCount<=a||0>b||this.moduleCount<=b)throw new Error(a+","+b);return this.modules[a][b]},getModuleCount:function(){return this.moduleCount},make:function(){this.makeImpl(!1,this.getBestMaskPattern())},makeImpl:function(a,c){this.moduleCount=4*this.typeNumber+17,this.modules=new Array(this.moduleCount);for(var d=0;d<this.moduleCount;d++){this.modules[d]=new Array(this.moduleCount);for(var e=0;e<this.moduleCount;e++)this.modules[d][e]=null}this.setupPositionProbePattern(0,0),this.setupPositionProbePattern(this.moduleCount-7,0),this.setupPositionProbePattern(0,this.moduleCount-7),this.setupPositionAdjustPattern(),this.setupTimingPattern(),this.setupTypeInfo(a,c),this.typeNumber>=7&&this.setupTypeNumber(a),null==this.dataCache&&(this.dataCache=b.createData(this.typeNumber,this.errorCorrectLevel,this.dataList)),this.mapData(this.dataCache,c)},setupPositionProbePattern:function(a,b){for(var c=-1;7>=c;c++)if(!(-1>=a+c||this.moduleCount<=a+c))for(var d=-1;7>=d;d++)-1>=b+d||this.moduleCount<=b+d||(this.modules[a+c][b+d]=c>=0&&6>=c&&(0==d||6==d)||d>=0&&6>=d&&(0==c||6==c)||c>=2&&4>=c&&d>=2&&4>=d?!0:!1)},getBestMaskPattern:function(){for(var a=0,b=0,c=0;8>c;c++){this.makeImpl(!0,c);var d=f.getLostPoint(this);(0==c||a>d)&&(a=d,b=c)}return b},createMovieClip:function(a,b,c){var d=a.createEmptyMovieClip(b,c),e=1;this.make();for(var f=0;f<this.modules.length;f++)for(var g=f*e,h=0;h<this.modules[f].length;h++){var i=h*e,j=this.modules[f][h];j&&(d.beginFill(0,100),d.moveTo(i,g),d.lineTo(i+e,g),d.lineTo(i+e,g+e),d.lineTo(i,g+e),d.endFill())}return d},setupTimingPattern:function(){for(var a=8;a<this.moduleCount-8;a++)null==this.modules[a][6]&&(this.modules[a][6]=0==a%2);for(var b=8;b<this.moduleCount-8;b++)null==this.modules[6][b]&&(this.modules[6][b]=0==b%2)},setupPositionAdjustPattern:function(){for(var a=f.getPatternPosition(this.typeNumber),b=0;b<a.length;b++)for(var c=0;c<a.length;c++){var d=a[b],e=a[c];if(null==this.modules[d][e])for(var g=-2;2>=g;g++)for(var h=-2;2>=h;h++)this.modules[d+g][e+h]=-2==g||2==g||-2==h||2==h||0==g&&0==h?!0:!1}},setupTypeNumber:function(a){for(var b=f.getBCHTypeNumber(this.typeNumber),c=0;18>c;c++){var d=!a&&1==(1&b>>c);this.modules[Math.floor(c/3)][c%3+this.moduleCount-8-3]=d}for(var c=0;18>c;c++){var d=!a&&1==(1&b>>c);this.modules[c%3+this.moduleCount-8-3][Math.floor(c/3)]=d}},setupTypeInfo:function(a,b){for(var c=this.errorCorrectLevel<<3|b,d=f.getBCHTypeInfo(c),e=0;15>e;e++){var g=!a&&1==(1&d>>e);6>e?this.modules[e][8]=g:8>e?this.modules[e+1][8]=g:this.modules[this.moduleCount-15+e][8]=g}for(var e=0;15>e;e++){var g=!a&&1==(1&d>>e);8>e?this.modules[8][this.moduleCount-e-1]=g:9>e?this.modules[8][15-e-1+1]=g:this.modules[8][15-e-1]=g}this.modules[this.moduleCount-8][8]=!a},mapData:function(a,b){for(var c=-1,d=this.moduleCount-1,e=7,g=0,h=this.moduleCount-1;h>0;h-=2)for(6==h&&h--;;){for(var i=0;2>i;i++)if(null==this.modules[d][h-i]){var j=!1;g<a.length&&(j=1==(1&a[g]>>>e));var k=f.getMask(b,d,h-i);k&&(j=!j),this.modules[d][h-i]=j,e--,-1==e&&(g++,e=7)}if(d+=c,0>d||this.moduleCount<=d){d-=c,c=-c;break}}}},b.PAD0=236,b.PAD1=17,b.createData=function(a,c,d){for(var e=j.getRSBlocks(a,c),g=new k,h=0;h<d.length;h++){var i=d[h];g.put(i.mode,4),g.put(i.getLength(),f.getLengthInBits(i.mode,a)),i.write(g)}for(var l=0,h=0;h<e.length;h++)l+=e[h].dataCount;if(g.getLengthInBits()>8*l)throw new Error("code length overflow. ("+g.getLengthInBits()+">"+8*l+")");for(g.getLengthInBits()+4<=8*l&&g.put(0,4);0!=g.getLengthInBits()%8;)g.putBit(!1);for(;;){if(g.getLengthInBits()>=8*l)break;if(g.put(b.PAD0,8),g.getLengthInBits()>=8*l)break;g.put(b.PAD1,8)}return b.createBytes(g,e)},b.createBytes=function(a,b){for(var c=0,d=0,e=0,g=new Array(b.length),h=new Array(b.length),j=0;j<b.length;j++){var k=b[j].dataCount,l=b[j].totalCount-k;d=Math.max(d,k),e=Math.max(e,l),g[j]=new Array(k);for(var m=0;m<g[j].length;m++)g[j][m]=255&a.buffer[m+c];c+=k;var n=f.getErrorCorrectPolynomial(l),o=new i(g[j],n.getLength()-1),p=o.mod(n);h[j]=new Array(n.getLength()-1);for(var m=0;m<h[j].length;m++){var q=m+p.getLength()-h[j].length;h[j][m]=q>=0?p.get(q):0}}for(var r=0,m=0;m<b.length;m++)r+=b[m].totalCount;for(var s=new Array(r),t=0,m=0;d>m;m++)for(var j=0;j<b.length;j++)m<g[j].length&&(s[t++]=g[j][m]);for(var m=0;e>m;m++)for(var j=0;j<b.length;j++)m<h[j].length&&(s[t++]=h[j][m]);return s};for(var c={MODE_NUMBER:1,MODE_ALPHA_NUM:2,MODE_8BIT_BYTE:4,MODE_KANJI:8},d={L:1,M:0,Q:3,H:2},e={PATTERN000:0,PATTERN001:1,PATTERN010:2,PATTERN011:3,PATTERN100:4,PATTERN101:5,PATTERN110:6,PATTERN111:7},f={PATTERN_POSITION_TABLE:[[],[6,18],[6,22],[6,26],[6,30],[6,34],[6,22,38],[6,24,42],[6,26,46],[6,28,50],[6,30,54],[6,32,58],[6,34,62],[6,26,46,66],[6,26,48,70],[6,26,50,74],[6,30,54,78],[6,30,56,82],[6,30,58,86],[6,34,62,90],[6,28,50,72,94],[6,26,50,74,98],[6,30,54,78,102],[6,28,54,80,106],[6,32,58,84,110],[6,30,58,86,114],[6,34,62,90,118],[6,26,50,74,98,122],[6,30,54,78,102,126],[6,26,52,78,104,130],[6,30,56,82,108,134],[6,34,60,86,112,138],[6,30,58,86,114,142],[6,34,62,90,118,146],[6,30,54,78,102,126,150],[6,24,50,76,102,128,154],[6,28,54,80,106,132,158],[6,32,58,84,110,136,162],[6,26,54,82,110,138,166],[6,30,58,86,114,142,170]],G15:1335,G18:7973,G15_MASK:21522,getBCHTypeInfo:function(a){for(var b=a<<10;f.getBCHDigit(b)-f.getBCHDigit(f.G15)>=0;)b^=f.G15<<f.getBCHDigit(b)-f.getBCHDigit(f.G15);return(a<<10|b)^f.G15_MASK},getBCHTypeNumber:function(a){for(var b=a<<12;f.getBCHDigit(b)-f.getBCHDigit(f.G18)>=0;)b^=f.G18<<f.getBCHDigit(b)-f.getBCHDigit(f.G18);return a<<12|b},getBCHDigit:function(a){for(var b=0;0!=a;)b++,a>>>=1;return b},getPatternPosition:function(a){return f.PATTERN_POSITION_TABLE[a-1]},getMask:function(a,b,c){switch(a){case e.PATTERN000:return 0==(b+c)%2;case e.PATTERN001:return 0==b%2;case e.PATTERN010:return 0==c%3;case e.PATTERN011:return 0==(b+c)%3;case e.PATTERN100:return 0==(Math.floor(b/2)+Math.floor(c/3))%2;case e.PATTERN101:return 0==b*c%2+b*c%3;case e.PATTERN110:return 0==(b*c%2+b*c%3)%2;case e.PATTERN111:return 0==(b*c%3+(b+c)%2)%2;default:throw new Error("bad maskPattern:"+a)}},getErrorCorrectPolynomial:function(a){for(var b=new i([1],0),c=0;a>c;c++)b=b.multiply(new i([1,g.gexp(c)],0));return b},getLengthInBits:function(a,b){if(b>=1&&10>b)switch(a){case c.MODE_NUMBER:return 10;case c.MODE_ALPHA_NUM:return 9;case c.MODE_8BIT_BYTE:return 8;case c.MODE_KANJI:return 8;default:throw new Error("mode:"+a)}else if(27>b)switch(a){case c.MODE_NUMBER:return 12;case c.MODE_ALPHA_NUM:return 11;case c.MODE_8BIT_BYTE:return 16;case c.MODE_KANJI:return 10;default:throw new Error("mode:"+a)}else{if(!(41>b))throw new Error("type:"+b);switch(a){case c.MODE_NUMBER:return 14;case c.MODE_ALPHA_NUM:return 13;case c.MODE_8BIT_BYTE:return 16;case c.MODE_KANJI:return 12;default:throw new Error("mode:"+a)}}},getLostPoint:function(a){for(var b=a.getModuleCount(),c=0,d=0;b>d;d++)for(var e=0;b>e;e++){for(var f=0,g=a.isDark(d,e),h=-1;1>=h;h++)if(!(0>d+h||d+h>=b))for(var i=-1;1>=i;i++)0>e+i||e+i>=b||(0!=h||0!=i)&&g==a.isDark(d+h,e+i)&&f++;f>5&&(c+=3+f-5)}for(var d=0;b-1>d;d++)for(var e=0;b-1>e;e++){var j=0;a.isDark(d,e)&&j++,a.isDark(d+1,e)&&j++,a.isDark(d,e+1)&&j++,a.isDark(d+1,e+1)&&j++,(0==j||4==j)&&(c+=3)}for(var d=0;b>d;d++)for(var e=0;b-6>e;e++)a.isDark(d,e)&&!a.isDark(d,e+1)&&a.isDark(d,e+2)&&a.isDark(d,e+3)&&a.isDark(d,e+4)&&!a.isDark(d,e+5)&&a.isDark(d,e+6)&&(c+=40);for(var e=0;b>e;e++)for(var d=0;b-6>d;d++)a.isDark(d,e)&&!a.isDark(d+1,e)&&a.isDark(d+2,e)&&a.isDark(d+3,e)&&a.isDark(d+4,e)&&!a.isDark(d+5,e)&&a.isDark(d+6,e)&&(c+=40);for(var k=0,e=0;b>e;e++)for(var d=0;b>d;d++)a.isDark(d,e)&&k++;var l=Math.abs(100*k/b/b-50)/5;return c+=10*l}},g={glog:function(a){if(1>a)throw new Error("glog("+a+")");return g.LOG_TABLE[a]},gexp:function(a){for(;0>a;)a+=255;for(;a>=256;)a-=255;return g.EXP_TABLE[a]},EXP_TABLE:new Array(256),LOG_TABLE:new Array(256)},h=0;8>h;h++)g.EXP_TABLE[h]=1<<h;for(var h=8;256>h;h++)g.EXP_TABLE[h]=g.EXP_TABLE[h-4]^g.EXP_TABLE[h-5]^g.EXP_TABLE[h-6]^g.EXP_TABLE[h-8];for(var h=0;255>h;h++)g.LOG_TABLE[g.EXP_TABLE[h]]=h;i.prototype={get:function(a){return this.num[a]},getLength:function(){return this.num.length},multiply:function(a){for(var b=new Array(this.getLength()+a.getLength()-1),c=0;c<this.getLength();c++)for(var d=0;d<a.getLength();d++)b[c+d]^=g.gexp(g.glog(this.get(c))+g.glog(a.get(d)));return new i(b,0)},mod:function(a){if(this.getLength()-a.getLength()<0)return this;for(var b=g.glog(this.get(0))-g.glog(a.get(0)),c=new Array(this.getLength()),d=0;d<this.getLength();d++)c[d]=this.get(d);for(var d=0;d<a.getLength();d++)c[d]^=g.gexp(g.glog(a.get(d))+b);return new i(c,0).mod(a)}},j.RS_BLOCK_TABLE=[[1,26,19],[1,26,16],[1,26,13],[1,26,9],[1,44,34],[1,44,28],[1,44,22],[1,44,16],[1,70,55],[1,70,44],[2,35,17],[2,35,13],[1,100,80],[2,50,32],[2,50,24],[4,25,9],[1,134,108],[2,67,43],[2,33,15,2,34,16],[2,33,11,2,34,12],[2,86,68],[4,43,27],[4,43,19],[4,43,15],[2,98,78],[4,49,31],[2,32,14,4,33,15],[4,39,13,1,40,14],[2,121,97],[2,60,38,2,61,39],[4,40,18,2,41,19],[4,40,14,2,41,15],[2,146,116],[3,58,36,2,59,37],[4,36,16,4,37,17],[4,36,12,4,37,13],[2,86,68,2,87,69],[4,69,43,1,70,44],[6,43,19,2,44,20],[6,43,15,2,44,16],[4,101,81],[1,80,50,4,81,51],[4,50,22,4,51,23],[3,36,12,8,37,13],[2,116,92,2,117,93],[6,58,36,2,59,37],[4,46,20,6,47,21],[7,42,14,4,43,15],[4,133,107],[8,59,37,1,60,38],[8,44,20,4,45,21],[12,33,11,4,34,12],[3,145,115,1,146,116],[4,64,40,5,65,41],[11,36,16,5,37,17],[11,36,12,5,37,13],[5,109,87,1,110,88],[5,65,41,5,66,42],[5,54,24,7,55,25],[11,36,12],[5,122,98,1,123,99],[7,73,45,3,74,46],[15,43,19,2,44,20],[3,45,15,13,46,16],[1,135,107,5,136,108],[10,74,46,1,75,47],[1,50,22,15,51,23],[2,42,14,17,43,15],[5,150,120,1,151,121],[9,69,43,4,70,44],[17,50,22,1,51,23],[2,42,14,19,43,15],[3,141,113,4,142,114],[3,70,44,11,71,45],[17,47,21,4,48,22],[9,39,13,16,40,14],[3,135,107,5,136,108],[3,67,41,13,68,42],[15,54,24,5,55,25],[15,43,15,10,44,16],[4,144,116,4,145,117],[17,68,42],[17,50,22,6,51,23],[19,46,16,6,47,17],[2,139,111,7,140,112],[17,74,46],[7,54,24,16,55,25],[34,37,13],[4,151,121,5,152,122],[4,75,47,14,76,48],[11,54,24,14,55,25],[16,45,15,14,46,16],[6,147,117,4,148,118],[6,73,45,14,74,46],[11,54,24,16,55,25],[30,46,16,2,47,17],[8,132,106,4,133,107],[8,75,47,13,76,48],[7,54,24,22,55,25],[22,45,15,13,46,16],[10,142,114,2,143,115],[19,74,46,4,75,47],[28,50,22,6,51,23],[33,46,16,4,47,17],[8,152,122,4,153,123],[22,73,45,3,74,46],[8,53,23,26,54,24],[12,45,15,28,46,16],[3,147,117,10,148,118],[3,73,45,23,74,46],[4,54,24,31,55,25],[11,45,15,31,46,16],[7,146,116,7,147,117],[21,73,45,7,74,46],[1,53,23,37,54,24],[19,45,15,26,46,16],[5,145,115,10,146,116],[19,75,47,10,76,48],[15,54,24,25,55,25],[23,45,15,25,46,16],[13,145,115,3,146,116],[2,74,46,29,75,47],[42,54,24,1,55,25],[23,45,15,28,46,16],[17,145,115],[10,74,46,23,75,47],[10,54,24,35,55,25],[19,45,15,35,46,16],[17,145,115,1,146,116],[14,74,46,21,75,47],[29,54,24,19,55,25],[11,45,15,46,46,16],[13,145,115,6,146,116],[14,74,46,23,75,47],[44,54,24,7,55,25],[59,46,16,1,47,17],[12,151,121,7,152,122],[12,75,47,26,76,48],[39,54,24,14,55,25],[22,45,15,41,46,16],[6,151,121,14,152,122],[6,75,47,34,76,48],[46,54,24,10,55,25],[2,45,15,64,46,16],[17,152,122,4,153,123],[29,74,46,14,75,47],[49,54,24,10,55,25],[24,45,15,46,46,16],[4,152,122,18,153,123],[13,74,46,32,75,47],[48,54,24,14,55,25],[42,45,15,32,46,16],[20,147,117,4,148,118],[40,75,47,7,76,48],[43,54,24,22,55,25],[10,45,15,67,46,16],[19,148,118,6,149,119],[18,75,47,31,76,48],[34,54,24,34,55,25],[20,45,15,61,46,16]],j.getRSBlocks=function(a,b){var c=j.getRsBlockTable(a,b);if(void 0==c)throw new Error("bad rs block @ typeNumber:"+a+"/errorCorrectLevel:"+b);for(var d=c.length/3,e=[],f=0;d>f;f++)for(var g=c[3*f+0],h=c[3*f+1],i=c[3*f+2],k=0;g>k;k++)e.push(new j(h,i));return e},j.getRsBlockTable=function(a,b){switch(b){case d.L:return j.RS_BLOCK_TABLE[4*(a-1)+0];case d.M:return j.RS_BLOCK_TABLE[4*(a-1)+1];case d.Q:return j.RS_BLOCK_TABLE[4*(a-1)+2];case d.H:return j.RS_BLOCK_TABLE[4*(a-1)+3];default:return void 0}},k.prototype={get:function(a){var b=Math.floor(a/8);return 1==(1&this.buffer[b]>>>7-a%8)},put:function(a,b){for(var c=0;b>c;c++)this.putBit(1==(1&a>>>b-c-1))},getLengthInBits:function(){return this.length},putBit:function(a){var b=Math.floor(this.length/8);this.buffer.length<=b&&this.buffer.push(0),a&&(this.buffer[b]|=128>>>this.length%8),this.length++}};var l=[[17,14,11,7],[32,26,20,14],[53,42,32,24],[78,62,46,34],[106,84,60,44],[134,106,74,58],[154,122,86,64],[192,152,108,84],[230,180,130,98],[271,213,151,119],[321,251,177,137],[367,287,203,155],[425,331,241,177],[458,362,258,194],[520,412,292,220],[586,450,322,250],[644,504,364,280],[718,560,394,310],[792,624,442,338],[858,666,482,382],[929,711,509,403],[1003,779,565,439],[1091,857,611,461],[1171,911,661,511],[1273,997,715,535],[1367,1059,751,593],[1465,1125,805,625],[1528,1190,868,658],[1628,1264,908,698],[1732,1370,982,742],[1840,1452,1030,790],[1952,1538,1112,842],[2068,1628,1168,898],[2188,1722,1228,958],[2303,1809,1283,983],[2431,1911,1351,1051],[2563,1989,1423,1093],[2699,2099,1499,1139],[2809,2213,1579,1219],[2953,2331,1663,1273]],o=function(){var a=function(a,b){this._el=a,this._htOption=b};return a.prototype.draw=function(a){function g(a,b){var c=document.createElementNS("http://www.w3.org/2000/svg",a);for(var d in b)b.hasOwnProperty(d)&&c.setAttribute(d,b[d]);return c}var b=this._htOption,c=this._el,d=a.getModuleCount();Math.floor(b.width/d),Math.floor(b.height/d),this.clear();var h=g("svg",{viewBox:"0 0 "+String(d)+" "+String(d),width:"100%",height:"100%",fill:b.colorLight});h.setAttributeNS("http://www.w3.org/2000/xmlns/","xmlns:xlink","http://www.w3.org/1999/xlink"),c.appendChild(h),h.appendChild(g("rect",{fill:b.colorDark,width:"1",height:"1",id:"template"}));for(var i=0;d>i;i++)for(var j=0;d>j;j++)if(a.isDark(i,j)){var k=g("use",{x:String(i),y:String(j)});k.setAttributeNS("http://www.w3.org/1999/xlink","href","#template"),h.appendChild(k)}},a.prototype.clear=function(){for(;this._el.hasChildNodes();)this._el.removeChild(this._el.lastChild)},a}(),p="svg"===document.documentElement.tagName.toLowerCase(),q=p?o:m()?function(){function a(){this._elImage.src=this._elCanvas.toDataURL("image/png"),this._elImage.style.display="block",this._elCanvas.style.display="none"}function d(a,b){var c=this;if(c._fFail=b,c._fSuccess=a,null===c._bSupportDataURI){var d=document.createElement("img"),e=function(){c._bSupportDataURI=!1,c._fFail&&_fFail.call(c)},f=function(){c._bSupportDataURI=!0,c._fSuccess&&c._fSuccess.call(c)};return d.onabort=e,d.onerror=e,d.onload=f,d.src="data:image/gif;base64,iVBORw0KGgoAAAANSUhEUgAAAAUAAAAFCAYAAACNbyblAAAAHElEQVQI12P4//8/w38GIAXDIBKE0DHxgljNBAAO9TXL0Y4OHwAAAABJRU5ErkJggg==",void 0}c._bSupportDataURI===!0&&c._fSuccess?c._fSuccess.call(c):c._bSupportDataURI===!1&&c._fFail&&c._fFail.call(c)}if(this._android&&this._android<=2.1){var b=1/window.devicePixelRatio,c=CanvasRenderingContext2D.prototype.drawImage;CanvasRenderingContext2D.prototype.drawImage=function(a,d,e,f,g,h,i,j){if("nodeName"in a&&/img/i.test(a.nodeName))for(var l=arguments.length-1;l>=1;l--)arguments[l]=arguments[l]*b;else"undefined"==typeof j&&(arguments[1]*=b,arguments[2]*=b,arguments[3]*=b,arguments[4]*=b);c.apply(this,arguments)}}var e=function(a,b){this._bIsPainted=!1,this._android=n(),this._htOption=b,this._elCanvas=document.createElement("canvas"),this._elCanvas.width=b.width,this._elCanvas.height=b.height,a.appendChild(this._elCanvas),this._el=a,this._oContext=this._elCanvas.getContext("2d"),this._bIsPainted=!1,this._elImage=document.createElement("img"),this._elImage.style.display="none",this._el.appendChild(this._elImage),this._bSupportDataURI=null};return e.prototype.draw=function(a){var b=this._elImage,c=this._oContext,d=this._htOption,e=a.getModuleCount(),f=d.width/e,g=d.height/e,h=Math.round(f),i=Math.round(g);b.style.display="none",this.clear();for(var j=0;e>j;j++)for(var k=0;e>k;k++){var l=a.isDark(j,k),m=k*f,n=j*g;c.strokeStyle=l?d.colorDark:d.colorLight,c.lineWidth=1,c.fillStyle=l?d.colorDark:d.colorLight,c.fillRect(m,n,f,g),c.strokeRect(Math.floor(m)+.5,Math.floor(n)+.5,h,i),c.strokeRect(Math.ceil(m)-.5,Math.ceil(n)-.5,h,i)}this._bIsPainted=!0},e.prototype.makeImage=function(){this._bIsPainted&&d.call(this,a)},e.prototype.isPainted=function(){return this._bIsPainted},e.prototype.clear=function(){this._oContext.clearRect(0,0,this._elCanvas.width,this._elCanvas.height),this._bIsPainted=!1},e.prototype.round=function(a){return a?Math.floor(1e3*a)/1e3:a},e}():function(){var a=function(a,b){this._el=a,this._htOption=b};return a.prototype.draw=function(a){for(var b=this._htOption,c=this._el,d=a.getModuleCount(),e=Math.floor(b.width/d),f=Math.floor(b.height/d),g=['<table style="border:0;border-collapse:collapse;">'],h=0;d>h;h++){g.push("<tr>");for(var i=0;d>i;i++)g.push('<td style="border:0;border-collapse:collapse;padding:0;margin:0;width:'+e+"px;height:"+f+"px;background-color:"+(a.isDark(h,i)?b.colorDark:b.colorLight)+';"></td>');g.push("</tr>")}g.push("</table>"),c.innerHTML=g.join("");var j=c.childNodes[0],k=(b.width-j.offsetWidth)/2,l=(b.height-j.offsetHeight)/2;k>0&&l>0&&(j.style.margin=l+"px "+k+"px")},a.prototype.clear=function(){this._el.innerHTML=""},a}();QRCode=function(a,b){if(this._htOption={width:256,height:256,typeNumber:4,colorDark:"#000000",colorLight:"#ffffff",correctLevel:d.H},"string"==typeof b&&(b={text:b}),b)for(var c in b)this._htOption[c]=b[c];"string"==typeof a&&(a=document.getElementById(a)),this._android=n(),this._el=a,this._oQRCode=null,this._oDrawing=new q(this._el,this._htOption),this._htOption.text&&this.makeCode(this._htOption.text)},QRCode.prototype.makeCode=function(a){this._oQRCode=new b(r(a,this._htOption.correctLevel),this._htOption.correctLevel),this._oQRCode.addData(a),this._oQRCode.make(),this._el.title=a,this._oDrawing.draw(this._oQRCode),this.makeImage()},QRCode.prototype.makeImage=function(){"function"==typeof this._oDrawing.makeImage&&(!this._android||this._android>=3)&&this._oDrawing.makeImage()},QRCode.prototype.clear=function(){this._oDrawing.clear()},QRCode.CorrectLevel=d}();
`;
}

function printLabels(labels) {
    const printWindow = window.open('', '_blank');
    if (!printWindow) {
        alert('Bloccato popup: permetti finestre popup per poter stampare.');
        return;
    }
    function injectScriptText(win, code) {
        const s = win.document.createElement('script');
        s.type = 'text/javascript';
        s.text = code;
        win.document.head.appendChild(s);
    }
    try {
        injectScriptText(printWindow, getJsBarcodeLib());
        injectScriptText(printWindow, getQRCodeLib());
    } catch (e) {
        console.error('Errore iniettando le librerie:', e);
        alert('Errore iniettando le librerie: ' + e);
        return;
    }

    const payload = encodeURIComponent(JSON.stringify(labels));

    printWindow.document.write(`
<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>Etichette 10x10</title>
<style>
@page { size: 100mm 100mm; margin: 0; }
html, body {
    margin: 0; padding: 0;
    font-family: Arial, Helvetica, sans-serif;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
}
.etichetta-10x10 {
    width: 100mm; height: 100mm;
    border: 0.5px solid #000; background: white;
    padding: 2mm 2.5mm; box-sizing: border-box;
    page-break-after: always; position: relative;
    display: flex; flex-direction: column;
}
hr { border: none; border-top: 1.8px solid black; margin: 0.7mm 0; }
hr.thin { border-top: 1.8px solid black; margin: 0.5mm 0; }
.et-row { display: flex; align-items: center; gap: 1.5mm; margin-bottom: 0.3mm; }
.et-left { display: flex; align-items: center; gap: 1mm; flex-shrink: 0; }
.et-vert {
    font-size: 7pt; font-weight: bold;
    writing-mode: vertical-rl; transform: rotate(180deg);
    letter-spacing: 0.3px; white-space: nowrap; line-height: 1;
}
.et-qr, .ubi-qr { width: 8mm; height: 8mm; flex-shrink: 0; display: block; }
.et-qr img, .et-qr canvas, .ubi-qr img, .ubi-qr canvas { width: 100% !important; height: 100% !important; display: block; }
.et-body { flex: 1; min-width: 0; }
.lbl  { font-size: 9pt; font-weight: bold; display: block; line-height: 1.2; }
.val-lg { font-size: 20pt; font-weight: bold; line-height: 1; display: block; }
.val-md { font-size: 16pt; font-weight: bold; line-height: 1; display: block; }
.val-sm { font-size: 12pt; font-weight: bold; line-height: 1.2; word-break: break-all; display: block; }
.barcode-svg { width: 100%; height: 26px; margin: 0 auto 0.5mm; display: block; }
.wms { text-align: center; font-size: 10.5pt; font-weight: bold; margin-bottom: 0.5mm; }
.po-row { display: flex; justify-content: space-between; align-items: flex-start; margin: 0.8mm 0; }
.po-col { flex: 1; min-width: 0; }
.po-col.right { text-align: right; }
.po-label { font-size: 9pt; font-weight: bold; }
.po-value { font-size: 18pt; font-weight: bold; line-height: 1; display: block; word-break: break-all; overflow-wrap: break-word; }
</style>
</head>
<body>
<div id="labels"></div>
<script>
(function(){
    const labels = JSON.parse(decodeURIComponent("${payload}"));
    const container = document.getElementById('labels');
    const logo = "https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/main/logo%20ats.jpg";

    function generateLabels() {
        labels.forEach((lab, idx) => {
            const div = document.createElement('div');
            div.className = 'etichetta-10x10';
            div.innerHTML = \`
                <!-- RIGA 1: logo ATS in alto a destra -->
                <div style="text-align:right;">
                  <img style="height:9mm;" src="\${logo}">
                </div>

                <!-- RIGA 2: [COD BP vert][QR] | Codice BP centrato -->
                <div class="et-row" style="align-items:flex-start; margin-top:-3mm;">
                  <div class="et-left">
                    <span class="et-vert">COD BP</span>
                    <div class="et-qr" id="qr-bp-\${idx}" style="margin-top:-1mm;"></div>
                  </div>
                  <div class="et-body" style="text-align:center;">
                    <span class="lbl">Codice BP</span>
                    <span class="val-lg">\${lab.codiceBP||''}</span>
                  </div>
                </div>

                <hr>

                <!-- Spazio tra Codice BP e Articolo (aumentato per più separazione dal barcode) -->
                <div style="height:2.5mm;"></div>

                <!-- RIGA 3: [Articolo vert] + barcode + WMS -->
                <div style="display:flex; align-items:center; gap:1mm;">
                  <span style="font-size:7pt; font-weight:bold; writing-mode:vertical-rl; transform:rotate(180deg); letter-spacing:0.3px; white-space:nowrap; flex-shrink:0;">Articolo</span>
                  <div style="flex:1;">
                    <svg class="barcode-svg" id="barcode-\${idx}" style="width:100%;"></svg>
                    <div class="wms">\${lab.articolo||''}</div>
                  </div>
                </div>

                <hr>

                <!-- RIGA 4: PO sx / Posizione dx -->
                <div class="po-row">
                  <div class="po-col">
                    <span class="po-label">Po Nr\u00b0</span>
                    <span class="po-value">\${lab.po||''}</span>
                  </div>
                  <div class="po-col right">
                    <span class="po-label">Posizione</span>
                    <span class="po-value">\${lab.posizione||''}</span>
                  </div>
                </div>

                <hr class="thin">

                <!-- RIGA 5: [TPN vert][QR] | Part Number a destra -->
                <div class="et-row">
                  <div class="et-left">
                    <span class="et-vert">TPN</span>
                    <div class="et-qr" id="qr-pn-\${idx}"></div>
                  </div>
                  <div class="et-body" style="text-align:right;">
                    <span class="lbl">Part Number</span>
                    <span class="val-md">\${lab.pn||''}</span>
                  </div>
                </div>

                <hr style="border:none; border-top:1.8px solid black; margin-top:2mm; margin-bottom:0;">

                <!-- SPACER flessibile: spinge SN verso il basso -->
                <div style="flex:2.5;"></div>

                <!-- RIGA 6: [SN vert][QR] | SerialNumber a destra - spinto al fondo -->
                <div class="et-row" style="margin-top:0; transform:translateY(-1.5mm);">
                  <div class="et-left">
                    <span class="et-vert">SN</span>
                    <div class="et-qr" id="qr-sn-\${idx}"></div>
                  </div>
                  <div class="et-body" style="text-align:right;">
                    <span class="lbl">SerialNumber/Lotto</span>
                    <span class="val-md">\${lab.seriale||''}</span>
                  </div>
                </div>

                <!-- Spacer: spinge CDC+Ubicazione al fondo -->
                <div style="flex:1; min-height:0;"></div>

                <!-- CDC sx + Ubicazione dx -->
                <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-top:0.5mm;">
                  <div style="text-align:left;">
                    <span class="lbl">CDC</span>
                    <span class="val-sm">\${(lab.cdc&&lab.cdc.trim())||'-'}</span>
                  </div>
                  <div style="display:flex; align-items:flex-end; gap:1.5mm;">
                    <div style="text-align:right;">
                      <span class="lbl">Ubicazione</span>
                      <span class="val-sm">\${(lab.ubicazioneDestinazione&&lab.ubicazioneDestinazione.trim())||'-'}</span>
                    </div>
                    \${(lab.ubicazioneDestinazione&&lab.ubicazioneDestinazione.trim()) ? '<div class="ubi-qr" id="qr-ubi-'+idx+'"></div>' : ''}
                  </div>
                </div>
            \`;
            container.appendChild(div);

            try {
                new QRCode(document.getElementById('qr-bp-'+idx), { text: lab.codiceBP||'?', width:128, height:128, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.L });
                new QRCode(document.getElementById('qr-pn-'+idx), { text: lab.pn||'?',       width:128, height:128, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.L });
                new QRCode(document.getElementById('qr-sn-'+idx), { text: lab.seriale||'?',  width:128, height:128, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.L });
                const ubiQrEl = document.getElementById('qr-ubi-'+idx);
                if (ubiQrEl) new QRCode(ubiQrEl, { text: lab.ubicazioneDestinazione.trim(), width:128, height:128, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.L });
                const svgEl = document.getElementById('barcode-'+idx);
                if (svgEl) JsBarcode(svgEl, lab.articolo||'X', { format:"CODE128", width:1.8, height:26, displayValue:false, margin:0 });
            } catch(e) { console.error('Errore codici:', e); }
        });
        setTimeout(() => { window.print(); }, 500);
    }

    window.onafterprint = function() {
        setTimeout(() => { if (!window.closed) { window.close(); } }, 100);
    };
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', generateLabels);
    } else {
        generateLabels();
    }
})();
<\/script>
</body>
</html>
    `);

    printWindow.document.close();
    setTimeout(() => {
        if (printWindow && !printWindow.closed) { printWindow.close(); }
    }, 3000000);
}


function printLabels10x5(labels) {
    const printWindow = window.open('', '_blank');
    if (!printWindow) {
        alert('Bloccato popup: permetti finestre popup per poter stampare.');
        return;
    }
    function injectScriptText(win, code) {
        const s = win.document.createElement('script');
        s.type = 'text/javascript';
        s.text = code;
        win.document.head.appendChild(s);
    }
    try {
        injectScriptText(printWindow, getJsBarcodeLib());
        injectScriptText(printWindow, getQRCodeLib());
    } catch (e) {
        console.error('Errore iniettando le librerie:', e);
        alert('Errore iniettando le librerie: ' + e);
        return;
    }

    const payload = encodeURIComponent(JSON.stringify(labels));

    printWindow.document.write(`
<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>Etichette 10x5</title>
<style>
@page { size: 100mm 50mm; margin: 0; }
html, body {
    margin: 0; padding: 0;
    font-family: Arial, sans-serif;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
}
.etichetta-10x5 {
    width: 100mm; height: 50mm;
    border: 0.5px solid #000; background: white;
    padding: 2mm 2.5mm; box-sizing: border-box;
    page-break-after: always; position: relative; font-size: 8pt;
}
.et5-top { display: flex; align-items: center; gap: 1.5mm; margin-bottom: 1mm; }
.et5-vert {
    font-size: 7pt; font-weight: bold;
    writing-mode: vertical-rl; transform: rotate(180deg);
    letter-spacing: 0.3px; white-space: nowrap;
}
.et5-qr { width: 10mm; height: 10mm; flex-shrink: 0; }
.et5-codbp-block { flex: 1; }
.et5-codbp-label { font-size: 8pt; font-weight: bold; }
.et5-codbp-val { font-size: 13pt; font-weight: bold; line-height: 1.2; }
.et5-logo { height: 8mm; margin-left: auto; }
.et5-barcode { width: 55mm; height: 20px; display: block; margin: 1mm auto 0.5mm; }
.et5-wms { text-align: center; font-weight: bold; font-size: 9pt; margin-bottom: 0.5mm; }
.et5-footer { display: flex; align-items: center; gap: 1.5mm; margin-top: 1mm; }
.et5-info { font-size: 9pt; line-height: 1.5; flex: 1; }
</style>
</head>
<body>
<div id="labels"></div>
<script>
(function(){
    const labels = JSON.parse(decodeURIComponent("${payload}"));
    const container = document.getElementById('labels');
    const logo = "https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/main/logo%20ats.jpg";

    function generateLabels() {
        labels.forEach((lab, idx) => {
            const div = document.createElement('div');
            div.className = 'etichetta-10x5';
            div.innerHTML = \`
                <!-- HEADER: [COD BP vert][QR][testo BP][logo] -->
                <div class="et5-top">
                  <span class="et5-vert">COD BP</span>
                  <div class="et5-qr" id="qr-bp-\${idx}"></div>
                  <div class="et5-codbp-block">
                    <div class="et5-codbp-label">Codice BP</div>
                    <div class="et5-codbp-val">\${lab.codiceBP||''}</div>
                  </div>
                  <img class="et5-logo" src="\${logo}">
                </div>

                <!-- Barcode + Articolo -->
                <svg class="et5-barcode" id="barcode-\${idx}"></svg>
                <div class="et5-wms">\${lab.articolo||''}</div>

                <!-- FOOTER: [SN vert][QR][info testo] -->
                <div class="et5-footer">
                  <span class="et5-vert">SN</span>
                  <div class="et5-qr" id="qr-sn-\${idx}"></div>
                  <div class="et5-info">
                    PO Nr\u00b0: \${lab.po||''} / Pos: \${lab.posizione||''}<br>
                    Part Number: \${lab.pn||''}<br>
                    Seriale: \${lab.seriale||''}<br>
                    CDC: \${(lab.cdc&&lab.cdc.trim())||'-'} &nbsp;|&nbsp; Ubic: \${(lab.ubicazioneDestinazione&&lab.ubicazioneDestinazione.trim())||'-'}
                  </div>
                </div>
            \`;
            container.appendChild(div);

            try {
                new QRCode(document.getElementById('qr-bp-'+idx), { text: lab.codiceBP||'?', width:40, height:40, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.H });
                new QRCode(document.getElementById('qr-sn-'+idx), { text: lab.seriale||'?',  width:40, height:40, colorDark:"#000000", colorLight:"#FFFFFF", correctLevel:QRCode.CorrectLevel.H });
                const svgEl = document.getElementById('barcode-'+idx);
                if (svgEl) JsBarcode(svgEl, lab.articolo||'X', { format:"CODE128", width:1.8, height:20, displayValue:false, margin:0 });
            } catch(e) { console.error('Errore codici:', e); }
        });
        setTimeout(() => { window.print(); }, 500);
    }

    window.onafterprint = function() {
        setTimeout(() => { if (!window.closed) { window.close(); } }, 100);
    };
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', generateLabels);
    } else {
        generateLabels();
    }
})();
<\/script>
</body>
</html>
    `);

    printWindow.document.close();
    setTimeout(() => {
        if (printWindow && !printWindow.closed) { printWindow.close(); }
    }, 30000);
}


    function printAllLabels10x5() {
        const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
        if (righe.length === 0) {
            alert('Nessuna riga trovata!');
            return;
        }

        const allLabels = [];
        righe.forEach(li => {
            const data = getDataFromLi(li);
            data.serials.forEach(s => {
                allLabels.push({
                    codiceBP: data.codiceBP || '',
                    articolo: data.articolo || '',
                    po: data.riferimentoOrdine || data.riferimento || '',
                    pn: data.pn || '',
                    posizione: data.posizione || '',
                    seriale: s.seriale || '',
                    cdc: s.cdc || data.cdc || '',
                    ubicazioneDestinazione: s.ubicazioneDestinazione || ''
                });
            });
        });

        if (allLabels.length === 0) {
            alert('Nessun seriale trovato per la stampa delle etichette!');
            return;
        }

        printLabels10x5(allLabels);
    }

function printAllLabelsFromPNInfo() {
    const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
    if (righe.length === 0) {
        alert('Nessuna riga trovata!');
        return;
    }

    const allLabels = [];

    righe.forEach(li => {
        if (li.querySelector('#shootInput')) return;

        const serialeDiv = Array.from(li.querySelectorAll('div')).find(div =>
            /Seriale\s*Atteso:/i.test(div.textContent)
        );
        if (!serialeDiv) return;

        const serialeMatch = serialeDiv.textContent.match(/(?:Seriale|Lotto)\s*Atteso?:\s*([^<\s]+)(?=\s|<|$)/i);
        if (!serialeMatch) return;

        const seriale = serialeMatch[1].trim();

        const data = getDataFromLi(li);

        allLabels.push({
            codiceBP: data.codiceBP || '',
            articolo: data.articolo || '',
            po: data.riferimentoOrdine || data.riferimento || '',
            pn: data.pn || '',
            posizione: data.posizione || '',
            seriale: seriale
        });
    });

    if (allLabels.length === 0) {
        alert('Nessun seriale atteso trovato!');
        return;
    }

    printLabels10x5(allLabels);
}

function printLabelsForRow(dataRow) {
    const labels = dataRow.serials.map(s => ({
        codiceBP: dataRow.codiceBP || '',
        articolo: dataRow.articolo || '',
        po: dataRow.riferimentoOrdine || dataRow.riferimento || '',
        pn: dataRow.pn || '',
        posizione: dataRow.posizione || '',
        seriale: s.seriale || '',
        cdc: s.cdc || dataRow.cdc || '',
        ubicazioneDestinazione: s.ubicazioneDestinazione || ''
    }));
    printLabels(labels);
}

    function printLabels10x5ForRow(dataRow) {
        const labels = dataRow.serials.map(s => ({
            codiceBP: dataRow.codiceBP || '',
            articolo: dataRow.articolo || '',
            po: dataRow.riferimentoOrdine || dataRow.riferimento || '',
            pn: dataRow.pn || '',
            posizione: dataRow.posizione || '',
            seriale: s.seriale || '',
            cdc: s.cdc || dataRow.cdc || '',
            ubicazioneDestinazione: s.ubicazioneDestinazione || ''
        }));

        printLabels10x5(labels);
    }

function addPrintButtonsToRows() {
    // Verbale di scarico (/GRN/VDS/): righe colli senza seriali → niente stampa/CDC/ubicazione
    if (location.pathname.includes('/GRN/VDS/')) {
        document.querySelectorAll('.stampa-wrapper').forEach(w => w.remove());
        return;
    }
    const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
    if (righe.length === 0) {
        console.log('Nessuna riga trovata nella pagina');
        return;
    }

    righe.forEach((li, idx) => {
        if (li.querySelector('#shootInput')) {
            console.log('Trovata riga di ricerca, salto');
            return;
        }

        if (li.querySelector('input#odaSelected')) {
            console.log('Trovato checkbox odaSelected, salto la riga');
            return;
        }
        if (li.querySelector('input#odaSelectAll')) {
            console.log('Trovato checkbox odaSelectAll, salto la riga');
            return;
        }

        console.log('Aggiungo pulsanti alla riga', idx);

        const existingBtns = li.querySelectorAll('.btn-print-etichetta, .btn-print-etichetta-small, .btn-container');
        existingBtns.forEach(btn => btn.remove());

        // ===== UBICAZIONE ARTICOLO (riga "Rif:", a destra) → ereditata da tutte le righe seriale =====
        if (!li.querySelector('.ubi-art-btn')) {
            const rifDiv = Array.from(li.querySelectorAll("div[id^='item-'] > div")).find(d =>
                /^Rif:/i.test((d.querySelector(':scope > b')?.textContent || '').trim()));
            if (rifDiv) {
                const grnArt = document.getElementById('numeroGRN')?.textContent?.trim() || 'unknown';
                const artKey = `ubi-art-${grnArt}-${idx}`;
                const artBtn = document.createElement('button');
                artBtn.type = 'button';
                artBtn.className = 'ubi-art-btn';
                artBtn.style.cssText = `
                    margin-left: auto; padding: 0 4px; border-radius: 4px; border: 1.5px solid #6c757d;
                    font-size: 15px; font-weight: 600; line-height: 1; background: #f8f9fa; cursor: pointer;
                    box-sizing: border-box; height: calc(1em + 1mm + 3px);
                    width: calc(23ch + 11px);
                    text-align: center; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
                `;
                setUbicazioneBtn(artBtn, sessionStorage.getItem(artKey) || '');
                artBtn.title = (artBtn.dataset.ubi ? `Ubicazione articolo: ${artBtn.dataset.ubi}` : 'Ubicazione per tutte le righe') + ' (applicata a tutti i seriali)';
                artBtn.addEventListener('click', e => {
                    e.preventDefault();
                    e.stopPropagation();
                    apriSceltaUbicazione(artBtn, artKey, valore => {
                        // Propaga a tutte le righe seriale di questo articolo (poi modificabili singolarmente)
                        li.querySelectorAll("div[id^='dropdown-'] ul > li .ubi-btn").forEach(rowBtn => {
                            setUbicazioneBtn(rowBtn, valore);
                            const k = rowBtn.dataset.key;
                            if (k) { if (valore) sessionStorage.setItem(k, valore); else sessionStorage.removeItem(k); }
                        });
                    });
                });
                rifDiv.appendChild(artBtn);
            }
        }

        if (li.querySelector('.stampa-wrapper')) {
            return;
        }

        const dropdownSub = li.querySelector("div[id^='dropdown-']");
        if (dropdownSub) {
            dropdownSub.style.display = 'block';
            const serialRowsSub = dropdownSub.querySelectorAll("ul > li");
            serialRowsSub.forEach((sr, srIdx) => {
                if (sr.querySelector('.cdc-select')) return;

                const grnNumber = document.getElementById('numeroGRN')?.textContent?.trim() || 'unknown';
                const storageKey = `cdc-${grnNumber}-${idx}-${srIdx}`;

const select = document.createElement('select');
select.className = 'cdc-select';
select.style.cssText = `
    margin-left: auto;
    display: block;
    padding: 0 3px;
    border-radius: 4px;
    border: 1.5px solid #17a2b8;
    font-size: 15px;
    font-weight: bold;
    text-align-last: center;
    line-height: 1;
    box-sizing: border-box;
    height: calc(1em + 1mm + 3px); /* altezza carattere + 1mm + bordi */
    background: #f8f9fa;
    cursor: pointer;
    width: 60px;
`;

['- CDC -', 'IT2V', 'IT2N', 'IT7V', 'IT7N', 'IT6V', 'IT6N'].forEach(opt => {
    const option = document.createElement('option');
    option.value = opt === '- CDC -' ? '' : opt;
    option.textContent = opt;
    select.appendChild(option);
});

const savedCdc = sessionStorage.getItem(storageKey);
if (savedCdc) {
    select.value = savedCdc;
}

// ===== AUTO-POPOLAMENTO CDC DA FOGLIO =====
// Legge il Rif della riga e cerca nel map
(async () => {
    const cdcMap = await loadCdcMap();

    // Estrai il Rif dalla riga (primissimi 4 caratteri come fa riferimentoPulito)
    // ma qui usiamo il riferimento completo per matchare meglio
    const data = getDataFromLi(li);
    const rifCompleto = (data.riferimentoOrdine || data.riferimento || '').trim();
    const rifPulito   = data.riferimentoPulito || '';

    // Prova prima con il riferimento completo, poi con i primi 4 caratteri
    let cdcFromSheet = cdcMap[rifCompleto] || cdcMap[rifPulito] || '';

    // Aggiorna il select SOLO se non c'è già un valore salvato manualmente
    if (!savedCdc && cdcFromSheet && select) {
        // Aggiungi l'opzione se non è già nella lista standard
        const opzioniStandard = ['IT2V','IT2N','IT7V','IT7N','IT6V','IT6N'];
        if (!opzioniStandard.includes(cdcFromSheet)) {
            const extraOpt = document.createElement('option');
            extraOpt.value = cdcFromSheet;
            extraOpt.textContent = cdcFromSheet;
            select.appendChild(extraOpt);
        }
        select.value = cdcFromSheet;
        select.style.borderColor = '#28a745'; // verde = popolato da foglio
        select.title = `CDC da foglio: ${cdcFromSheet} (Rif: ${rifCompleto || rifPulito})`;

        // Salva anche in sessionStorage così rimane se la pagina si riaggiorna
        const currentGrn = document.getElementById('numeroGRN')?.textContent?.trim() || 'unknown';
        sessionStorage.setItem(`cdc-${currentGrn}-${idx}-${srIdx}`, cdcFromSheet);
    }
})();

select.addEventListener('change', () => {
    const currentGrn = document.getElementById('numeroGRN')?.textContent?.trim() || 'unknown';
    sessionStorage.setItem(`cdc-${currentGrn}-${idx}-${srIdx}`, select.value);
    select.style.borderColor = '#17a2b8'; // torna al colore normale se modificato manualmente
    select.title = 'Modificato manualmente';
});

                // ===== PULSANTE UBICAZIONE (a sinistra del CDC) =====
                const ubiKey = `ubi-${grnNumber}-${idx}-${srIdx}`;
                const ubiBtn = document.createElement('button');
                ubiBtn.type = 'button';
                ubiBtn.className = 'ubi-btn';
                ubiBtn.style.cssText = `
                    padding: 0 4px; border-radius: 4px; border: 1.5px solid #6c757d;
                    font-size: 15px; font-weight: 600; line-height: 1; background: #f8f9fa; cursor: pointer;
                    box-sizing: border-box; height: calc(1em + 1mm + 3px);
                    width: calc(23ch + 11px); /* es. CE71-STK-S01-C01-01-123 */
                    text-align: center; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
                `;
                ubiBtn.dataset.key = ubiKey;
                const ubiArt = sessionStorage.getItem(`ubi-art-${grnNumber}-${idx}`) || '';
                let ubiRiga = sessionStorage.getItem(ubiKey) || '';
                if (!ubiRiga && ubiArt) { ubiRiga = ubiArt; sessionStorage.setItem(ubiKey, ubiArt); } // nuovi seriali ereditano
                setUbicazioneBtn(ubiBtn, ubiRiga);
                ubiBtn.addEventListener('click', e => {
                    e.preventDefault();
                    e.stopPropagation();
                    apriSceltaUbicazione(ubiBtn, ubiKey);
                });

                const ubiCdcBox = document.createElement('div');
                ubiCdcBox.className = 'ubi-cdc-box';
                ubiCdcBox.style.cssText = 'margin-left:auto; display:flex; flex-direction:column; align-items:flex-end; gap:4.5mm;';
                ubiCdcBox.appendChild(select);   // CDC sulla riga Quantità/Seriale

                // Ubicazione sulla riga "Stato Logico", allineata a destra:
                // così non aumenta l'altezza della riga sopra
                const statoDiv = Array.from(sr.querySelectorAll(':scope > div')).find(d =>
                    /^Stato Logico/i.test((d.querySelector(':scope > strong')?.textContent || '').trim()));
                if (statoDiv) {
                    statoDiv.style.display = 'flex';
                    statoDiv.style.alignItems = 'center';
                    ubiBtn.style.marginLeft = 'auto';
                    statoDiv.appendChild(ubiBtn);
                } else {
                    ubiCdcBox.appendChild(ubiBtn); // fallback: sotto al CDC
                }

                const flexDiv = sr.querySelector("div[style*='display:flex']");
                if (flexDiv) {
                    flexDiv.appendChild(ubiCdcBox);
                } else {
                    sr.appendChild(ubiCdcBox);
                }
            });
        }

        const wrapper = document.createElement('div');
        wrapper.className = 'stampa-wrapper';
        wrapper.style.cssText = 'position: relative; display: inline-block; margin-right: 8px;';

        const btnStampa = document.createElement('button');
        btnStampa.style.cssText = 'padding: 0px 0px; border-radius: 4px; cursor: pointer; background: #343a40; border: 2px solid #23272b; color: white; font-size: 25px;';
        btnStampa.innerText = '🖨️';
        btnStampa.title = 'Opzioni di stampa etichetta';

        const dropdown = document.createElement('div');
        dropdown.style.cssText = `
            display: none;
            position: absolute;
            top: 100%;
            left: 0;
            background: white;
            border: 1px solid #ccc;
            border-radius: 4px;
            box-shadow: 0 4px 8px rgba(0,0,0,0.2);
            z-index: 1000;
            padding: 6px;
            margin-top: 4px;
            gap: 8px;
            min-width: fit-content;
            flex-direction: row;
        `;

        const opt10x10 = document.createElement('button');
        opt10x10.style.cssText = 'padding: 14px 20px; background: #28a745; color: white; border: none; border-radius: 4px; font-size: 18px; cursor: pointer; white-space: nowrap;';
        opt10x10.innerText = '🖨️ 10x10';
        opt10x10.onclick = async (e) => {
            e.stopPropagation();
            dropdown.style.display = 'none';
            await waitForSerials(5000);
            const data = getDataFromLi(li);
            printLabelsForRow(data);
        };

        const opt10x5 = document.createElement('button');
        opt10x5.style.cssText = 'padding: 14px 20px; background: #17a2b8; color: white; border: none; border-radius: 4px; font-size: 18px; cursor: pointer; white-space: nowrap;';
        opt10x5.innerText = '🖨️ 10x5 ';
        opt10x5.onclick = async (e) => {
            e.stopPropagation();
            dropdown.style.display = 'none';
            await waitForSerials(5000);
            const data = getDataFromLi(li);
            printLabels10x5ForRow(data);
        };

        dropdown.appendChild(opt10x10);
        dropdown.appendChild(opt10x5);

        btnStampa.onclick = (e) => {
            e.stopPropagation();
            const isOpen = dropdown.style.display === 'flex';
            document.querySelectorAll('.stampa-wrapper > div:nth-child(2)').forEach(d => {
                d.style.display = 'none';
            });
            if (!isOpen) {
                dropdown.style.display = 'flex';
            }
        };

        wrapper.appendChild(btnStampa);
        wrapper.appendChild(dropdown);
        li.appendChild(wrapper);

        document.addEventListener('click', () => {
            document.querySelectorAll('.stampa-wrapper > div:nth-child(2)').forEach(d => {
                d.style.display = 'none';
            });
        });

        const actionArea = li.querySelector('.item-media, .item-after, .item-title, .item-inner') || li;

        if (actionArea) {
            if (actionArea.classList.contains('item-inner')) {
                actionArea.style.display = 'flex';
                actionArea.style.alignItems = 'center';
                actionArea.style.justifyContent = 'space-between';
                actionArea.style.width = '100%';

                const textContainer = document.createElement('div');
                while (actionArea.firstChild) {
                    textContainer.appendChild(actionArea.firstChild);
                }
                actionArea.appendChild(textContainer);
                actionArea.appendChild(wrapper);
            } else {
                actionArea.appendChild(wrapper);
            }
        }
    });
}

function addSearchBar() {
    if (document.getElementById('grn-search-bar')) return;

    if (!document.getElementById('grn-search-styles')) {
        const s = document.createElement('style');
        s.id = 'grn-search-styles';
        s.textContent = `
            .grn-row-hidden {
                display: none !important;
            }
            .grn-row-filter-match {
                box-shadow: inset 5px 0 0 #0d6efd,
                            inset 0 0 0 2000px rgba(13,110,253,0.07) !important;
            }
            .grn-row-scroll-match {
                box-shadow: inset 5px 0 0 #28a745,
                            inset 0 0 0 2000px rgba(40,167,69,0.07) !important;
            }
            .grn-row-scroll-active {
                box-shadow: inset 5px 0 0 #ffc107,
                            inset 0 0 0 2000px rgba(255,193,7,0.15) !important;
            }
            #grn-search-bar {
                resize: both;
                overflow: auto;
                min-width: 250px;
                min-height: 180px;
            }
            #grn-search-handle {
                cursor: grab;
                user-select: none;
                background: #0d6efd;
                color: white;
                border-radius: 7px 7px 0 0;
                padding: 5px 10px;
                font-size: 12px;
                font-weight: bold;
                display: flex;
                justify-content: space-between;
                align-items: center;
                margin: -10px -14px 5px -14px;
            }
            #grn-search-handle:active {
                cursor: grabbing;
            }
        `;
        document.head.appendChild(s);
    }

    const bar = document.createElement('div');
    bar.id = 'grn-search-bar';
    Object.assign(bar.style, {
        position: 'fixed',
        top: '70px',
        right: '120px',
        zIndex: '99999',
        background: '#fff',
        border: '2px solid #0d6efd',
        borderRadius: '10px',
        padding: '10px 14px',
        boxShadow: '0 4px 18px rgba(0,0,0,0.18)',
        display: 'none',
        flexDirection: 'column',
        gap: '7px',
        minWidth: '250px',
        fontFamily: 'Arial, sans-serif'
    });

    // ===== HANDLE DRAG =====
    const handle = document.createElement('div');
    handle.id = 'grn-search-handle';
    handle.innerHTML = '⠿ Cerca nelle righe';

    let isDragging = false;
    let dragOffsetX = 0;
    let dragOffsetY = 0;

    handle.addEventListener('mousedown', (e) => {
        isDragging = true;
        dragOffsetX = e.clientX - bar.getBoundingClientRect().left;
        dragOffsetY = e.clientY - bar.getBoundingClientRect().top;
        handle.style.cursor = 'grabbing';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isDragging) return;
        let newLeft = e.clientX - dragOffsetX;
        let newTop = e.clientY - dragOffsetY;

        // Limiti schermo
        newLeft = Math.max(0, Math.min(window.innerWidth - bar.offsetWidth, newLeft));
        newTop = Math.max(0, Math.min(window.innerHeight - bar.offsetHeight, newTop));

        bar.style.left = newLeft + 'px';
        bar.style.top = newTop + 'px';
        bar.style.right = 'auto';
    });

    document.addEventListener('mouseup', () => {
        isDragging = false;
        handle.style.cursor = 'grab';
    });

    bar.appendChild(handle);



    // ===== SELECT TIPO =====
    const select = document.createElement('select');
    select.id = 'grn-search-type';
    Object.assign(select.style, {
        width: '100%',
        padding: '4px 6px',
        borderRadius: '5px',
        border: '1.5px solid #0d6efd',
        fontSize: '13px'
    });
    [
        { value: 'generic',   label: '🔤 Testo generico 🔻' },
        { value: 'rif',       label: '📋 Riferimento (Rif) 🔻' },
        { value: 'posizione', label: '📍 Posizione 🔻' },
        { value: 'pn',        label: '🔢 Part Number 🔻' },
        { value: 'seriale',   label: '#️⃣ Seriale / Lotto 🔻' },
        { value: 'articolo',  label: '📦 Articolo 🔻' },
    ].forEach(o => {
        const opt = document.createElement('option');
        opt.value = o.value;
        opt.textContent = o.label;
        select.appendChild(opt);
    });
    bar.appendChild(select);

    // ===== INPUT + MODO =====
    const inputRow = document.createElement('div');
    inputRow.style.display = 'flex';
    inputRow.style.gap = '6px';

    const input = document.createElement('input');
    input.id = 'grn-search-input';
    input.type = 'text';
    input.placeholder = 'Digita qui...';
    Object.assign(input.style, {
        flex: '1',
        padding: '5px 8px',
        borderRadius: '5px',
        border: '1.5px solid #aaa',
        fontSize: '13px'
    });

    const modeBtn = document.createElement('button');
    modeBtn.id = 'grn-search-mode';
    modeBtn.dataset.mode = 'filter';
    modeBtn.textContent = '🔽 Filtra';
    Object.assign(modeBtn.style, {
        padding: '4px 8px',
        borderRadius: '5px',
        border: '1.5px solid #fd7e14',
        background: '#fd7e14',
        color: 'white',
        fontSize: '12px',
        cursor: 'pointer',
        whiteSpace: 'nowrap'
    });
    modeBtn.onclick = () => {
        if (modeBtn.dataset.mode === 'filter') {
            modeBtn.dataset.mode = 'highlight';
            modeBtn.textContent = '🎯 Scroll';
            modeBtn.style.background = '#6f42c1';
            modeBtn.style.borderColor = '#6f42c1';
        } else {
            modeBtn.dataset.mode = 'filter';
            modeBtn.textContent = '🔽 Filtra';
            modeBtn.style.background = '#fd7e14';
            modeBtn.style.borderColor = '#fd7e14';
        }
        clearSearch();
        if (input.value.trim()) executeSearch(input.value.trim());
    };

    inputRow.appendChild(input);
    inputRow.appendChild(modeBtn);
    bar.appendChild(inputRow);

    // ===== BOTTONI CERCA / RESET =====
    const actionRow = document.createElement('div');
    actionRow.style.display = 'flex';
    actionRow.style.gap = '6px';
    actionRow.style.alignItems = 'center';

    const btnSearch = document.createElement('button');
    btnSearch.textContent = '🔍 Cerca';
    Object.assign(btnSearch.style, {
        flex: '1',
        padding: '5px',
        borderRadius: '5px',
        border: 'none',
        background: '#0d6efd',
        color: 'white',
        fontWeight: 'bold',
        fontSize: '13px',
        cursor: 'pointer'
    });

    const btnReset = document.createElement('button');
    btnReset.textContent = '✖ Reset';
    Object.assign(btnReset.style, {
        flex: '1',
        padding: '5px',
        borderRadius: '5px',
        border: 'none',
        background: '#dc3545',
        color: 'white',
        fontWeight: 'bold',
        fontSize: '13px',
        cursor: 'pointer'
    });

    const counter = document.createElement('span');
    counter.id = 'grn-search-counter';
    counter.style.fontSize = '12px';
    counter.style.color = '#555';
    counter.style.minWidth = '50px';
    counter.style.textAlign = 'right';

    actionRow.appendChild(btnSearch);
    actionRow.appendChild(btnReset);
    actionRow.appendChild(counter);
    bar.appendChild(actionRow);

    // ===== NAVIGAZIONE SCROLL =====
    const navRow = document.createElement('div');
    navRow.id = 'grn-search-nav';
    navRow.style.display = 'none';
    navRow.style.gap = '6px';
    navRow.style.alignItems = 'center';
    navRow.style.justifyContent = 'center';

    const btnPrev = document.createElement('button');
    btnPrev.textContent = '⬆ Prec';
    const btnNext = document.createElement('button');
    btnNext.textContent = '⬇ Succ';
    [btnPrev, btnNext].forEach(b => {
        Object.assign(b.style, {
            flex: '1',
            padding: '4px',
            borderRadius: '5px',
            border: 'none',
            background: '#6f42c1',
            color: 'white',
            fontSize: '12px',
            cursor: 'pointer'
        });
    });
    const navLabel = document.createElement('span');
    navLabel.id = 'grn-search-nav-label';
    navLabel.style.fontSize = '12px';
    navLabel.style.color = '#555';

    navRow.appendChild(btnPrev);
    navRow.appendChild(navLabel);
    navRow.appendChild(btnNext);
    bar.appendChild(navRow);

    document.body.appendChild(bar);

    // ===== LOGICA RICERCA =====
    let currentResults = [];
    let currentIndex = 0;

    function getRowText(li, type) {
        const data = getDataFromLi(li);
        switch(type) {
            case 'rif':       return (data.riferimento + ' ' + data.riferimentoOrdine).toLowerCase();
            case 'posizione': return (data.posizione || '').toLowerCase();
            case 'pn':        return (data.pn || '').toLowerCase();
            case 'seriale':   return data.serials.map(s => s.seriale).join(' ').toLowerCase();
            case 'articolo':  return (data.articolo || '').toLowerCase();
            default:          return (li.innerText || li.textContent || '').toLowerCase();
        }
    }

    function clearRowClasses(li) {
        li.classList.remove(
            'grn-row-hidden',
            'grn-row-filter-match',
            'grn-row-scroll-match',
            'grn-row-scroll-active'
        );
    }

    function executeSearch(query) {
        const type = select.value;
        const mode = modeBtn.dataset.mode;
        const q = query.trim().toLowerCase();
        if (!q) { clearSearch(); return; }

        const righe = document.querySelectorAll('li.item-content.item-input.item-input-outline');
        currentResults = [];

        righe.forEach(li => {
            clearRowClasses(li);
            const match = getRowText(li, type).includes(q);
            if (mode === 'filter') {
                if (match) { li.classList.add('grn-row-filter-match'); currentResults.push(li); }
                else li.classList.add('grn-row-hidden');
            } else {
                if (match) { li.classList.add('grn-row-scroll-match'); currentResults.push(li); }
            }
        });

        counter.textContent = `${currentResults.length} trovati`;
        counter.style.color = currentResults.length > 0 ? '#28a745' : '#dc3545';

        if (mode === 'highlight' && currentResults.length > 0) {
            navRow.style.display = 'flex';
            currentIndex = 0;
            scrollToResult(0);
        } else {
            navRow.style.display = 'none';
        }
    }

    reapplySearchFn = executeSearch;

    function scrollToResult(idx) {
        if (currentResults.length === 0) return;
        idx = (idx + currentResults.length) % currentResults.length;
        currentIndex = idx;
        currentResults.forEach((li, i) => {
            li.classList.remove('grn-row-scroll-active', 'grn-row-scroll-match');
            li.classList.add(i === idx ? 'grn-row-scroll-active' : 'grn-row-scroll-match');
        });
        currentResults[idx].scrollIntoView({ behavior: 'smooth', block: 'center' });
        navLabel.textContent = `${idx + 1} / ${currentResults.length}`;
    }

    function clearSearch() {
        document.querySelectorAll('li.item-content.item-input.item-input-outline').forEach(li => {
            clearRowClasses(li);
        });
        currentResults = [];
        currentIndex = 0;
        counter.textContent = '';
        navRow.style.display = 'none';
        navLabel.textContent = '';
    }

    // ===== EVENT LISTENERS =====
    btnSearch.onclick = () => executeSearch(input.value);
    btnReset.onclick = () => { input.value = ''; clearSearch(); };
    btnPrev.onclick = () => scrollToResult(currentIndex - 1);
    btnNext.onclick = () => scrollToResult(currentIndex + 1);
    input.addEventListener('keydown', e => {
        if (e.key === 'Enter') executeSearch(input.value);
        if (e.key === 'Escape') { input.value = ''; clearSearch(); }
    });
    let debounceTimer;
    input.addEventListener('input', () => {
        clearTimeout(debounceTimer);
        debounceTimer = setTimeout(() => {
            if (input.value.trim().length >= 2) executeSearch(input.value);
            else if (input.value.trim() === '') clearSearch();
        }, 350);
    });
}

    function reapplyActiveFilterIfNeeded() {
        const input = document.getElementById('grn-search-input');
        const modeBtn = document.getElementById('grn-search-mode');
        if (!input || !modeBtn) return;
        const q = input.value.trim();
        if (!q) return;
        if (modeBtn.dataset.mode !== 'filter') return;
        if (typeof reapplySearchFn === 'function') {
            reapplySearchFn(q);
        }
    }

    function addExportAndPrintUI() {
        // Verbale di scarico: menu e ricerca GRN non pertinenti (il Verbale ha i suoi pulsanti)
        if (location.pathname.includes('/GRN/VDS/')) return;
        const modal = document.querySelector('.sheet-modal-inner .sheet-modal-swipe-step');
        if (!modal) return;

        const existingWrapper = document.getElementById('export-print-wrapper');
        if (existingWrapper) existingWrapper.remove();

        const wrapper = document.createElement('div');
        wrapper.id = 'export-print-wrapper';

        Object.assign(wrapper.style, {
            display: 'flex',
            flexDirection: 'row',
            flexWrap: 'wrap',
            gap: '10px',
            padding: '10px',
            marginTop: '20px',
            borderTop: '1px solid #ddd',
            justifyContent: 'space-between',
            width: '100%',
            boxSizing: 'border-box'
        });

        const buttonStyle = {
            flex: '1',
            minWidth: '120px',
            textAlign: 'center',
            padding: '8px 5px',
            margin: '2px',
            fontSize: '12px',
            border: 'none',
            borderRadius: '4px',
            cursor: 'pointer',
            color: 'white',
            fontWeight: 'bold'
        };

        const buttons = [
            { text: '📤 Estrai Dati', color: '#0d6efd', click: downloadCSV },
            { text: '🖨️ 10x10', color: '#28a745', click: printAllLabels },
            { text: '🖨️ 10x5', color: '#17a2b8', click: printAllLabels10x5 },
            { text: '🖨️ 10x5 Seriale Atteso', color: '#6f42c1', click: printAllLabelsFromPNInfo }
        ];

        buttons.forEach(btnData => {
            const btn = document.createElement('button');
            btn.innerText = btnData.text;
            Object.assign(btn.style, buttonStyle, { backgroundColor: btnData.color });
            btn.addEventListener('click', btnData.click);
            wrapper.appendChild(btn);
        });

        modal.appendChild(wrapper);

        // Pulsante apri ricerca (floating trigger)
if (!document.getElementById('grn-search-trigger')) {
    const trigger = document.createElement('button');
    trigger.id = 'grn-search-trigger';
    trigger.textContent = '🔍';
    trigger.title = 'Apri barra di ricerca righe';
    Object.assign(trigger.style, {
        position: 'fixed',
        bottom: '50px',
        right: '50px',
        zIndex: '99998',
        background: '#0d6efd',
        color: 'white',
        border: 'none',
        borderRadius: '50%',
        width: '46px',
        height: '46px',
        fontSize: '22px',
        cursor: 'pointer',
        boxShadow: '0 3px 12px rgba(0,0,0,0.25)'
    });
    trigger.onclick = () => {
        const bar = document.getElementById('grn-search-bar');
        if (bar) bar.style.display = bar.style.display === 'none' ? 'flex' : 'none';
        else addSearchBar();
    };
    document.body.appendChild(trigger);
}
addSearchBar();

        const style = document.createElement('style');
        style.textContent = `
            #export-print-wrapper button {
                transition: opacity 0.2s;
            }
            #export-print-wrapper button:hover {
                opacity: 0.9;
            }
            #export-print-wrapper button:active {
                transform: translateY(1px);
            }
        `;
        document.head.appendChild(style);

        addPrintButtonsToRows();
    }

        if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function() {
            addExportAndPrintUI();
            setInterval(() => {
                addPrintButtonsToRows();
                reapplyActiveFilterIfNeeded();
            }, 1500);
        });
    } else {
        addExportAndPrintUI();
        setInterval(() => {
            addPrintButtonsToRows();
            reapplyActiveFilterIfNeeded();
        }, 1500);
    }

// Sul Verbale di scarico 'grn' puo' non esistere: qui il modulo ha finito
if (location.pathname.includes('/GRN/VDS/') && typeof grn === 'undefined') return;
const originalSalvaDocumento = grn.salvaDocumento;

grn.salvaDocumento = function(...args) {
    originalSalvaDocumento.apply(this, args);
    console.log("✅ Conferma Entrata Merci cliccato, avvio downloadCSV");
    downloadCSV();
};
    // Invalida cache CDC se l'utente naviga (es. cambia GRN)
const origPushState = history.pushState;
history.pushState = function(...args) {
    cdcMapCache = null;
    return origPushState.apply(this, args);
};
    // Invalida cache e riapplica CDC al cambio GRN
let lastGrnNumber = '';
setInterval(() => {
    const currentGrn = document.getElementById('numeroGRN')?.textContent?.trim() || '';
    if (currentGrn && currentGrn !== lastGrnNumber) {
        console.log(`🔄 GRN cambiato da "${lastGrnNumber}" a "${currentGrn}" — ricarico CDC map`);
        lastGrnNumber = currentGrn;
        cdcMapCache = null;
        cdcMapTimestamp = 0;
        // Rimuovi tutti i select CDC esistenti così vengono ricreati con i nuovi valori
        document.querySelectorAll('.ubi-cdc-box, .cdc-select, .ubi-btn, .ubi-art-btn').forEach(s => s.remove());
        // Rilancia addPrintButtonsToRows che ricreerà i select e popolerà i CDC
        addPrintButtonsToRows();
    }
}, 1000);

})();
}
});

/* ================================================================================
   MODULO: GRN: Etichette Collo BOM + CSV Distinta   (origine: 12.2)
================================================================================ */
MODULI.push({
id: 'grn-bom',
nome: 'GRN: Etichette Collo BOM + CSV Distinta',
descrizione: 'Packing list BOM, Material Code, Genera Lotto, pulsante Home, ricerca VDS',
pagine: ['http://172.18.20.20/*', 'http://172.18.20.20:8095/*'],
avvia() {
(function() {
    'use strict';
    const LOGO_URL = "https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/logo%20ats.jpg";
    const LOGO_URL2 = "https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/PackingList.png";

    // ===================== CONFIG =====================
    // La distinta ora è gestita nativamente dalla WebApp (bom-section-*):
    // non si carica più il CSV BOM esterno. Resta solo il Catalogo BP (Material Code padre).
    let catalogoBP = {};
    const CATALOGO_BP_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTvprxVE4qAvY5PMFEoz1tUi3yIynkE0fjCAebj10_v3wJEj-ezdtgYvJawAh2DqLX40f3pH6WUcDbS/pub?gid=1382717559&single=true&output=csv";
    // ===================== UTILITY =====================
    const BOM_SEL = "[id^='bom-section-']";

    function getArticolo(li) {
        const header = li.querySelector("div[style*='display: flex']");
        if (!header) return '';
        const codeDiv = header.querySelector("div:nth-of-type(2)");
        if (!codeDiv) return '';
        return codeDiv.textContent.split('|')[0].trim().toUpperCase();
    }

    // Padre BOM = riga con l'avviso nativo "Articolo Con BOM"
    function isPadreBOM(li) {
        return Array.from(li.querySelectorAll('i.fa-exclamation')).some(i => {
            const box = i.closest('div');
            return box && /Articolo\s+Con\s+BOM/i.test(box.textContent);
        });
    }

    // Material Code padre dal Catalogo BP, senza zeri iniziali
    function getMaterialCodePadre(articolo) {
        const mc = (catalogoBP[articolo] || '').trim();
        return mc.replace(/^0+(?=\d)/, '') || '—';
    }

    // Seriale/lotto di una riga seriale, ignorando la sezione distinta
    function getSerialeRiga(sr) {
        const clone = sr.cloneNode(true);
        clone.querySelectorAll(`${BOM_SEL}, select`).forEach(el => el.remove());
        const txt = (clone.innerText || clone.textContent || '').trim();
        const match = txt.match(/(?:Seriale|Lotto)[\s:]+([A-Za-z0-9_-]+)/i);
        return match ? match[1].trim() : '';
    }

    // Righe seriale del padre: [{ seriale, bom }] (bom = elemento bom-section o null)
    function getRigheSeriali(li) {
        const out = [];
        li.querySelectorAll("div[id^='dropdown-'] ul > li").forEach(sr => {
            const seriale = getSerialeRiga(sr);
            if (seriale) out.push({ seriale, bom: sr.querySelector(BOM_SEL) });
        });
        return out;
    }

    function getSeriali(li) {
        return getRigheSeriali(li).map(r => r.seriale);
    }

    // Figli dalla distinta esplosa: codice | (materiale) | PN | Lotto/Seriale, Qtà
    function getFigliDaPagina(bomEl) {
        if (!bomEl) return [];
        const figli = [];
        bomEl.querySelectorAll(":scope > div[style*='border-top']").forEach(row => {
            const info = row.querySelector("div[style*='min-width:0']");
            if (!info) return;
            const campi = Array.from(info.querySelectorAll(':scope > div'));
            const codice = (campi[0]?.textContent || '').trim().toUpperCase();
            if (!codice) return;
            const pn = (campi[2]?.textContent || '').trim();
            let lotto = '';
            const tracking = campi.find(d => /^(?:Lotto|Seriale)\s*:/i.test(d.textContent.trim()));
            if (tracking) {
                lotto = tracking.textContent.trim().replace(/^(?:Lotto|Seriale)\s*:\s*/i, '').trim();
                if (/^da scansionare$/i.test(lotto)) lotto = '';
            }
            const qtaDiv = Array.from(row.querySelectorAll('div')).find(d => /^Qtà/i.test(d.textContent.trim()));
            const qty = qtaDiv ? qtaDiv.textContent.trim().replace(/^Qtà\s*/i, '').trim() : '';
            figli.push({ figlio: codice, pn, qty, lotto });
        });
        return figli;
    }

    function getDescrizione(li) {
        const divs = li.querySelectorAll('div');
        for (let div of divs) {
            const txt = div.textContent;
            if (txt.includes('Descrizione:')) {
                const match = txt.match(/Descrizione:\s*(.+)/i);
                return match ? match[1].trim() : '';
            }
        }
        return '';
    }
    function getRif(li) {
        const divs = li.querySelectorAll('div');
        for (let div of divs) {
            const txt = div.textContent;
            if (txt.includes('Rif:')) {
                const match = txt.match(/Rif:\s*(\d+)/i);
                return match ? match[1].trim() : '';
            }
        }
        return '';
    }

// ===================== GENERA LOTTO =====================
function generaLotto() {
    // Trova la select della commessa
    const commessaSelect = document.querySelector('#commessaTestata');
    if (!commessaSelect) {
        alert('Commessa non trovata!');
        return;
    }

    // Prendi il valore selezionato
    const commessaValue = commessaSelect.value;

    // CONTROLLA SE È VUOTA
    if (!commessaValue || commessaValue.trim() === '') {
        alert('⚠️ ATTENZIONE: Seleziona prima una Commessa!');
        return;
    }

    // Prendi le ultime 3 cifre
    const ultime3 = commessaValue.slice(-3);

    // Genera timestamp nel formato aaaammgg-hhmmss
    const now = new Date();
    const anno = now.getFullYear();
    const mese = String(now.getMonth() + 1).padStart(2, '0');
    const giorno = String(now.getDate()).padStart(2, '0');
    const ore = String(now.getHours()).padStart(2, '0');
    const minuti = String(now.getMinutes()).padStart(2, '0');
    const secondi = String(now.getSeconds()).padStart(2, '0');

    const timestamp = `${anno}${mese}${giorno}-${ore}${minuti}${secondi}`;

    // Crea il codice lotto finale
    const codiceLotto = `${ultime3}-${timestamp}`;

    // Trova l'input di ricerca e inserisci il valore
    const shootInput = document.querySelector('#shootInput');
    if (shootInput) {
        shootInput.value = codiceLotto;
        shootInput.focus();

        // Trigger evento input per aggiornare l'interfaccia
        const event = new Event('input', { bubbles: true });
        shootInput.dispatchEvent(event);
    } else {
        alert('Campo di ricerca non trovato!');
    }
}
function aggiungiPulsanteGeneraLotto() {
    // FRECCIA SINISTRA ◄ (Home)
    if (!document.getElementById('btn-freccia-home')) {
        const btnHome = document.createElement('button');
        btnHome.id = 'btn-freccia-home';
        btnHome.innerHTML = '🏠';
        btnHome.title = 'Torna alla Home';
        btnHome.style.cssText = `
            position: fixed; top: 10px; left: 10px; z-index: 10000;
            width: 40px; height: 40px; padding: 0;
            background: white; color: #333; border: 2px solid #ddd;
            border-radius: 3px; font-size: 20px; font-weight: bold;
            cursor: pointer; box-shadow: 0 1px 3px rgba(0,0,0,0.2);
            display: flex; align-items: center; justify-content: center;
        `;
        btnHome.onclick = () => {
            window.location.href = 'http://172.18.20.20/';
        };
        btnHome.onmouseenter = () => btnHome.style.background = '#f0f0f0';
        btnHome.onmouseleave = () => btnHome.style.background = 'white';

        document.body.appendChild(btnHome);
    }

    // SALVATAGGIO AUTOMATICO
    let ultimoUrl = '';
    setInterval(() => {
        const urlCorrente = window.location.href;
        if (urlCorrente !== ultimoUrl && urlCorrente !== 'http://172.18.20.20/') {
            ultimoUrl = urlCorrente;
            localStorage.setItem('linkMemorizzato', urlCorrente);
        }
    }, 500);
}

//  FUNZIONE per gestire il pulsante
function gestisciPulsanteLotto() {
    const urlCorrente = window.location.href;

    if (!urlCorrente.includes('/GRN/')) {
        const btnLottoEsistente = document.getElementById('btn-genera-lotto');
        if (btnLottoEsistente) btnLottoEsistente.remove();
        return;
    }

    const menuFunzioni = document.getElementById('menu-funzioni');
    const wizard = document.getElementById('wizard');
    const grnArticoli = document.getElementById('grn-articoli');

    const menuFunzioniVisibile = menuFunzioni && window.getComputedStyle(menuFunzioni).display !== 'none';
    const wizardVisibile = wizard && window.getComputedStyle(wizard).display !== 'none';
    const grnArticoliVisibile = grnArticoli && window.getComputedStyle(grnArticoli).display !== 'none';

    const btnLottoEsistente = document.getElementById('btn-genera-lotto');

    //  Mostra il pulsante se:
    // - grn-articoli è VISIBILE (pagina dove serve il pulsante)
    // - OPPURE se menu-funzioni e wizard sono entrambi nascosti
    if ((grnArticoliVisibile || (!menuFunzioniVisibile && !wizardVisibile)) && !btnLottoEsistente) {
        const btnLotto = document.createElement('button');
        btnLotto.id = 'btn-genera-lotto';
        btnLotto.innerHTML = '📦 Genera Lotto';
        btnLotto.title = 'Genera codice lotto automatico';
          btnLotto.style.cssText = `
            position: fixed !important;
            top: 10px !important;
            left: 60px !important;
            z-index: 10000 !important;
            width: 140px !important;
            height: 40px !important;
            padding: 0 !important;
            background: #4caf50 !important;
            color: #333 !important;
            border: 2px solid #4caf50 !important;
            border-radius: 3px !important;
            font-size: 15px !important;
            font-weight: bold !important;
            cursor: pointer !important;
            box-shadow: 0 1px 3px rgba(0,0,0,0.2) !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
        `;
        btnLotto.onclick = generaLotto;
        btnLotto.onmouseenter = () => btnLotto.style.background = '#f0f0f0';
        btnLotto.onmouseleave = () => btnLotto.style.background = '#4caf50';

        document.body.appendChild(btnLotto);
    }
    // ❌ Nascondi il pulsante se menu o wizard sono visibili E grn-articoli è nascosto
    else if ((menuFunzioniVisibile || wizardVisibile) && !grnArticoliVisibile && btnLottoEsistente) {
        btnLottoEsistente.remove();
    }
}

//  AVVIO
aggiungiPulsanteGeneraLotto();
gestisciPulsanteLotto();

//  INTERVALLO molto frequente
setInterval(gestisciPulsanteLotto, 100);

//  MUTATION OBSERVER aggressivo
new MutationObserver(() => {
    gestisciPulsanteLotto();
}).observe(document.body, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['style', 'class', 'display']
});

//  Intercetta TUTTI i click sulla pagina
document.addEventListener('click', () => {
    setTimeout(gestisciPulsanteLotto, 50);
    setTimeout(gestisciPulsanteLotto, 200);
    setTimeout(gestisciPulsanteLotto, 500);
});

//  Timeout multipli all'avvio
setTimeout(gestisciPulsanteLotto, 500);
setTimeout(gestisciPulsanteLotto, 1000);
setTimeout(gestisciPulsanteLotto, 2000);
setTimeout(gestisciPulsanteLotto, 3000);
    function getPosizione(li) {
        const divs = li.querySelectorAll('div');
        for (let div of divs) {
            const txt = div.textContent;
            if (txt.includes('Posizione:')) {
                const match = txt.match(/Posizione:\s*(\d+)/i);
                return match ? match[1].trim() : '';
            }
        }
        return '';
    }
    // ===================== CATALOGO BP =====================
function caricaCatalogoBP() {
    Papa.parse(CATALOGO_BP_URL, {
        download: true,
        header: false,
        skipEmptyLines: true,
        complete: function(results) {
            results.data.forEach((row, i) => {
                if (i === 0) return; // salta intestazione
                const codiceArticolo = (row[0] || "").trim().toUpperCase();
                const nCatalogoBP = (row[2] || "").trim(); // colonna C
                if (codiceArticolo && nCatalogoBP) {
                    catalogoBP[codiceArticolo] = nCatalogoBP;
                }
            });
            console.log(`✅ Catalogo BP caricato: ${Object.keys(catalogoBP).length} voci`);
            aggiornaRigheCatalogoBP();
        },
        error: function() {
            console.warn("⚠️ Errore caricamento Catalogo BP");
        }
    });
}

function aggiornaRigheCatalogoBP() {
    if (Object.keys(catalogoBP).length === 0) return; // aspetta che il catalogo sia caricato
    document.querySelectorAll('li.item-content.item-input.item-input-outline').forEach(li => {
        const headerDiv = li.querySelector("div[style*='display: flex'] div:nth-of-type(2)");
        if (!headerDiv) return;
        if (headerDiv.dataset.bpInjected) return;

        const testo = headerDiv.textContent.trim();
        const parti = testo.split('|');
        if (parti.length < 2) return;

        const codice = parti[0].trim().toUpperCase();
        const resto = parti.slice(1).join('|').trim();
        const bp = catalogoBP[codice] || '—';

        headerDiv.textContent = `${codice} | ${bp} | ${resto}`;
        headerDiv.dataset.bpInjected = 'true';
    });
}

    // ===================== PULSANTI RIGA – SOLO SU PADRI =====================
    function aggiungiPulsantiBOM() {
        document.querySelectorAll('li.item-content.item-input.item-input-outline').forEach(li => {
            if (li.querySelector('.print-singola-ats')) return;
            const articolo = getArticolo(li);
            if (!articolo) return;
            if (!isPadreBOM(li)) return; // solo padri

            const stampaBtn = li.querySelector('button[title="Opzioni di stampa etichetta"]');
            if (!stampaBtn) return;
            const container = stampaBtn.parentNode;
            container.style.display = 'inline-flex';
            container.style.alignItems = 'center';
            container.style.gap = '8px';

            // Pulsante stampa etichetta singola ATS
            const printBtn = document.createElement('button');
            printBtn.className = 'print-singola-ats';
            printBtn.title = 'Stampa Etichetta Collo (solo questo padre)';
            printBtn.style.cssText = `
                padding:0; border:none; background:transparent; cursor:pointer;
                width:40px; height:40px; display:inline-flex; align-items:center; justify-content:center;
            `;
            const img = document.createElement('img');
            img.src = LOGO_URL2;
            img.alt = 'ATS';
            img.style.cssText = 'width:36px; height:36px; object-fit:contain; border-radius:4px;';
            printBtn.appendChild(img);
            printBtn.onclick = () => stampaEtichettaSingola(articolo, li);

            container.insertBefore(printBtn, stampaBtn.nextSibling);
        });
    }
    // ===================== GENERAZIONE ETICHETTA =====================
    function generaEtichettaHTML(padre, materialCode, seriale, figli, commessa, rif) {
        const qrIdMaterial = 'qr-material-' + Math.random().toString(36).substr(2, 9);
        const qrIdSeriale = 'qr-seriale-' + Math.random().toString(36).substr(2, 9);

        return `
        <div class="etichetta">
            <div class="header">
                <img src="${LOGO_URL}" class="logo" alt="ATS">
                <h2>CONTENUTO COLLO</h2>
            </div>
            <div class="info">
                <!-- Padre + QR Material Code sulla stessa riga (staccato dal QR Seriale) -->
                <div class="line material-row">
                    <span><strong>Padre:</strong> <span class="codice">${padre}</span></span>
                    <canvas id="${qrIdMaterial}" class="qr-mini" data-text="${materialCode}"></canvas>
                </div>

                <p class="line compact"><strong>Material Code:</strong> ${materialCode}</p>

                <!-- Seriale + QR 50x50 sotto -->
                <div class="line material-row">
                    <span><strong>Seriale:</strong> <span class="seriale">${seriale}</span></span>
                    <canvas id="${qrIdSeriale}" class="qr-mini" data-text="${seriale}"></canvas>
                </div>
            </div>
            <hr>
            <h3>Componenti:</h3>
            <table>
                <thead><tr><th>Codice</th><th>SapCode</th><th>Qty</th><th>Lotto/SN</th></tr></thead>
                <tbody>
                   ${figli.map((f, i) => {
                       // QR alternato nella colonna Codice: righe pari prima del codice, dispari dopo il codice (a destra della cella)
                       const qr = `<canvas class="qr-mini" data-text="${f.figlio}"></canvas>`;
                       const cod = `<strong>${f.figlio}</strong>`;
                       const sx = i % 2 === 0;
                       return `<tr>`
                           + `<td class="cod-cell"><div class="cod-wrap">${sx ? qr : '<span></span>'}${cod}${sx ? '<span></span>' : qr}</div></td>`
                           + `<td>${f.pn || '—'}</td><td>${f.qty}</td><td>${f.lotto || '—'}</td>`
                           + `</tr>`;
                   }).join('')}
                </tbody>
            </table>
            <div class="footer">Commessa: ${commessa} | Rif: ${rif}</div>
        </div>`;
    }
    // ===================== FINESTRA STAMPA =====================
    function apriFinestraStampa(contenutoHTML, titolo) {
        const printWindow = window.open('', '_blank');
        printWindow.document.write(`
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="utf-8">
            <title>${titolo}</title>
           <style>
    body {
        margin:0;
        padding:12px;
        background:#f8f8f8;
        font-family:Arial,sans-serif;
    }

    .etichetta {
        width:9.5cm;
        min-height:10cm;          /*  NON height */
        margin:0 auto 10px;
        padding:6px;
        box-sizing:border-box;
        background:white;
        border:2px solid #333;

        display:flex;
        flex-direction:column;

        page-break-inside: avoid;
        break-after: page;        /*  moderno */
    }

    .header {
        display:flex;
        align-items:center;
        margin-bottom:1px;
    }

    .logo {
        width:55px;
        height:55px;
        object-fit:contain;
        margin-right:8px;
    }

    h2 {
        margin:0;
        font-size:1.15em;
        color:#003087;
        flex-grow:1;
        text-align:center;
    }

    .info {
        font-size:0.78em;
        line-height:1;
        margin-bottom:0;
    }

    .line { margin:0; }
    .line.compact { margin:0 0 1px; }

    /* Righe Material Code / Seriale: QR stessa misura dei componenti, spazi minimi */
    .material-row {
        display:flex;
        align-items:center;
        justify-content:space-between;
        margin:1px 0;
        gap:6px;
    }

    /* QR piccolo accanto al codice componente */
    .cod-cell { white-space:nowrap; }
    /* 3 slot fissi: [QR sx] [codice centrato] [QR dx] → il codice resta sempre nella stessa posizione */
    .cod-wrap {
        display:grid;
        grid-template-columns:19px 1fr 19px;
        align-items:center;
        gap:3px;
    }
    .cod-wrap strong { text-align:center; }
    .qr-mini {
        width:19px;
        height:19px;
        flex-shrink:0;
        image-rendering:pixelated;
    }

    .codice {
        font-size:1.05em;
        font-weight:bold;
        color:#d32f2f;
    }

    .seriale {
        font-size:1.15em;
        font-weight:bold;
        color:#1976d2;
    }

    hr {
        margin:2px 0;
        border-top:1px solid #ccc;
    }

    h3 {
        margin:1px 0 2px;
        font-size:0.82em;
    }

    table {
        width:100%;
        border-collapse:collapse;
        font-size:0.66em;
        flex-grow:1;
    }

    th, td {
        border:1px solid #999;
        padding:1px 2px;
        text-align:left;
    }
    tbody td { padding:3px 2px; } /* leggero respiro tra le righe componenti */

    th {
        background:#f0f0f0;
        font-weight:bold;
    }

    .footer {
        text-align:center;
        font-size:0.58em;
        color:#555;
        margin-top:4px;
    }

    /* Niente margine superiore di pagina: logo e titolo salgono fino al bordo del foglio */
    @page { margin-top:0; }

    @media print {
        body {
            padding:0;
            background:white;
        }

        .etichetta {
            border:none;
            margin:0;
            padding-top:0;
            break-after: page;
        }
    }
</style>
        </head>
        <body onload="generaQR(); setTimeout(() => window.print(), 500);">
            ${contenutoHTML}
            <script src="https://cdn.jsdelivr.net/npm/qrcode@1.5.1/build/qrcode.min.js"></script>
            <script>
                function generaQR() {
                    // Tutti i QR (intestazione + componenti): generati ad alta risoluzione e ridotti via CSS (19px) per restare nitidi in stampa
                    document.querySelectorAll('.qr-mini').forEach(canvas => {
                        const text = canvas.getAttribute('data-text');
                        if (text && text !== '—') {
                            QRCode.toCanvas(canvas, text.trim(), {
                                errorCorrectionLevel: 'M',
                                width: 110,
                                margin: 0
                            });
                            canvas.style.width = '19px';
                            canvas.style.height = '19px';
                        }
                    });
                }
                window.onafterprint = () => window.close();
                window.matchMedia('print').addListener(m => { if (!m.matches) window.close(); });
            </script>
        </body>
        </html>`);
        printWindow.document.close();
        printWindow.focus();
    }

    // ===================== STAMPA =====================
    // Genera le etichette di un padre; restituisce { html, nonEsplosi }
    function etichettePadre(padre, li, commessa, rif) {
        const materialCode = getMaterialCodePadre(padre);
        let html = '';
        const nonEsplosi = [];
        getRigheSeriali(li).forEach(({ seriale, bom }) => {
            const figli = getFigliDaPagina(bom);
            if (!bom || figli.length === 0) { nonEsplosi.push(`${padre} – ${seriale}`); return; }
            html += generaEtichettaHTML(padre, materialCode, seriale, figli, commessa, rif);
        });
        return { html, nonEsplosi };
    }

    function avvisoNonEsplosi(nonEsplosi) {
        return `⚠️ Distinta non esplosa per:\n${nonEsplosi.join('\n')}\n\nPremi il pulsante Distinta sulla riga e riprova.`;
    }

    function stampaEtichettaSingola(padre, li) {
        if (getSeriali(li).length === 0) {
            alert('Nessun seriale scansionato per questo padre');
            return;
        }
        const commessa = document.querySelector('#commessaTestata')?.value || '';
        const rif = document.querySelector('#Riferimento')?.value?.trim() || '';
        const { html, nonEsplosi } = etichettePadre(padre, li, commessa, rif);
        if (nonEsplosi.length) alert(avvisoNonEsplosi(nonEsplosi));
        if (!html) return;
        apriFinestraStampa(html, `Etichetta - ${padre}`);
    }

    function stampaTutteEtichette() {
        let html = '';
        const nonEsplosi = [];
        const commessa = document.querySelector('#commessaTestata')?.value || '';
        const rif = document.querySelector('#Riferimento')?.value?.trim() || '';
        document.querySelectorAll('li.item-content.item-input.item-input-outline').forEach(li => {
            if (!isPadreBOM(li)) return;
            const padre = getArticolo(li);
            if (!padre) return;
            const r = etichettePadre(padre, li, commessa, rif);
            html += r.html;
            nonEsplosi.push(...r.nonEsplosi);
        });
        if (nonEsplosi.length) alert(avvisoNonEsplosi(nonEsplosi));
        if (!html) {
            if (!nonEsplosi.length) alert('Nessun collo con seriale trovato');
            return;
        }
        apriFinestraStampa(html, 'Tutte le Etichette Collo');
    }
    // ===================== CSV CON NUMERO RIGA =====================
    const forceText = v => `="${String(v ?? '').replace(/"/g, '""')}"`;
    function toCSV(rows) {
        return 'sep=;\n' + rows.map(r => r.map(forceText).join(';')).join('\n');
    }

    function estraiReportBOM() {
        // Colonna "Lotto/SN Figlio" aggiunta in coda per non spostare le esistenti
        const out = [['Riga', 'Padre', 'Material Code Padre', 'Descrizione', 'Rif', 'Posizione', 'Seriale', 'Codice', 'PN', 'Quantità', 'Lotto/SN Figlio']];
        const nonEsplosi = [];

        document.querySelectorAll('li.item-content.item-input.item-input-outline').forEach(li => {
            // Estrai numero riga #001 ecc.
            const rigaSpan = li.querySelector('span[style*="background-color: bisque"] b');
            const numeroRiga = rigaSpan ? rigaSpan.textContent.trim() : '';

            const articolo = getArticolo(li);
            const descrizione = getDescrizione(li);
            const rif = getRif(li);
            const posizione = getPosizione(li);
            const righe = getRigheSeriali(li);
            if (!articolo || righe.length === 0) return;

            if (isPadreBOM(li)) {
                const materialCode = getMaterialCodePadre(articolo);
                righe.forEach(({ seriale, bom }) => {
                    out.push([numeroRiga, articolo, materialCode, descrizione, rif, posizione, seriale, '', '', 1, '']);
                    const figli = getFigliDaPagina(bom);
                    if (figli.length === 0) nonEsplosi.push(`${articolo} – ${seriale}`);
                    figli.forEach(f => {
                        out.push([numeroRiga, articolo, materialCode, descrizione, rif, posizione, '', f.figlio, f.pn || '', f.qty, f.lotto || '']);
                    });
                });
            } else {
                righe.forEach(({ seriale }) => {
                    out.push([numeroRiga, articolo, '', descrizione, rif, posizione, seriale, '', '', 1, '']);
                });
            }
        });
        if (nonEsplosi.length && !confirm(avvisoNonEsplosi(nonEsplosi) + '\n\nEsportare comunque (senza figli per queste righe)?')) {
            return [out[0]];
        }
        return out;
    }
    function downloadCSVBOM() {
        const rows = estraiReportBOM();
        if (rows.length <= 1) {
            alert('Nessun dato BOM trovato');
            return;
        }
        const commessa = document.querySelector('#commessaTestata')?.value || 'SenzaCommessa';
        const rif = document.querySelector('#Riferimento')?.value?.trim() || 'SenzaRif';
        const csv = toCSV(rows);
        GM_download({
            url: 'data:text/csv;charset=utf-8,' + encodeURIComponent(csv),
            name: `${commessa}_BOM_${rif}.csv`,
            saveAs: true
        });
    }

 // ===================== UI EXPORT =====================
    function addExportUI() {
        //  NON mostrare i pulsanti se siamo su /Pick/
        if (window.location.href.includes('/Pick/')) return;
        //  NON mostrare i pulsanti BOM sul Trasferimento
        if (window.location.pathname.includes('/Transfer/')) return;
        //  NON mostrare i pulsanti BOM sul Verbale di scarico
        if (window.location.pathname.includes('/GRN/VDS/')) return;

        let wrapper = document.getElementById('export-print-wrapper');
        if (!wrapper) {
            const modal = document.querySelector('.sheet-modal-inner .sheet-modal-swipe-step');
            if (!modal) return;
            wrapper = document.createElement('div');
            wrapper.id = 'export-print-wrapper';
            wrapper.style.cssText = `
                display: flex; flex-flow: wrap; gap: 10px; padding: 10px; margin-top: 20px;
                border-top: 1px solid #ddd; justify-content: space-between; width: 100%; box-sizing: border-box;
            `;
            modal.appendChild(wrapper);
        }
        if (document.getElementById('btn-custom-csv-bom')) return;

        const btnCSV = document.createElement('button');
        btnCSV.id = 'btn-custom-csv-bom';
        btnCSV.innerHTML = '📄 CSV CON INTEGRAZIONE BOM';
        btnCSV.title = 'Estrai Report CSV BOM';
        btnCSV.style.cssText = `
            flex: 1 1 0%; min-width: 120px; text-align: center; padding: 8px 5px; margin: 2px;
            font-size: 12px; border: none; border-radius: 4px; cursor: pointer; color: white;
            font-weight: bold; background-color: blue;
        `;
        btnCSV.onclick = downloadCSVBOM;

        const btnAll = document.createElement('button');
        btnAll.id = 'btn-custom-stampa-tutte';
        btnAll.innerHTML = '📋 Stampa Tutte PL BOM';
        btnAll.title = 'Stampa Tutte le PackingList 10x10';
        btnAll.style.cssText = `
            flex: 1 1 0%; min-width: 120px; text-align: center; padding: 8px 5px; margin: 2px;
            font-size: 12px; border: none; border-radius: 4px; cursor: pointer; color: white;
            font-weight: bold; background-color: orange;
        `;
        btnAll.onclick = stampaTutteEtichette;

        wrapper.appendChild(btnCSV);
        wrapper.appendChild(btnAll);
    }

    // ===================== AVVIO =====================
    aggiungiPulsantiBOM();
    addExportUI();
    aggiungiPulsanteGeneraLotto();
    caricaCatalogoBP();
new MutationObserver(() => {
    aggiungiPulsantiBOM();
    addExportUI();
    aggiornaRigheCatalogoBP();
    // Aggiungi i pulsanti solo se non esistono già
    if (!document.getElementById('btn-freccia-home')) {
        aggiungiPulsanteGeneraLotto();
    }
    function aggiungiRicercaVDS() {
    const dialog = document.getElementById('dialogRiceraVDS');
    if (!dialog || dialog.dataset.searchInjected) return;
    const listaDiv = dialog.querySelector('.list.media-list');
    if (!listaDiv) return;

    const searchWrapper = document.createElement('div');
    searchWrapper.style.cssText = `
        padding: 8px 10px;
        position: sticky;
        top: 0;
        background: white;
        z-index: 10;
        border-bottom: 1px solid #ddd;
    `;

    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.placeholder = '🔍 Cerca per AWB , reference, plant...';
    searchInput.style.cssText = `
        width: 100%;
        padding: 8px 12px;
        font-size: 14px;
        border: 2px solid #1565c0;
        border-radius: 6px;
        box-sizing: border-box;
        outline: none;
    `;

    searchInput.addEventListener('input', () => {
        const query = searchInput.value.trim().toLowerCase();
        const items = dialog.querySelectorAll('#listaVDS > li');
        items.forEach(li => {
            const testo = li.textContent.toLowerCase();
            li.style.display = (!query || testo.includes(query)) ? '' : 'none';
        });
    });

    searchInput.addEventListener('keydown', e => {
        if (e.key === 'Escape') {
            searchInput.value = '';
            searchInput.dispatchEvent(new Event('input'));
        }
    });

    searchWrapper.appendChild(searchInput);
    listaDiv.parentNode.insertBefore(searchWrapper, listaDiv);
    setTimeout(() => searchInput.focus(), 100);
    dialog.dataset.searchInjected = 'true';
}
    aggiungiRicercaVDS();
}).observe(document.body, { childList: true, subtree: true });
    // ===================== DISTINTA: CHIUSURA A FINE SCANSIONE + RIGA SCAN SEMPRE A VIDEO =====================
    // Le righe chiuse sono solo nascoste: etichette e CSV BOM continuano a leggerle.
    const distinteRiaperte = new Set(); // distinte complete riaperte a mano dall'operatore
    const stileDistinta = document.createElement('style');
    stileDistinta.textContent = `
        .bom-riga-chiusa { display:none !important; }
        .bom-mostra { display:inline-block; margin-left:8px; padding:2px 10px; border-radius:10px; background:#28a745; color:#fff; font-size:12px; font-weight:bold; cursor:pointer; }
    `;
    document.head.appendChild(stileDistinta);

    const testoBadge = (el, re) => Array.from(el.querySelectorAll('.badge')).find(b => re.test(b.textContent.trim()));
    const righeDistinta = sez => Array.from(sez.querySelectorAll(":scope > div[style*='border-top']"))
        .filter(r => r.querySelector("div[style*='min-width:0'], div[style*='min-width: 0']"));

    function distintaCompleta(sez, righe) {
        const b = testoBadge(sez, /^\d+\s*\/\s*\d+$/);
        if (b) {
            const [fatti, totale] = b.textContent.split('/').map(Number);
            return totale > 0 && fatti >= totale;
        }
        return righe.length > 0 && righe.every(r => testoBadge(r, /^OK$/i));
    }

    function chiudiDistinteComplete() {
        document.querySelectorAll(BOM_SEL).forEach(sez => {
            const righe = righeDistinta(sez);
            const completa = righe.length > 0 && distintaCompleta(sez, righe);
            if (!completa) distinteRiaperte.delete(sez.id); // riga eliminata: si riapre e riparte da capo
            const chiusa = completa && !distinteRiaperte.has(sez.id);
            righe.forEach(r => { if (r.classList.contains('bom-riga-chiusa') !== chiusa) r.classList.toggle('bom-riga-chiusa', chiusa); });

            let btn = sez.querySelector('.bom-mostra');
            if (!completa) { if (btn) btn.remove(); return; }
            if (!btn) {
                const dopo = testoBadge(sez, /^\d+\s*\/\s*\d+$/) || sez.querySelector('strong');
                if (!dopo) return;
                btn = document.createElement('span');
                btn.className = 'bom-mostra';
                btn.addEventListener('click', e => {
                    e.preventDefault();
                    e.stopPropagation();
                    if (!distinteRiaperte.delete(sez.id)) distinteRiaperte.add(sez.id);
                    chiudiDistinteComplete();
                });
                dopo.after(btn);
            }
            const testo = chiusa ? '▸ Mostra lista' : '▾ Chiudi lista';
            if (btn.textContent !== testo) btn.textContent = testo;
        });
    }

    // --- Riga in scansione ---
    const codiceRiga = r => (r.querySelector("div[style*='min-width:0'] > div, div[style*='min-width: 0'] > div")?.textContent || '').trim();
    function rigaScan() {
        for (const sez of document.querySelectorAll(BOM_SEL)) {
            const righe = righeDistinta(sez), i = righe.findIndex(r => testoBadge(r, /^SCAN$/i));
            if (i >= 0) return { chiave: `${sez.id}|${i}|${codiceRiga(righe[i])}`, sezId: sez.id, i, el: righe[i] };
        }
        return null;
    }

    let ultimaChiave = '', rigaAllInvio = null, seguiFinoA = 0, timerSegui = null;

    function rigaDaMostrare() {
        const s = rigaScan();
        if (s) return s.el;
        if (!rigaAllInvio) return null;
        // Lotto appena letto: la riga non è più SCAN, ma resto lì (o sul titolo, se la distinta si è chiusa)
        const sez = document.getElementById(rigaAllInvio.sezId);
        const righe = sez ? righeDistinta(sez) : [];
        const r = rigaAllInvio.primaDaFare
            ? righe.find(x => !testoBadge(x, /^OK$/i)) || righe[0]
            : righe[rigaAllInvio.i];
        if (!r) return null;
        return r.classList.contains('bom-riga-chiusa') ? sez : r;
    }

    // Visibile = dentro lo schermo e non coperta dalle barre fisse in alto
    function siVede(el) {
        const r = el.getBoundingClientRect(), x = r.left + r.width / 2;
        return [r.top + 4, r.bottom - 4].every(y => {
            const sopra = y > 0 && y < window.innerHeight && document.elementFromPoint(x, y);
            return sopra && el.contains(sopra);
        });
    }

    // La WebApp ridisegna e sposta la pagina dopo la lettura: per un attimo riporto la riga al centro
    function segui(ms) {
        seguiFinoA = Date.now() + ms;
        if (timerSegui) return;
        timerSegui = setInterval(() => {
            if (Date.now() > seguiFinoA) { clearInterval(timerSegui); timerSegui = null; return; }
            const el = rigaDaMostrare();
            if (el && el.offsetParent && !siVede(el)) el.scrollIntoView({ block: 'center', behavior: 'instant' });
        }, 80);
    }
    // Se l'operatore scorre o tocca lo schermo, comanda lui
    ['wheel', 'touchmove', 'pointerdown'].forEach(t =>
        window.addEventListener(t, () => { seguiFinoA = 0; }, { capture: true, passive: true }));

    window.addEventListener('keydown', e => {
        if (e.key !== 'Enter' || !e.target || e.target.tagName !== 'INPUT') return;
        rigaAllInvio = rigaScan();
        if (rigaAllInvio) segui(3000);
    }, true);

    // Clic su "Scansiona": nessuna riga è ancora SCAN, resto sulla prima da scansionare
    window.addEventListener('click', e => {
        const btn = e.target.closest?.("button[onclick*='startBomScan']");
        const sez = btn && btn.closest(BOM_SEL);
        if (!sez) return;
        rigaAllInvio = { sezId: sez.id, primaDaFare: true };
        segui(3000);
    }, true);

    function aggiornaDistinta() {
        chiudiDistinteComplete();
        const s = rigaScan(), chiave = s ? s.chiave : '';
        if (chiave && chiave !== ultimaChiave) segui(3000);
        ultimaChiave = chiave;
    }
    aggiornaDistinta();
    new MutationObserver(aggiornaDistinta).observe(document.body, { childList: true, subtree: true, characterData: true });
})();
}
});

/* ================================================================================
   CODICE COMUNE: Pulizia Seriali 3.0 (Entrata Merci e Pick)
================================================================================ */
function puliziaSeriali(profilo) {
    'use strict';

    console.log("✅ Script Pulizia Seriali avviato");

    // ============================
    // CONFIGURAZIONE
    // ============================
    const CSV_URL = "https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/Anagrafica%20completa%20solo%20Partnumber%20e%20Produttore.csv";
    let anagrafica = {}; // { PN: { produttore } }
    let puliziaSerialiAttiva = localStorage.getItem('puliziaSerialiAttiva') === 'true' || false;
    let serialeOriginale = "";

    // ============================
    // HELPER FUNCTIONS (VBA-like)
    // ============================
    function vbInStr(haystack, needle, start) {
        start = start || 1;
        const idx = haystack.indexOf(needle, Math.max(0, start - 1));
        return idx === -1 ? 0 : idx + 1;
    }

    function vbMid(str, start1, len) {
        if (!str) return "";
        if (start1 < 1) start1 = 1;
        const jsStart = start1 - 1;
        if (len == null) return str.substr(jsStart);
        return str.substr(jsStart, len);
    }

    function vbLeft(str, n) {
        return str ? str.substr(0, n) : "";
    }

    function vbRight(str, n) {
        if (!str) return "";
        n = Math.min(n, str.length);
        return str.substr(str.length - n, n);
    }

    function vbLen(str) {
        return (str || "").length;
    }

    function normalizeSN(s) {
        if (!s) return "";
        return String(s)
            .replace(/^\([^)]*\)/, '')
            .replace(/[\u200B\u00A0\s\r\n]/g, '')
            .toUpperCase()
            .trim();
    }

    // ============================
    // CARICAMENTO ANAGRAFICA CSV
    // ============================
    function loadCSVData() {
        Papa.parse(CSV_URL, {
            download: true,
            header: false,
            skipEmptyLines: true,
            complete: function(results) {
                results.data.forEach((row) => {
                    let pn = (row[0] || "").replace(/["\u200B\r\n]/g,'').trim().toUpperCase();
                    let produttore = (row[1] || "").replace(/["\u200B\r\n]/g,'').trim();
                    if(pn) anagrafica[pn] = { produttore };
                });
                console.log(`✅ Anagrafica caricata: ${Object.keys(anagrafica).length} PN`);
            },
            error: function(err) {
                console.error("❌ Errore caricamento CSV:", err);
            }
        });
    }

    // ============================
    // LOOKUP PN NELL'ANAGRAFICA
    // ============================
    function DLookupPN(pn) {
        if (!pn) return null;
        const cleanedPN = pn.replace(/["\u200B\r\n]/g,'').trim().toUpperCase();
        if (!anagrafica[cleanedPN]) {
            return null;
        } else {
            return anagrafica[cleanedPN];
        }
    }

    // ============================
    // PARSING SERIALE (LOGICA VBA)
    // ============================
    function parseSeriale(var1) {
        if (!var1) return { PNESTRATTO: "", SERESTRATTO: "" };
        var1 = String(var1).trim();
        let PNESTRATTO = "", SERESTRATTO = "", APPOGGIO = "";

        if (vbLen(var1) <= 1) {
            return { PNESTRATTO, SERESTRATTO };
        }

        // Caso (XS) pattern
        let APPOGGIOstart = vbMid(var1, 1, 4);
        if (/^\([\da-zA-Z]S\)/.test(APPOGGIOstart)) {
            const posSpace = vbInStr(var1, " ");
            if (posSpace > 0) {
                PNESTRATTO = vbMid(var1, 5, posSpace - 4);
                SERESTRATTO = vbMid(var1, 5);
            } else {
                PNESTRATTO = vbMid(var1, 5);
                SERESTRATTO = "";
            }
            return { PNESTRATTO, SERESTRATTO };
        }

        // Caso SS/S
        APPOGGIO = vbMid(var1, 1, 2);
        if (APPOGGIO === "SS" || vbLeft(var1, 1) === "S") {
            SERESTRATTO = vbMid(var1, 2, 20);
            PNESTRATTO = "Verificare Fisicamente";
            return { PNESTRATTO, SERESTRATTO };
        }

        // Caso ; separatore
        const posSemi = vbInStr(var1, ";");
        if (posSemi > 1) {
            SERESTRATTO = vbMid(var1, 1, posSemi - 1);
            PNESTRATTO = vbMid(var1, posSemi + 1, 20);
            return { PNESTRATTO, SERESTRATTO };
        }

        // Caso 21 (20 char)
        if (vbLen(var1) === 20 && vbLeft(var1, 2) === "21") {
            PNESTRATTO = vbMid(var1, 3, 8);
            SERESTRATTO = var1;
            return { PNESTRATTO, SERESTRATTO };
        }

        // Caso 02/03 (16 char)
        if (vbLen(var1) === 16 && (vbLeft(var1, 2) === "02" || vbLeft(var1, 2) === "03")) {
            PNESTRATTO = "03" + vbMid(var1, 1, 6);
            SERESTRATTO = var1;
            return { PNESTRATTO, SERESTRATTO };
        }

        // STRINGHE LUNGHE (>39 caratteri)
        if (vbLen(var1) > 39) {
            // Tentativo 0
            APPOGGIO = vbMid(var1, 7, 8).replace(/["\u200B\r\n]/g,'').trim();
            let pos = vbInStr(var1, " ");
            SERESTRATTO = pos > 14 ? vbMid(var1, pos - 14, 14) : "";
            if (DLookupPN(APPOGGIO)) {
                PNESTRATTO = APPOGGIO;
                return { PNESTRATTO, SERESTRATTO };
            }

            const pos1P = vbInStr(var1, "1P");
            if (pos1P > 0) {
                // Tentativo 1
                APPOGGIO = vbMid(var1, pos1P + 2, 8).replace(/["\u200B\r\n]/g,'').trim();
                pos = pos1P;
                SERESTRATTO = pos > 14 ? vbMid(var1, pos - 14, 14) : "";
                if (DLookupPN(APPOGGIO)) {
                    PNESTRATTO = APPOGGIO;
                    return { PNESTRATTO, SERESTRATTO };
                }

                // Tentativo 2 (Huawei)
                APPOGGIO = vbMid(var1, pos1P + 2, 12).replace(/["\u200B\r\n]/g,'').trim();
                const rec = DLookupPN(APPOGGIO);
                if (rec && String(rec.produttore).toUpperCase() === "HUAWEI") {
                    SERESTRATTO = vbLen(var1) >= 12 ? vbRight(var1, 12) : "";
                    PNESTRATTO = APPOGGIO;
                    return { PNESTRATTO, SERESTRATTO };
                }

                // Tentativo 3
                if (vbLen(var1) > 41) {
                    const second1P = vbInStr(var1, "1P", pos1P + 2);
                    if (second1P > 0) {
                        APPOGGIO = vbMid(var1, second1P + 2, 12).replace(/["\u200B\r\n]/g,'').trim();
                        let codiceTarget = APPOGGIO;
                        pos = vbInStr(var1, codiceTarget);
                        SERESTRATTO = pos > 18 ? vbMid(var1, pos - 2 - 18, 18) : "";
                        if (DLookupPN(APPOGGIO)) {
                            PNESTRATTO = APPOGGIO;
                            return { PNESTRATTO, SERESTRATTO };
                        }
                    }
                }

                // Tentativo 4
                APPOGGIO = vbMid(var1, pos1P + 2, 10).replace(/["\u200B\r\n]/g,'').trim();
                pos = vbInStr(var1, APPOGGIO);
                SERESTRATTO = pos > 19 ? vbMid(var1, pos - 2 - 18, 19) : "";
                if (DLookupPN(APPOGGIO)) {
                    PNESTRATTO = APPOGGIO;
                    return { PNESTRATTO, SERESTRATTO };
                }

                // Tentativo 5
                const posS = vbInStr(var1, "S");
                if (posS > 0 && posS > pos1P + 2) {
                    APPOGGIO = vbMid(var1, pos1P + 2, posS - (pos1P + 2));
                    SERESTRATTO = vbLen(var1) >= posS + 10 ? vbMid(var1, posS + 1, 11) : "";
                } else {
                    APPOGGIO = "";
                }
                if (DLookupPN(APPOGGIO)) {
                    PNESTRATTO = APPOGGIO;
                    return { PNESTRATTO, SERESTRATTO };
                }

                PNESTRATTO = "Verificare Fisicamente";
                SERESTRATTO = var1;
                return { PNESTRATTO, SERESTRATTO };
            } else {
                PNESTRATTO = "Verificare Fisicamente";
                SERESTRATTO = var1;
                return { PNESTRATTO, SERESTRATTO };
            }
        }

        PNESTRATTO = "Verificare Fisicamente";
        SERESTRATTO = var1;
        return { PNESTRATTO, SERESTRATTO };
    }

    // ============================
    // POPUP NOTIFICHE TEMPORANEE (Solo per toggle on/off)
    // ============================
    function showPopup(msgText, color = '#ffcc00') {
        let existing = document.querySelector('#cleanSerialPopup');
        if (existing) {
            existing.textContent = msgText;
            existing.style.background = color;
            existing.style.opacity = 1;
            setTimeout(() => existing.style.opacity = 0, 2500);
            return;
        }

        const msg = document.createElement('div');
        msg.id = 'cleanSerialPopup';
        msg.textContent = msgText;
        msg.style.position = 'fixed';
        msg.style.top = '20px';
        msg.style.right = '20px';
        msg.style.background = color;
        msg.style.color = '#fff';
        msg.style.padding = '8px 12px';
        msg.style.borderRadius = '5px';
        msg.style.boxShadow = '0 0 10px rgba(0,0,0,0.3)';
        msg.style.zIndex = '99999';
        msg.style.opacity = '0';
        msg.style.transition = 'opacity 0.5s';
        msg.style.fontWeight = 'bold';
        msg.style.fontSize = '13px';
        msg.style.pointerEvents = 'none';
        document.body.appendChild(msg);

        requestAnimationFrame(() => msg.style.opacity = 1);
        setTimeout(() => msg.style.opacity = 0, 2500);
    }

    // ============================
    // PULSANTE COMPATTO PER MOSTRARE POPUP
    // ============================
    function showCompactButton(seriale, pulito = "") {
        if (!seriale) {
            const existing = document.querySelector('#compactSerialButton');
            if (existing) existing.remove();
            return;
        }

        let button = document.querySelector('#compactSerialButton');

        if (!button) {
            button = document.createElement('button');
            button.id = 'compactSerialButton';
            button.innerHTML = '🧹';
            button.title = 'Mostra dettagli pulizia seriale';
            button.style.position = 'fixed';
            button.style.top = '10px';
            button.style.left = profilo.sinistraPulsante;
            button.style.zIndex = '10001';
            button.style.width = '40px';
            button.style.height = '40px';
            button.style.background = '#007bff';
            button.style.color = 'white';
            button.style.border = '2px solid #0056b3';
            button.style.borderRadius = '50%';
            button.style.fontSize = '18px';
            button.style.cursor = 'pointer';
            button.style.boxShadow = '0 2px 8px rgba(0,0,0,0.3)';
            button.style.transition = 'all 0.2s';
            button.style.display = 'flex';
            button.style.alignItems = 'center';
            button.style.justifyContent = 'center';

            button.onmouseover = function() {
                this.style.background = '#0056b3';
                this.style.transform = 'scale(1.1)';
            };
            button.onmouseout = function() {
                this.style.background = '#007bff';
                this.style.transform = 'scale(1)';
            };

            document.body.appendChild(button);
        }

        // Salva i dati nel pulsante
        button.dataset.seriale = seriale;
        button.dataset.pulito = pulito || seriale;

        // Click per mostrare/nascondere il popup
        button.onclick = function() {
            const popup = document.querySelector('#serialeOriginalePopup');
            if (popup) {
                // Se il popup esiste, lo chiudiamo
                popup.remove();
            } else {
                // Altrimenti lo mostriamo
                showSerialeOriginalePopup(this.dataset.seriale, this.dataset.pulito);
            }
        };
    }

    // ============================
    // POPUP PERSISTENTE SERIALE ORIGINALE
    // ============================
    function showSerialeOriginalePopup(seriale, pulito = "") {
        if (!seriale) {
            const existing = document.querySelector('#serialeOriginalePopup');
            if (existing) existing.remove();
            return;
        }

        let popup = document.querySelector('#serialeOriginalePopup');

        if (!popup) {
            popup = document.createElement('div');
            popup.id = 'serialeOriginalePopup';
            popup.style.position = 'fixed';
            popup.style.zIndex = '10000';
            popup.style.minHeight = '35px';
            popup.style.padding = '8px 12px';
            popup.style.background = 'white';
            popup.style.color = '#333';
            popup.style.border = '2px solid #ddd';
            popup.style.borderRadius = '3px';
            popup.style.boxShadow = '0 1px 3px rgba(0,0,0,0.2)';
            popup.style.fontSize = '14px';
            popup.style.fontWeight = 'normal';
            popup.style.pointerEvents = 'auto';
            popup.style.whiteSpace = 'normal';
            popup.style.minWidth = '250px';
            popup.style.display = 'flex';
            popup.style.alignItems = 'center';
            popup.style.gap = '15px';

            document.body.appendChild(popup);
        }

        // Posiziona accanto al pulsante compatto
        popup.style.top = '55px';
        popup.style.left = '10px'; // 40px (width button) + 10px (left) + 10px (gap)
        popup.style.right = 'auto';

        popup.innerHTML = `
            <div style="display: flex; flex-direction: column; gap: 4px; flex: 1;">
                <div style="display: flex; flex-direction: column; gap: 2px;">
                    <span style="font-weight: 600; font-size: 13px;">Seriale Originale:</span>
                    <span style="font-size: 13px; word-break: break-all; min-width: 420px;">${seriale}</span>
                </div>
                <div style="display: flex; flex-direction: column; gap: 2px;">
                    <span style="font-weight: 600; font-size: 13px;">Pulizia:</span>
                    <span style="color: #007bff; font-weight: bold; font-size: 14px; word-break: break-all; min-width: 420px;">${pulito || seriale}</span>
                </div>
            </div>
            <button id="closeSerialPopup" style="
                background: #f0f0f0;
                border: 1px solid #ddd;
                color: #333;
                font-size: 16px;
                cursor: pointer;
                padding: 2px 6px;
                line-height: 1;
                border-radius: 2px;
                align-self: flex-start;
                transition: background 0.2s;
            " onmouseover="this.style.background='#e0e0e0'" onmouseout="this.style.background='#f0f0f0'">✖</button>
        `;

        const closeBtn = popup.querySelector('#closeSerialPopup');
        closeBtn.addEventListener('click', () => {
            popup.remove();
        });
    }

    // ============================
    // AGGIORNA TOGGLE NEL MENU (nuovo sistema)
    // ============================
    function updateToggleButton() {
        const toggleDiv = document.querySelector('#filtroPuliziaSeriali');
        const toggleText = document.querySelector('#filtroPuliziaSerialiText');

        if (!toggleDiv || !toggleText) {
            console.warn("⚠️ Elementi toggle non trovati");
            return;
        }

        // Aggiorna il testo
        toggleText.textContent = puliziaSerialiAttiva ? 'ATTIVO' : 'DISATTIVO';

        // Aggiorna lo stile del pulsante
        const button = toggleDiv.querySelector('a');
        if (button) {
            button.style.background = puliziaSerialiAttiva ? '#28a745' : '#dc3545';
            button.style.color = '#fff';
        }

        console.log("✅ Toggle aggiornato:", puliziaSerialiAttiva ? "ATTIVO" : "DISATTIVO");
    }

    // ============================
    // TOGGLE NEL MENU SWIPE (Pick)
    // ============================
    function addToggleToMenu() {
        const sheetModal = document.querySelector('.sheet-modal-inner');
        if (!sheetModal) {
            console.warn("⚠️ Menu swipe non trovato, retry...");
            setTimeout(addToggleToMenu, 500);
            return;
        }

        // Evita duplicati
        if (document.querySelector('#menuTogglePulizia')) {
            console.log("✅ Toggle già presente nel menu");
            return;
        }

        // Trova il punto di inserimento (prima di "Liste di prelievo aperte")
        const listeButton = Array.from(sheetModal.querySelectorAll('.padding-horizontal.padding-bottom'))
            .find(div => div.textContent.includes('Liste di prelievo aperte'));

        if (!listeButton) {
            console.warn("⚠️ Pulsante 'Liste di prelievo' non trovato");
            setTimeout(addToggleToMenu, 500);
            return;
        }

        // Crea il container del toggle
        const toggleContainer = document.createElement('div');
        toggleContainer.id = 'menuTogglePulizia';
        toggleContainer.className = 'padding-horizontal padding-bottom';
        toggleContainer.style.borderTop = '2px solid #ddd';
        toggleContainer.style.paddingTop = '15px';
        toggleContainer.style.marginTop = '10px';

        toggleContainer.innerHTML = `
            <a class="button button-large button-fill" id="togglePuliziaBtn" style="
                background: ${puliziaSerialiAttiva ? '#28a745' : '#dc3545'};
                color: #fff;
                font-weight: bold;
            ">
                <i class="las la-broom"></i>
                <span>${puliziaSerialiAttiva ? '🟢 Pulizia Seriali: ON' : '🔴 Pulizia Seriali: OFF'}</span>
            </a>
        `;

        // Inserisci PRIMA del pulsante "Liste di prelievo aperte"
        listeButton.parentNode.insertBefore(toggleContainer, listeButton);

        // Event listener
        const toggleBtn = toggleContainer.querySelector('#togglePuliziaBtn');
        toggleBtn.addEventListener('click', function(e) {
            e.preventDefault();
            e.stopPropagation();

            puliziaSerialiAttiva = !puliziaSerialiAttiva;
            localStorage.setItem('puliziaSerialiAttiva', puliziaSerialiAttiva);

            toggleBtn.style.background = puliziaSerialiAttiva ? '#28a745' : '#dc3545';
            toggleBtn.querySelector('span').textContent = puliziaSerialiAttiva ? '🟢 Pulizia Seriali: ON' : '🔴 Pulizia Seriali: OFF';

            const msg = puliziaSerialiAttiva ? "🟢 Pulizia seriali ATTIVATA" : "🔴 Pulizia seriali DISATTIVATA";
            showPopup(msg, puliziaSerialiAttiva ? '#28a745' : '#dc3545');
            console.log("🔄 Stato pulizia:", puliziaSerialiAttiva);
        });

        console.log("✅ Toggle aggiunto al menu swipe");
    }

    const preparaToggle = profilo.pick ? addToggleToMenu : updateToggleButton;

    // ============================
    // FUNZIONE GLOBALE PER IL TOGGLE (chiamata da onclick)
    // ============================
    if (!profilo.pick) unsafeWindow.toggleSerialCleaning = function() {
        puliziaSerialiAttiva = !puliziaSerialiAttiva;
        localStorage.setItem('puliziaSerialiAttiva', puliziaSerialiAttiva);

        updateToggleButton();

        const msg = puliziaSerialiAttiva ? "🟢 Pulizia seriali ATTIVATA" : "🔴 Pulizia seriali DISATTIVATA";
        showPopup(msg, puliziaSerialiAttiva ? '#28a745' : '#dc3545');
        console.log("🔄 Stato pulizia:", puliziaSerialiAttiva);
    };

    // ============================
    // INTERCETTA INPUT PRIMA DELLA WEBAPP
    // ============================
    function interceptInput() {
        const shootInput = document.querySelector('#shootInput');
        if (!shootInput) {
            setTimeout(interceptInput, 200);
            return;
        }

        console.log("✅ Campo #shootInput trovato - intercettazione attiva");

        // Intercetta PRIMA del submit del form
        shootInput.addEventListener('keydown', function(e) {
            if (e.key === 'Enter' && puliziaSerialiAttiva) {
                e.preventDefault();
                e.stopPropagation();
                e.stopImmediatePropagation();

                const rawValue = shootInput.value.trim();
                if (!rawValue) return;

                serialeOriginale = rawValue;
                const { PNESTRATTO, SERESTRATTO } = parseSeriale(rawValue);
                const cleanValue = SERESTRATTO || rawValue;

                if (cleanValue !== rawValue) {
                    console.log(`🧹 INTERCETTATO: "${rawValue}" → "${cleanValue}" | PN: "${PNESTRATTO}"`);
                    shootInput.value = cleanValue;
                    showCompactButton(rawValue, cleanValue);
                }

                // Ora invia il form con il valore pulito
                setTimeout(() => {
                    const form = shootInput.closest('form');
                    if (form) {
                        const submitEvent = new Event('submit', { bubbles: true, cancelable: true });
                        form.dispatchEvent(submitEvent);
                    }
                }, 50);
            }
        }, true); // useCapture = true per intercettare PRIMA

        // Reset pulsante quando campo vuoto
        shootInput.addEventListener('input', function() {
            if (!shootInput.value.trim()) {
                serialeOriginale = "";
                showCompactButton("");
                showSerialeOriginalePopup("");
            }
        });
    }

    // ============================
    // MONITOR DIALOG INPUT (dialogNewItem-Seriale)
    // ============================
    function monitorDialogInput() {
        const observer = new MutationObserver(() => {
            const dialogInput = document.querySelector(profilo.inputDialog);
            if (dialogInput && !dialogInput.dataset.cleanerAttached) {
                console.log("✅ Dialog input trovato");
                dialogInput.dataset.cleanerAttached = 'true';

                dialogInput.addEventListener('keydown', function(e) {
                    if (e.key === 'Enter' && puliziaSerialiAttiva) {
                        const rawValue = dialogInput.value.trim();
                        if (!rawValue) return;

                        serialeOriginale = rawValue;
                        const { PNESTRATTO, SERESTRATTO } = parseSeriale(rawValue);
                        const cleanValue = SERESTRATTO || rawValue;

                        if (cleanValue !== rawValue) {
                            dialogInput.value = cleanValue;
                            showCompactButton(rawValue, cleanValue);
                            console.log(`🧹 Dialog pulito: "${rawValue}" → "${cleanValue}"`);
                        }
                    }
                }, true);

                setTimeout(() => dialogInput.focus(), 100);
            }
        });

        observer.observe(document.body, { childList: true, subtree: true });
    }

    // ============================
    // INIZIALIZZAZIONE
    // ============================
    function init() {
        console.log("🚀 Inizializzazione script...");
        loadCSVData();

        // Aggiorna il toggle button all'avvio
        if (!profilo.pick) setTimeout(updateToggleButton, 1000);

        // Retry logic per assicurarsi che tutto si carichi
        let attempts = 0;
        const maxAttempts = 10;

        function tryInit() {
            attempts++;
            console.log(`🔄 Tentativo ${attempts}/${maxAttempts}`);

            preparaToggle();
            interceptInput();
            monitorDialogInput();

            // Verifica se almeno uno è riuscito
            const toggleExists = document.querySelector(profilo.toggle);
            const inputExists = document.querySelector('#shootInput');

            if (!toggleExists && !inputExists && attempts < maxAttempts) {
                console.warn(`⚠️ Elementi non trovati, retry in 500ms...`);
                setTimeout(tryInit, 500);
            } else {
                console.log("✅ Script inizializzato - Stato:", puliziaSerialiAttiva ? "ATTIVO" : "DISATTIVO");
            }
        }

        // Primo tentativo dopo un breve delay
        setTimeout(tryInit, 800);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }

    // Backup: se dopo 5 secondi non è ancora inizializzato, forza un nuovo tentativo
    setTimeout(() => {
        if (!document.querySelector(profilo.toggle)) {
            console.warn("⚠️ Forcing re-initialization...");
            init();
        }
    }, 5000);

}

/* ================================================================================
   MODULO: Pulizia Seriali: Entrata Merci   (origine: 3.0)
================================================================================ */
MODULI.push({
id: 'pulizia-grn',
nome: 'Pulizia Seriali: Entrata Merci',
descrizione: 'Pulisce i seriali scansionati in GRN',
pagine: ['http://172.18.20.20/GRN/*'],
avvia() {
puliziaSeriali({ pick: false, toggle: '#filtroPuliziaSeriali', inputDialog: '#dialogNewItem-Seriale', sinistraPulsante: '280px' });
}
});

/* ================================================================================
   MODULO: Pulizia Seriali: Pick   (origine: 3.0)
================================================================================ */
MODULI.push({
id: 'pulizia-pick',
nome: 'Pulizia Seriali: Pick',
descrizione: 'Pulisce i seriali scansionati nel prelievo',
pagine: ['http://172.18.20.20/Pick/*'],
avvia() {
puliziaSeriali({ pick: true, toggle: '#menuTogglePulizia', inputDialog: '.dialog-input', sinistraPulsante: '115px' });
}
});

/* ================================================================================
   MODULO: Verbale di Scarico: Reference / AWB   (origine: 3.4)
================================================================================ */
MODULI.push({
id: 'vds',
nome: 'Verbale di Scarico: Reference / AWB',
descrizione: 'Popup AWB/DDT/PO, totali peso e volume, salvataggio e archivio su Drive',
pagine: ['http://172.18.20.20/GRN/VDS/*'],
avvia() {
/* global vds, XLSX */

(function () {
    'use strict';

    function init() {
        const rifInput = document.getElementById("Rif");
        if (!rifInput) return;

        rifInput.readOnly = true;
        rifInput.style.cursor = "pointer";
        rifInput.style.backgroundColor = "#f5f7fa";

        rifInput.addEventListener("click", function () {
            openModal(rifInput.value);
        });
    }

    function openModal(existingValue = "") {

        const old = document.getElementById("rifModalOverlay");
        if (old) old.remove();

        let awb = "", ddt = "", numpo = "", posizionePO = "", tipoMerce = "Nuovo";

        if (existingValue.includes("/")) {
            const parts = existingValue.split("/");
            awb         = parts[0] || "";
            ddt         = parts[1] || "";
            numpo       = parts[2] || "";
            posizionePO = parts[3] || "";
            tipoMerce   = parts[4] || "Nuovo";
        }

        const overlay = document.createElement("div");
        overlay.id = "rifModalOverlay";
        overlay.innerHTML = `
            <div style="
                position: fixed;
                inset: 0;
                background: rgba(0,0,0,0.45);
                display: flex;
                align-items: center;
                justify-content: center;
                z-index: 99999;
                font-family: Arial, sans-serif;
            ">
                <div style="
                    background: #ffffff;
                    width: 420px;
                    border-radius: 8px;
                    box-shadow: 0 10px 30px rgba(0,0,0,0.2);
                    padding: 25px;
                    animation: fadeIn 0.2s ease-in-out;
                ">
                    <h3 style="
                        margin-top:0;
                        margin-bottom:20px;
                        color:#2f4050;
                        font-weight:600;
                    ">Gestione Reference / AWB</h3>

                    ${createInput("AWB",          "awbField",         awb)}
                    ${createInput("DDT",          "ddtField",         ddt)}
                    ${createInput("NumPO",        "numpoField",       numpo)}
                    ${createInput("Posizione PO", "posizionePOField", posizionePO)}
                    ${createSelect("Tipo Merce",  "tipoMerceField",   tipoMerce)}

                    <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:20px;">
                        <button id="rifCancel" style="${btnSecondary()}">Annulla</button>
                        <button id="rifSave"   style="${btnPrimary()}">Salva</button>
                    </div>
                </div>
            </div>

            <style>
                @keyframes fadeIn {
                    from { opacity:0; transform:scale(0.95); }
                    to   { opacity:1; transform:scale(1); }
                }
            </style>
        `;

        document.body.appendChild(overlay);

        // Listener slash→trattino sui campi testo
        ["awbField", "ddtField", "numpoField", "posizionePOField"].forEach(function(id) {
            document.getElementById(id).addEventListener("input", function () {
                const pos = this.selectionStart;
                const hadSlash = this.value.includes("/");
                this.value = this.value.replace(/\//g, "-");
                if (hadSlash) this.setSelectionRange(pos, pos);
            });
        });

        // Pulizia errore Posizione PO quando si digita
        document.getElementById("posizionePOField").addEventListener("input", function () {
            this.style.borderColor = "#d1d5db";
            this.style.backgroundColor = "#fff";
            const errMsg = document.getElementById("posizionePOError");
            if (errMsg) errMsg.remove();
        });

        document.getElementById("awbField").focus();

        document.getElementById("rifCancel").onclick = closeModal;
        overlay.addEventListener("click", function(e){
            if (e.target.id === "rifModalOverlay") closeModal();
        });

        document.getElementById("rifSave").onclick = function () {
            const awbVal         = document.getElementById("awbField").value.trim();
            const ddtVal         = document.getElementById("ddtField").value.trim();
            const numpoVal       = document.getElementById("numpoField").value.trim();
            const posizionePOVal = document.getElementById("posizionePOField").value.trim();
            const tipoMerceVal   = document.getElementById("tipoMerceField").value;

            // Validazione: Posizione PO obbligatoria se Tipo Merce = Nuovo
            if (tipoMerceVal === "Nuovo" && posizionePOVal === "") {
                const field = document.getElementById("posizionePOField");
                field.style.borderColor = "#e74c3c";
                field.style.backgroundColor = "#fff5f5";
                field.focus();

                let errMsg = document.getElementById("posizionePOError");
                if (!errMsg) {
                    errMsg = document.createElement("div");
                    errMsg.id = "posizionePOError";
                    errMsg.style.cssText = "color:#e74c3c; font-size:12px; margin-top:4px;";
                    errMsg.textContent = "⚠ Posizione PO è obbligatoria per Tipo Merce 'Nuovo'";
                    field.parentNode.appendChild(errMsg);
                }
                return;
            }

            const result = `${awbVal}/${ddtVal}/${numpoVal}/${posizionePOVal}/${tipoMerceVal}`;

            const rifInput = document.getElementById("Rif");
            rifInput.value = result;

            if (typeof vds !== "undefined" && typeof vds.updateRif === "function") {
                vds.updateRif();
            }

            closeModal();
        };

        document.addEventListener("keydown", escClose);
    }

    function createInput(label, id, value) {
        return `
            <div style="margin-bottom:15px;">
                <label style="
                    display:block;
                    font-size:13px;
                    font-weight:600;
                    margin-bottom:5px;
                    color:#555;
                ">${label}</label>
                <input type="text" id="${id}" value="${value}" style="
                    width:100%;
                    padding:8px 10px;
                    border:1px solid #d1d5db;
                    border-radius:4px;
                    font-size:14px;
                    box-sizing:border-box;
                    transition: all 0.2s;
                "
                onfocus="this.style.borderColor='#1ab394'"
                onblur="this.style.borderColor='#d1d5db'">
            </div>
        `;
    }

    function createSelect(label, id, selectedValue) {
        const options = ["Nuovo", "Censito", "Riutilizzo"];
        const optionsHtml = options.map(opt => `
            <option value="${opt}" ${opt === selectedValue ? "selected" : ""}>${opt}</option>
        `).join("");

        return `
            <div style="margin-bottom:15px;">
                <label style="
                    display:block;
                    font-size:13px;
                    font-weight:600;
                    margin-bottom:5px;
                    color:#555;
                ">${label}</label>
                <select id="${id}" style="
                    width:100%;
                    padding:8px 10px;
                    border:1px solid #d1d5db;
                    border-radius:4px;
                    font-size:14px;
                    box-sizing:border-box;
                    background:#fff;
                    cursor:pointer;
                    transition: all 0.2s;
                "
                onfocus="this.style.borderColor='#1ab394'"
                onblur="this.style.borderColor='#d1d5db'">
                    ${optionsHtml}
                </select>
            </div>
        `;
    }

    function btnPrimary() {
        return `
            background:#1ab394;
            color:white;
            border:none;
            padding:8px 16px;
            border-radius:4px;
            cursor:pointer;
            font-weight:600;
        `;
    }

    function btnSecondary() {
        return `
            background:#e5e7eb;
            color:#333;
            border:none;
            padding:8px 16px;
            border-radius:4px;
            cursor:pointer;
        `;
    }

    function closeModal() {
        const modal = document.getElementById("rifModalOverlay");
        if (modal) modal.remove();
        document.removeEventListener("keydown", escClose);
    }

    function escClose(e) {
        if (e.key === "Escape") closeModal();
    }

    const observer = new MutationObserver(() => {
        const rifInput = document.getElementById("Rif");
        if (rifInput) {
            init();
            observer.disconnect();
        }
    });

    observer.observe(document.body, { childList: true, subtree: true });

    // ===================== TOTALI PESO / VOLUME RIGHE =====================
    // Legge il numero dopo l'etichetta in grassetto: "<b>Peso Totale </b> 200 (Kg)"
    function leggiNumero(li, etichetta) {
        const b = Array.from(li.querySelectorAll("b")).find(x => x.textContent.trim() === etichetta);
        if (!b || !b.parentElement) return 0;
        const testo = b.parentElement.textContent.replace(b.textContent, "");
        const m = testo.match(/-?\d+(?:[.,]\d+)?/); // primo numero (per il volume ignora le dimensioni cm)
        return m ? parseFloat(m[0].replace(",", ".")) : 0;
    }

    function aggiornaTotali() {
        const righe = [];
        document.querySelectorAll("b").forEach(b => {
            if (b.textContent.trim() !== "Peso Totale") return;
            const li = b.closest("li");
            if (li && !righe.includes(li)) righe.push(li);
        });

        let box = document.getElementById("vds-totali");
        if (righe.length === 0) { if (box) box.remove(); return; }

        let peso = 0, volume = 0;
        righe.forEach(li => {
            peso   += leggiNumero(li, "Peso Totale");
            volume += leggiNumero(li, "Volume Totale");
        });

        if (!box) {
            box = document.createElement("div");
            box.id = "vds-totali";
            box.style.cssText = "padding:6px 16px;";

            const span = document.createElement("span");
            span.id = "vds-totali-testo";
            span.style.cssText = "color:#d32f2f; font-weight:bold; font-size:15px; white-space:pre;";
            box.appendChild(span);
        }
        // Sopra l'elenco delle righe
        const lista = righe[0].parentElement;
        if (box.nextElementSibling !== lista) lista.parentNode.insertBefore(box, lista);

        const testo = `Totale Peso: ${fmt(peso)} Kg     Totale Volume: ${fmt(volume)} m³`;
        const span = box.querySelector("#vds-totali-testo");
        if (span.textContent !== testo) span.textContent = testo; // evita scritture inutili
    }

    const fmt = n => (Math.round(n * 100) / 100).toString();

    setInterval(aggiornaTotali, 1000);

    // ===================== EXPORT VERBALE (PC + DRIVE) =====================
    // Web App Apps Script dedicata al Verbale (salva nella cartella Drive dei verbali)
    const VDS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbyCucmtGA7PI965phI4XJXra2fj1yrldGwOqPxh2lYu2I7zOKG5VPbFIijYSAkQhaySyw/exec";

    function testoDopoEtichetta(li, etichetta) {
        const b = Array.from(li.querySelectorAll("b")).find(x => x.textContent.trim() === etichetta);
        if (!b || !b.parentElement) return "";
        return b.parentElement.textContent.replace(b.textContent, "").replace(/\s+/g, " ").trim();
    }

    function leggiRigheVerbale() {
        return Array.from(document.querySelectorAll("#lista-articoli-ul > li")).map(li => {
            const head = li.querySelector("div[style*='inline-flex']");
            const numero = (head?.querySelector("span b")?.textContent || "").trim();
            const imballo = head ? head.textContent.replace(numero, "").replace(/\s+/g, " ").trim() : "";
            const volTxt = testoDopoEtichetta(li, "Volume Totale");
            const dim = (volTxt.match(/\d+(?:[.,]\d+)?x\d+(?:[.,]\d+)?x\d+(?:[.,]\d+)?/) || [""])[0];
            return {
                numero,
                imballo,
                quantita: leggiNumero(li, "Quantità"),
                peso: leggiNumero(li, "Peso Totale"),
                volume: leggiNumero(li, "Volume Totale"),
                dimensioni: dim
            };
        }).filter(r => r.numero || r.imballo);
    }

    function leggiTestataVerbale() {
        const rif = (document.getElementById("Rif")?.value || "").split("/");
        return {
            cardCode: (document.getElementById("CardCode")?.textContent || "").trim(),
            cardName: (document.getElementById("CardName")?.textContent || "").trim(),
            awb: rif[0] || "", ddt: rif[1] || "", numPO: rif[2] || "", posizionePO: rif[3] || "", tipoMerce: rif[4] || "",
            data: document.getElementById("data")?.value || "",
            oraInizio: document.getElementById("timeIn")?.value || "",
            oraFine: document.getElementById("timeOut")?.value || "",
            plant: document.getElementById("plantList")?.value || "",
            operatore: (document.getElementById("empTitle")?.textContent || "").trim()
        };
    }

    // CSV come la GRN: testo forzato per i codici, numeri con virgola decimale (Excel IT)
    function toCSVVerbale(rows) {
        const cella = v => typeof v === "number"
            ? String(v).replace(".", ",")
            : `"=""${String(v ?? "").replace(/"/g, '""')}"""`;
        const header = rows[0].map(v => `"${String(v).replace(/"/g, '""')}"`).join(";");
        return "sep=;\n" + header + "\n" + rows.slice(1).map(r => r.map(cella).join(";")).join("\n");
    }

    function scaricaXlsx(rows, fileName) {
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws["!cols"] = rows[0].map((_, c) => ({ wch: Math.min(Math.max(...rows.map(r => String(r[c] ?? "").length)) + 2, 40) }));
        XLSX.utils.book_append_sheet(wb, ws, "Verbale");
        const blob = new Blob([XLSX.write(wb, { bookType: "xlsx", type: "array" })],
            { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url; a.download = fileName; a.click();
        URL.revokeObjectURL(url);
    }

    // Fotografia della pagina (testata + righe): va presa PRIMA di vds.save(), che può svuotare la pagina
    function raccogliVerbale() {
        return { t: leggiTestataVerbale(), righe: leggiRigheVerbale() };
    }

    // Pulsante menu: chiede conferma se manca il BP. Alla conferma verbale (auto): nessuna domanda.
    function esportaVerbale(dati, auto = false) {
        const { t, righe } = dati || raccogliVerbale();
        if (righe.length === 0) { if (!auto) alert("Nessuna riga nel verbale!"); return; }
        if (!auto && !t.cardCode && !confirm("⚠️ Business Partner non selezionato. Esportare comunque?")) return;

        const header = ["Business Partner", "Ragione Sociale", "AWB", "DDT", "NumPO", "Posizione PO", "Tipo Merce",
                        "Data", "Ora Inizio", "Ora Fine", "Plant", "Operatore",
                        "Riga", "Imballo", "Quantità", "Peso Totale (Kg)", "Volume Totale (m3)", "Dimensioni (cm)"];
        const testata = [t.cardCode, t.cardName, t.awb, t.ddt, t.numPO, t.posizionePO, t.tipoMerce,
                         t.data, t.oraInizio, t.oraFine, t.plant, t.operatore];
        const rows = [header];
        let totQ = 0, totP = 0, totV = 0;
        righe.forEach(r => {
            rows.push([...testata, r.numero, r.imballo, r.quantita, r.peso, r.volume, r.dimensioni]);
            totQ += r.quantita; totP += r.peso; totV += r.volume;
        });
        rows.push([...testata.map(() => ""), "TOTALE", "", +fmt(totQ), +fmt(totP), +fmt(totV), ""]);

        const pulisci = s => String(s).replace(/[\\/:*?"<>|]+/g, "-").trim();
        const base = pulisci(`Verbale di scarico - ${t.cardName || t.cardCode || "SenzaBP"} - AWB ${t.awb || "NA"} - ${t.data || "SenzaData"}`);
        const csv = toCSVVerbale(rows);

        // Solo Drive: CSV nella cartella dei verbali (via Apps Script dedicata).
        // Il download in locale si fa dal popup 📂 Verbali.
        GM_xmlhttpRequest({
            method: "POST",
            url: VDS_SCRIPT_URL,
            headers: { "Content-Type": "application/json" },
            data: JSON.stringify({ fileName: `${base}.csv`, content: btoa(unescape(encodeURIComponent(csv))) }),
            onload: res => {
                try {
                    const d = JSON.parse(res.responseText);
                    if (d.success) { console.log("✅ Verbale caricato su Drive:", d.url); alert("✅ Verbale caricato su Drive"); }
                    else { console.error("❌ Errore Drive Verbale:", d.error); alert("⚠️ Errore caricamento Drive: " + d.error); }
                } catch (err) {
                    console.log("⚠️ Risposta non JSON (Verbale), upload presumibilmente completato.");
                    alert("Upload Drive inviato (risposta non verificabile).");
                }
            },
            onerror: err => { console.warn("⚠️ Errore rete Verbale → Apps Script:", err); alert("⚠️ Upload Drive fallito (rete)."); }
        });
    }

    // ===================== EXPORT AUTOMATICO ALLA CONFERMA VERBALE =====================
    // Avvolge vds.save (pulsante "Conferma Verbale"): fotografa i dati, salva, poi esporta
    const hookSave = setInterval(() => {
        if (typeof vds === "undefined" || typeof vds.save !== "function") return;
        clearInterval(hookSave);
        if (vds.save.__exportHook) return;
        const originalSave = vds.save;
        vds.save = function (...args) {
            const dati = raccogliVerbale();
            const esito = originalSave.apply(this, args);
            console.log("✅ Conferma Verbale cliccato, avvio export");
            esportaVerbale(dati, true);
            return esito;
        };
        vds.save.__exportHook = true;
    }, 500);

    // ===================== PULSANTI NEL MENU (come Entrata Merci) =====================
    function aggiungiMenuVerbale() {
        const modal = document.querySelector(".sheet-modal-inner .sheet-modal-swipe-step");
        if (!modal || document.getElementById("vds-export-wrapper")) return;

        const wrapper = document.createElement("div");
        wrapper.id = "vds-export-wrapper";
        wrapper.style.cssText = "display:flex; flex-wrap:wrap; gap:10px; padding:10px; margin-top:20px; border-top:1px solid #ddd; width:100%; box-sizing:border-box;";

        const btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = "☁️ Salva verbale su Drive";
        btn.style.cssText = "flex:1; min-width:120px; padding:8px 5px; margin:2px; font-size:12px; border:none; border-radius:4px; cursor:pointer; color:#fff; font-weight:bold; background:#0d6efd;";
        btn.addEventListener("click", e => { e.preventDefault(); esportaVerbale(); });

        wrapper.appendChild(btn);
        modal.appendChild(wrapper);
    }
    setInterval(aggiungiMenuVerbale, 1000);

    // ===================== POPUP ARCHIVIO VERBALI (da Drive) =====================
    function gmGetJson(params) {
        const qs = Object.entries(params).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join("&");
        return new Promise((resolve, reject) => {
            GM_xmlhttpRequest({
                method: "GET",
                url: `${VDS_SCRIPT_URL}?${qs}`,
                timeout: 60000,
                onload: res => {
                    try { resolve(JSON.parse(res.responseText)); }
                    catch (e) { reject(new Error("Risposta non valida dalla Apps Script")); }
                },
                onerror: () => reject(new Error("Errore di rete")),
                ontimeout: () => reject(new Error("Timeout"))
            });
        });
    }

    function gmPostJson(body) {
        return new Promise((resolve, reject) => {
            GM_xmlhttpRequest({
                method: "POST",
                url: VDS_SCRIPT_URL,
                headers: { "Content-Type": "application/json" },
                data: JSON.stringify(body),
                timeout: 60000,
                onload: res => {
                    try { resolve(JSON.parse(res.responseText)); }
                    catch (e) { reject(new Error("Risposta non valida dalla Apps Script")); }
                },
                onerror: () => reject(new Error("Errore di rete")),
                ontimeout: () => reject(new Error("Timeout"))
            });
        });
    }

    // Conferma eliminazione: avviso ben visibile, risolve true solo con "Elimina"
    function confermaEliminazione(f) {
        return new Promise(resolve => {
            const s = (f && f.summary) || {};
            const box = document.createElement("div");
            box.style.cssText = "position:fixed; inset:0; background:rgba(0,0,0,.6); z-index:100000; display:flex; align-items:center; justify-content:center; font-family:Arial,sans-serif;";
            box.innerHTML = `
                <style>#vds-del-box button { width:auto !important; flex:none; }</style>
                <div id="vds-del-box" style="background:#fff; border-radius:8px; width:92vw; max-width:480px; overflow:hidden; box-shadow:0 8px 30px rgba(0,0,0,.4); border:3px solid #dc3545;">
                    <div style="background:#dc3545; color:#fff; padding:12px 16px; font-size:18px; font-weight:bold;">🗑️ Eliminazione verbale</div>
                    <div style="padding:14px 16px; font-size:14px; line-height:1.5;">
                        <div style="margin-bottom:10px;">
                            <b>${esc(s.ragioneSociale || s.bp || (f && f.name) || "")}</b><br>
                            AWB ${esc(s.awb || "—")} · DDT ${esc(s.ddt || "—")} · Verbale ${esc(itData(s.data))}
                        </div>
                        <div style="background:#fff3cd; border:2px solid #ffc107; border-radius:6px; padding:10px 12px; font-size:15px; font-weight:bold; color:#7a5300;">
                            ⚠️ Stai eliminando il VDS. Ricorda di eliminarlo anche in B1 se hai già confermato sulla WebApp.
                        </div>
                        <div style="font-size:12px; color:#666; margin-top:8px;">Il file va nel cestino di Drive (recuperabile per circa 30 giorni).</div>
                    </div>
                    <div style="display:flex; justify-content:flex-end; gap:10px; padding:10px 16px; border-top:1px solid #eee;">
                        <button type="button" id="vds-del-annulla" style="padding:8px 16px; border:none; border-radius:4px; background:#e5e7eb; cursor:pointer;">Annulla</button>
                        <button type="button" id="vds-del-ok" style="padding:8px 16px; border:none; border-radius:4px; background:#dc3545; color:#fff; font-weight:bold; cursor:pointer;">Elimina</button>
                    </div>
                </div>`;
            document.body.appendChild(box);
            const fine = v => { box.remove(); resolve(v); };
            box.querySelector("#vds-del-annulla").onclick = () => fine(false);
            box.querySelector("#vds-del-ok").onclick = () => fine(true);
        });
    }

    const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
    const isoGiorno = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    const itData = s => /^\d{4}-\d{2}-\d{2}$/.test(s || "") ? s.split("-").reverse().join("/") : (s || "");

    function aggiungiPulsanteArchivio() {
        if (document.getElementById("vds-btn-archivio")) return;
        const cerca = document.querySelector("button[onclick='dialogBusinessPartners()']");
        if (!cerca) return;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.id = "vds-btn-archivio";
        btn.className = "button button-fill";
        btn.style.cssText = "width:auto; margin:0 0 0 8px; background:#6f42c1;";
        btn.innerHTML = '<i class="icon f7-icons">folder</i>Verbali';
        btn.addEventListener("click", e => { e.preventDefault(); apriArchivio(); });
        // Cerca + Verbali affiancati
        const box = cerca.parentElement;
        box.style.display = "flex";
        box.style.alignItems = "center";
        cerca.style.margin = "0";
        box.appendChild(btn);
    }
    setInterval(aggiungiPulsanteArchivio, 1000);

    function apriArchivio() {
        document.getElementById("vds-archivio-overlay")?.remove();
        const oggi = new Date();
        const da = new Date(); da.setDate(oggi.getDate() - 2); // ultimi 3 giorni (oggi compreso)

        const overlay = document.createElement("div");
        overlay.id = "vds-archivio-overlay";
        overlay.style.cssText = "position:fixed; inset:0; background:rgba(0,0,0,.5); z-index:99999; display:flex; align-items:flex-start; justify-content:center; padding-top:5vh; font-family:Arial,sans-serif;";
        overlay.innerHTML = `
            <style>
                /* lo stile della WebApp allarga i button al 100%: nel popup restano compatti */
                #vds-archivio-overlay button { width:auto !important; flex:none; }
            </style>
            <div style="background:#fff; border-radius:8px; width:95vw; max-width:900px; max-height:88vh; display:flex; flex-direction:column; box-shadow:0 6px 20px rgba(0,0,0,.3);">
                <div style="padding:10px 14px; border-bottom:1px solid #ddd; display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
                    <strong style="font-size:16px; color:#2f4050; margin-right:auto;">📂 Verbali di scarico</strong>
                    <label style="font-size:13px;">Dal <input type="date" id="vds-arch-da" value="${isoGiorno(da)}"></label>
                    <label style="font-size:13px;">Al <input type="date" id="vds-arch-a" value="${isoGiorno(oggi)}"></label>
                    <button type="button" id="vds-arch-carica" style="padding:5px 10px; border:none; border-radius:4px; background:#0d6efd; color:#fff; font-weight:bold; cursor:pointer;">Carica</button>
                    <button type="button" id="vds-arch-chiudi" style="padding:5px 10px; border:none; border-radius:4px; background:#dc3545; color:#fff; font-weight:bold; cursor:pointer;">✖</button>
                </div>
                <div style="padding:8px 14px; border-bottom:1px solid #eee;">
                    <div style="display:flex; gap:8px;">
                        <input type="text" id="vds-arch-filtro" placeholder="🔍 Filtra per BP, AWB, DDT, PO, plant, operatore..." autocomplete="off"
                               style="flex:1; min-width:0; padding:7px 10px; font-size:14px; border:2px solid #1565c0; border-radius:6px; box-sizing:border-box;">
                        <select id="vds-arch-operatore" style="padding:6px 8px; font-size:14px; border:2px solid #1565c0; border-radius:6px; max-width:40%;">
                            <option value="">👤 Tutti gli operatori</option>
                        </select>
                    </div>
                    <div id="vds-arch-info" style="font-size:12px; color:#666; margin-top:4px;"></div>
                </div>
                <div id="vds-arch-body" style="overflow-y:auto; flex:1; padding:0 14px 10px;"></div>
            </div>`;
        document.body.appendChild(overlay);

        const $ = id => overlay.querySelector("#" + id);
        // Si chiude SOLO con la X (niente clic fuori, niente Esc)
        $("vds-arch-chiudi").onclick = () => overlay.remove();

        let elenco = [];

        const renderElenco = () => {
            const q = $("vds-arch-filtro").value.trim().toLowerCase();
            const op = $("vds-arch-operatore").value;
            const vis = elenco.filter(f =>
                (!op || ((f.summary || {}).operatore || "") === op) &&
                (!q || JSON.stringify(f.summary || {}).toLowerCase().includes(q) || f.name.toLowerCase().includes(q)));
            $("vds-arch-info").textContent = `${vis.length} verbali${q ? ` (su ${elenco.length})` : ""}`;
            $("vds-arch-body").innerHTML = vis.length === 0 ? '<div style="padding:20px; text-align:center; color:#888;">Nessun verbale trovato</div>' : vis.map(f => {
                const s = f.summary || {};
                return `<div class="vds-arch-item" data-id="${esc(f.id)}" style="padding:9px 6px; border-bottom:1px solid #eee; cursor:pointer;">
                    <div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">
                        <strong>${esc(s.ragioneSociale || s.bp || "—")}</strong>
                        <span style="font-size:12px; color:#666; margin-left:auto;">Verbale ${esc(itData(s.data))} · caricato ${esc(f.created)}</span>
                        <button type="button" class="vds-arch-dl" data-id="${esc(f.id)}" title="Scarica Excel"
                                style="padding:3px 8px; border:none; border-radius:4px; background:#28a745; color:#fff; cursor:pointer; font-size:13px;">⬇️</button>
                        <button type="button" class="vds-arch-del" data-id="${esc(f.id)}" title="Elimina verbale"
                                style="padding:3px 8px; border:none; border-radius:4px; background:#dc3545; color:#fff; cursor:pointer; font-size:13px;">🗑️</button>
                    </div>
                    <div style="font-size:13px; color:#333; margin-top:2px;">
                        AWB <b>${esc(s.awb || "—")}</b> · DDT ${esc(s.ddt || "—")} · PO ${esc(s.numPO || "—")} · ${esc(s.tipoMerce || "")} · Plant ${esc(s.plant || "—")}
                        · 👤 ${esc(s.operatore || "—")}
                    </div>
                    <div style="font-size:13px; color:#d32f2f; font-weight:bold; margin-top:2px;">
                        ${esc(s.colli ?? "—")} righe · Peso ${esc(s.peso || "—")} Kg · Volume ${esc(s.volume || "—")} m³
                    </div>
                </div>`;
            }).join("");
            $("vds-arch-body").querySelectorAll(".vds-arch-item").forEach(el => {
                el.onmouseenter = () => el.style.background = "#f5f8ff";
                el.onmouseleave = () => el.style.background = "";
                el.onclick = () => apriDettaglio(el.dataset.id);
            });
            $("vds-arch-body").querySelectorAll(".vds-arch-dl").forEach(b => {
                b.onclick = async e => {
                    e.stopPropagation(); // non aprire il dettaglio
                    b.disabled = true; b.textContent = "⏳";
                    try {
                        const r = await gmGetJson({ action: "get", id: b.dataset.id });
                        if (!r.success) throw new Error(r.error || "Errore");
                        scaricaDaArchivio(r);
                    } catch (err) { alert("⚠️ Download non riuscito: " + err.message); }
                    b.disabled = false; b.textContent = "⬇️";
                };
            });
            $("vds-arch-body").querySelectorAll(".vds-arch-del").forEach(b => {
                b.onclick = e => { e.stopPropagation(); eliminaVerbale(b.dataset.id); };
            });
        };

        // Elimina (cestino Drive) dopo conferma; poi torna all'elenco aggiornato
        const eliminaVerbale = async id => {
            const f = elenco.find(x => x.id === id);
            if (!(await confermaEliminazione(f))) return;
            try {
                const r = await gmPostJson({ action: "delete", id });
                if (!r.success) throw new Error(r.error || "Errore");
                elenco = elenco.filter(x => x.id !== id);
                renderElenco();
                alert("🗑️ Verbale eliminato da Drive.\n⚠️ Ricorda di eliminarlo anche in B1 se già confermato.");
            } catch (err) {
                alert("⚠️ Eliminazione non riuscita: " + err.message);
            }
        };

        // Excel dal file su Drive: Quantità/Peso/Volume come numeri, il resto come testo
        const scaricaDaArchivio = r => {
            const h = r.header || [];
            const numCols = ["Quantità", "Peso Totale (Kg)", "Volume Totale (m3)"].map(n => h.indexOf(n));
            const rows = [h, ...(r.rows || []).map(row => row.map((v, i) =>
                numCols.includes(i) && /^-?\d+(?:,\d+)?$/.test(v) ? parseFloat(v.replace(",", ".")) : v))];
            scaricaXlsx(rows, (r.name || "Verbale di scarico").replace(/\.csv$/i, "") + ".xlsx");
        };

        const carica = async () => {
            const daVal = $("vds-arch-da").value, aVal = $("vds-arch-a").value;
            if (!daVal || !aVal) { alert("Imposta le due date"); return; }
            $("vds-arch-info").textContent = "Caricamento…";
            $("vds-arch-body").innerHTML = "";
            try {
                const r = await gmGetJson({ action: "list", from: daVal, to: aVal });
                if (!r.success) throw new Error(r.error || "Errore");
                elenco = r.files || [];
                // Tendina operatori dai verbali caricati (mantiene la scelta se ancora presente)
                const sel = $("vds-arch-operatore"), prec = sel.value;
                const operatori = [...new Set(elenco.map(f => (f.summary || {}).operatore).filter(Boolean))].sort();
                sel.innerHTML = '<option value="">👤 Tutti gli operatori</option>' +
                    operatori.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join("");
                if (operatori.includes(prec)) sel.value = prec;
                renderElenco();
                if (r.truncated) $("vds-arch-info").textContent += " — ⚠️ troppi risultati, restringi il periodo";
            } catch (err) {
                $("vds-arch-info").textContent = "⚠️ " + err.message;
            }
        };

        const apriDettaglio = async id => {
            const f = elenco.find(x => x.id === id);
            $("vds-arch-body").innerHTML = '<div style="padding:20px; text-align:center; color:#888;">Caricamento dettaglio…</div>';
            try {
                const r = await gmGetJson({ action: "get", id });
                if (!r.success) throw new Error(r.error || "Errore");
                const h = r.header || [], rows = r.rows || [];
                const idx = n => h.indexOf(n);
                const first = rows[0] || [];
                const val = n => idx(n) >= 0 ? (first[idx(n)] || "—") : "—";
                const colRighe = ["Riga", "Imballo", "Quantità", "Peso Totale (Kg)", "Volume Totale (m3)", "Dimensioni (cm)"].filter(n => idx(n) >= 0);
                const cella = "border:1px solid #ccc; padding:4px 6px; font-size:13px;";

                $("vds-arch-body").innerHTML = `
                    <div style="display:flex; justify-content:space-between; align-items:center; margin:10px 0;">
                        <button type="button" id="vds-arch-indietro" style="padding:5px 10px; border:none; border-radius:4px; background:#eee; cursor:pointer;">← Elenco</button>
                        <span style="display:flex; align-items:center; gap:10px;">
                            <button type="button" id="vds-arch-scarica" style="padding:5px 10px; border:none; border-radius:4px; background:#28a745; color:#fff; font-weight:bold; cursor:pointer;">⬇️ Scarica Excel</button>
                            <button type="button" id="vds-arch-elimina" style="padding:5px 10px; border:none; border-radius:4px; background:#dc3545; color:#fff; font-weight:bold; cursor:pointer;">🗑️ Elimina</button>
                        </span>
                    </div>
                    <div style="font-size:14px; line-height:1.6; margin-bottom:10px;">
                        <div><b>Business Partner:</b> ${esc(val("Business Partner"))} ${esc(val("Ragione Sociale"))}</div>
                        <div><b>AWB:</b> ${esc(val("AWB"))} &nbsp; <b>DDT:</b> ${esc(val("DDT"))} &nbsp; <b>NumPO:</b> ${esc(val("NumPO"))} &nbsp; <b>Pos. PO:</b> ${esc(val("Posizione PO"))} &nbsp; <b>Tipo Merce:</b> ${esc(val("Tipo Merce"))}</div>
                        <div><b>Data:</b> ${esc(itData(val("Data")))} &nbsp; <b>Ora:</b> ${esc(val("Ora Inizio"))} – ${esc(val("Ora Fine"))} &nbsp; <b>Plant:</b> ${esc(val("Plant"))}</div>
                        <div><b>Operatore:</b> ${esc(val("Operatore"))}</div>
                    </div>
                    <table style="width:100%; border-collapse:collapse;">
                        <thead><tr>${colRighe.map(n => `<th style="${cella} background:#f0f0f0; text-align:left;">${esc(n)}</th>`).join("")}</tr></thead>
                        <tbody>${rows.map(row => {
                            const tot = row[idx("Riga")] === "TOTALE";
                            return `<tr style="${tot ? "font-weight:bold; background:#fff5f5; color:#d32f2f;" : ""}">${colRighe.map(n => `<td style="${cella}">${esc(row[idx(n)])}</td>`).join("")}</tr>`;
                        }).join("")}</tbody>
                    </table>`;
                $("vds-arch-info").textContent = f ? f.name : (r.name || "");
                $("vds-arch-indietro").onclick = renderElenco;
                $("vds-arch-scarica").onclick = () => scaricaDaArchivio(r);
                $("vds-arch-elimina").onclick = () => eliminaVerbale(id);
            } catch (err) {
                $("vds-arch-body").innerHTML = `<div style="padding:20px; color:#d32f2f;">⚠️ ${esc(err.message)}</div>`;
            }
        };

        $("vds-arch-carica").onclick = carica;
        $("vds-arch-filtro").addEventListener("input", renderElenco);
        $("vds-arch-operatore").addEventListener("change", renderElenco);
        carica();
    }

})();
}
});

/* ================================================================================
   MODULO: Verbale di Carico Merce   (origine: 8.0, ATS14 e ATS71 unificati)
================================================================================ */
MODULI.push({
id: 'vdc',
nome: 'Verbale di Carico Merce',
descrizione: 'Verbale, etichette e riepilogo con i dati del plant scelto',
pagine: ['http://172.18.20.20/', 'http://172.18.20.20:8095/'],
avvia() {
(function () {
'use strict';

/* ================================================================
   CONFIG
================================================================ */
const PROFILO = AddOn.profiloPlant() || { magazzino: '', email: '', bp: '', commessa: '' };
const EMAIL_TO = PROFILO.email;
const GAS_URL = 'https://script.google.com/macros/s/AKfycbzG0jy-B_QbIYDTYqLzD0Jnr2Bvn9_uccdjdErK_y7oYU7vbseEF5AO5u0AjmdzFCcR/exec';
const DEST_API_URL = 'https://script.google.com/macros/s/AKfycbzP-L7wJgg6njb6FKUGGYaceMHYm0vQ0nQAIte5W7hWiSorKykQYHjYfO140bC0TyhH/exec';

const DEST_GID = {
    'VODAFONE-NTD': 422824578,
    'VODAFONE-FLM': 655395330,
    'INWIT':        1836812344,
    'ZAS':          0,
    'GREENCHEM':    783261315,
    'JOIGUM':       114825062,
    'AG-LOGISTICA': 414795981
};

const BUSINESS_PARTNERS = [
    'C000021 – FASTWEB SPA',
    'C000383 – ZAS TRADING SRL',
    'C000384 – AG LOGISTICA SRL',
    'C000223 – GREENCHEM SOLUTIONS SRL',
    'C000198 – JOYGUM SRL',
    'C000207 – INFRASTRUTTURE WIRELESS ITALIANE SPA',
];

const BP_TO_COMMESSA = {
    'C000021 – FASTWEB SPA':                        'VODAFONE-NTD',
    'C000383 – ZAS TRADING SRL':                    'ZAS',
    'C000384 – AG LOGISTICA SRL':                   'AG-LOGISTICA',
    'C000223 – GREENCHEM SOLUTIONS SRL':            'GREENCHEM',
    'C000198 – JOYGUM SRL':                         'JOIGUM',
    'C000207 – INFRASTRUTTURE WIRELESS ITALIANE SPA': 'INWIT',
};

/* ================================================================
   STATE
================================================================ */
let righeCarico = [];
// [MODIFICA] odps ora è array di oggetti { id, numero, peso }
// era: let odps = [];
let odps = [];
let destinazioni = {};
let builtOnce = false;
// [MODIFICA] editRigaId per modalità modifica riga
let editRigaId = null;

/* ================================================================
   CREAZIONE DOCNUM UNIVOCO
================================================================ */
function generateDocNum() {
    const now = new Date();
    const pad = (n, l) => String(n).padStart(l, '0');
    return (
        now.getFullYear().toString() +
        pad(now.getMonth() + 1, 2) +
        pad(now.getDate(), 2) +
        pad(now.getHours(), 2) +
        pad(now.getMinutes(), 2) +
        pad(now.getSeconds(), 2) +
        pad(now.getMilliseconds(), 3)
    );
}
function fmtIt(num, decimali = 3) {
    return Number(num).toFixed(decimali).replace('.', ',');
}

/* ================================================================
   CSS — scoped a #vdc-ov, copiato esattamente dall'HTML originale
   [MODIFICA] aggiunti solo: .btn-edit-row, .row-actions, .odp-peso-badge,
              .btn-edit-odp, .odp-item-info, .odp-item-actions,
              .odp-list-modal-item flex update, .btn-splitta
================================================================ */
function injectCSS() {
    if (document.getElementById('vdc-style')) return;
    const s = document.createElement('style');
    s.id = 'vdc-style';
    s.textContent = `

/* ---- OVERLAY ---- */
#vdc-ov {
    display: none;
    position: fixed;
    top: 0; left: 0; right: 0; bottom: 0;
    z-index: 2147483647;
    background: #f2f2f7;
    flex-direction: column;
    overflow: hidden;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    font-size: 16px;
    color: #1c1c1e;
    -webkit-tap-highlight-color: transparent;
    box-sizing: border-box;
}
#vdc-ov.vdc-show { display: flex; }
#vdc-ov div, #vdc-ov span, #vdc-ov button, #vdc-ov input,
#vdc-ov select, #vdc-ov textarea, #vdc-ov a, #vdc-ov img {
    box-sizing: border-box;
    -webkit-tap-highlight-color: transparent;
}

/* ---- TOP BAR ---- */
#vdc-ov .topbar {
    background: linear-gradient(135deg, #1e3a5f 0%, #2d5986 100%);
    padding: 12px 16px;
    display: flex;
    align-items: center;
    gap: 12px;
    z-index: 200;
    box-shadow: 0 2px 12px rgba(0,0,0,0.25);
    min-height: 60px;
    flex-shrink: 0;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    position: relative;
}
#vdc-ov .topbar-logo { height: 36px; width: auto; object-fit: contain; flex-shrink: 0; }
#vdc-ov .topbar-title {
    font-size: 22px; font-weight: 700;
    position: absolute;
    left: 50%; transform: translateX(-50%);
    letter-spacing: 0.3px; color: white; margin: 0; padding: 0;
    font-family: inherit;
    white-space: nowrap;
    pointer-events: none;
}
#vdc-ov .btn-back {
    background: rgba(255,255,255,0.15);
    border: none;
    color: white;
    font-size: 20px;
    font-weight: 600;
    cursor: pointer;
    width: 100px;
    height: 50px;
    border-radius: 8px;
    white-space: nowrap;
    flex-shrink: 0;
    font-family: inherit;
    margin: auto 0 0 0;
    line-height: 1;
    display: flex;
    align-items: center;
    justify-content: center;
}
#vdc-ov .btn-back:hover { background: rgba(255,255,255,0.25); }

/* ---- TABS ---- */
#vdc-ov .tabs {
    display: flex;
    background: white;
    border-bottom: 1px solid #d1d1d6;
    z-index: 150;
    box-shadow: 0 1px 4px rgba(0,0,0,0.06);
    flex-shrink: 0;
}
#vdc-ov .tab-btn {
    flex: 1;
    padding: 13px 6px;
    border: none;
    background: none;
    font-size: 16px;
    font-weight: 600;
    color: #8e8e93;
    cursor: pointer;
    border-bottom: 3px solid transparent;
    transition: all 0.2s;
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 5px;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    margin: 0;
}
#vdc-ov .tab-btn.active { color: #007aff; border-bottom-color: #007aff; }
#vdc-ov .badge {
    background: #ff3b30;
    color: white;
    border-radius: 10px;
    padding: 1px 6px;
    font-size: 11px;
    font-weight: 700;
    min-width: 18px;
    text-align: center;
    font-family: inherit;
}
#vdc-ov .badge.hidden { display: none; }

/* ---- SCROLL AREA ---- */
#vdc-ov .scroll-area {
    flex: 1;
    overflow-y: auto;
    -webkit-overflow-scrolling: touch;
    padding: 14px 14px 90px;
}

/* ---- TAB PANELS ---- */
#vdc-ov .tab-content { display: none; }
#vdc-ov .tab-content.active { display: block; }

/* ---- CARD ---- */
#vdc-ov .card {
    background: white;
    border-radius: 14px;
    overflow: hidden;
    margin-bottom: 14px;
    box-shadow: 0 1px 6px rgba(0,0,0,0.08);
}

/* ---- SECTION LABEL ---- */
#vdc-ov .section-label {
    font-size: 13px;
    font-weight: 700;
    color: #8e8e93;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    padding: 12px 4px 6px;
    display: block;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    margin: 0;
}

/* ---- FIELD ROW ---- */
#vdc-ov .field-row {
    padding: 13px 16px;
    border-bottom: 0.5px solid #e5e5ea;
    display: flex;
    align-items: center;
    gap: 10px;
    min-height: 52px;
    margin: 0;
}
#vdc-ov .field-row:last-child { border-bottom: none; }
#vdc-ov .field-label {
    font-size: 15px;
    font-weight: 500;
    color: #1c1c1e;
    min-width: 140px;
    flex-shrink: 0;
    font-family: inherit;
    margin: 0; padding: 0;
}
#vdc-ov .field-value { flex: 1; display: flex; justify-content: flex-end; }
#vdc-ov .field-input {
    border: none;
    outline: none;
    font-size: 15px;
    color: #3c3c43;
    background: transparent;
    text-align: right;
    width: 100%;
    font-family: inherit;
    padding: 0; margin: 0;
}
#vdc-ov textarea.field-input {
    text-align: left;
    resize: none;
    padding-top: 4px;
    line-height: 1.4;
}
#vdc-ov .field-select {
    border: none;
    outline: none;
    font-size: 15px;
    color: #3c3c43;
    background: transparent;
    text-align: right;
    width: 100%;
    cursor: pointer;
    -webkit-appearance: none;
    font-family: inherit;
    padding: 0; margin: 0;
}

/* ---- DESTINO DROPDOWN ---- */
#vdc-destino-dd {
    display: none;
    position: fixed;
    background: white;
    border: 1px solid #d1d1d6;
    border-radius: 12px;
    box-shadow: 0 8px 30px rgba(0,0,0,0.18);
    z-index: 2147483647;
    max-height: 300px;
    overflow-y: auto;
    min-width: 220px;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
#vdc-destino-dd .dest-item {
    padding: 12px 14px;
    cursor: pointer;
    border-bottom: 0.5px solid #f2f2f7;
    font-size: 14px;
    color: #1c1c1e;
    margin: 0;
}
#vdc-destino-dd .dest-item:last-child { border-bottom: none; }
#vdc-destino-dd .dest-item:hover { background: #f2f2f7; }
#vdc-destino-dd .dest-hint {
    padding: 12px 14px;
    font-size: 13px;
    color: #8e8e93;
    font-style: italic;
    margin: 0;
}

/* ---- SUMMARY BAR ---- */
#vdc-ov .summary-bar {
    background: linear-gradient(135deg, #1e3a5f 0%, #2d5986 100%);
    padding: 14px;
    border-radius: 14px;
    display: flex;
    justify-content: space-around;
    margin-bottom: 14px;
    box-shadow: 0 4px 14px rgba(30,58,95,0.3);
}
#vdc-ov .summary-item { text-align: center; margin: 0; padding: 0; }
#vdc-ov .summary-value {
    font-size: 24px; font-weight: 800; line-height: 1;
    color: white; margin: 0; padding: 0;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
#vdc-ov .summary-label {
    font-size: 11px; opacity: 0.8; margin-top: 3px;
    color: white; padding: 0;
    font-family: inherit;
}

/* ---- ROW ITEMS ---- */
#vdc-ov .row-item {
    padding: 12px 12px;
    border-bottom: 0.5px solid #e5e5ea;
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 0;
    width: 100%;
    overflow: hidden;
}
#vdc-ov .row-item:last-child { border-bottom: none; }
#vdc-ov .row-num {
    background: #007aff;
    color: white;
    border-radius: 50%;
    width: 28px; height: 28px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 13px;
    font-weight: 700;
    flex-shrink: 0;
    margin: 0; padding: 0;
    font-family: inherit;
    line-height: 1;
}
#vdc-ov .row-info { flex: 1; min-width: 0; margin: 0; padding: 0; }
#vdc-ov .row-title {
    font-size: 15px; font-weight: 700; color: #1c1c1e;
    margin: 0; padding: 0;
    font-family: inherit;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
#vdc-ov .row-sub {
    font-size: 12px; color: #8e8e93; margin-top: 3px;
    line-height: 1.4; padding: 0;
    font-family: inherit;
}
#vdc-ov .row-note {
    font-size: 12px; color: #ff9500; margin-top: 2px;
    font-style: italic; padding: 0;
    font-family: inherit;
}
/* [MODIFICA] bottoni riga: edit + del affiancati — compatti per stare nella riga */
#vdc-ov .row-actions { display: flex; gap: 4px; flex-shrink: 0; }
#vdc-ov .btn-del-row {
    background: #ff3b30;
    color: white;
    border: none;
    border-radius: 7px;
    padding: 6px 9px;
    font-size: 13px;
    cursor: pointer;
    flex-shrink: 0;
    width: 32px;
    height: 32px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: inherit;
    margin: 0;
    line-height: 1;
}
/* [MODIFICA] bottone modifica riga */
#vdc-ov .btn-edit-row {
    background: #007aff;
    color: white;
    border: none;
    border-radius: 7px;
    padding: 6px 9px;
    font-size: 13px;
    cursor: pointer;
    flex-shrink: 0;
    width: 32px;
    height: 32px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: inherit;
    margin: 0;
    line-height: 1;
}

/* ---- ODP ITEMS ---- */
#vdc-ov .odp-item {
    padding: 13px 90px 13px 15px;
    border-bottom: 0.5px solid #e5e5ea;
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin: 0;
}
#vdc-ov .odp-item:last-child { border-bottom: none; }
#vdc-ov .odp-number {
    font-size: 16px; font-weight: 700; color: #1c1c1e;
    margin: 0; padding: 0; font-family: inherit;
}
#vdc-ov .odp-idx {
    font-size: 13px; color: #8e8e93; margin-left: 8px;
    padding: 0; font-family: inherit;
}
/* [MODIFICA] badge peso ODP nella vista principale */
#vdc-ov .odp-peso-badge {
    font-size: 12px; color: #34c759; font-weight: 600; margin-left: 8px;
}
/* [MODIFICA] info + actions affiancati nel modal ODP */
#vdc-ov .odp-item-info { display: flex; flex-direction: column; gap: 2px; }
#vdc-ov .odp-item-peso { font-size: 12px; color: #34c759; font-weight: 600; }
#vdc-ov .odp-item-actions { display: flex; gap: 6px; align-items: center; }
#vdc-ov .btn-edit-odp {
    background: #007aff;
    color: white;
    border: none;
    border-radius: 8px;
    padding: 6px 10px;
    font-size: 13px;
    cursor: pointer;
    font-family: inherit;
    margin: 0;
    line-height: 1;
}

/* ---- EMPTY STATE ---- */
#vdc-ov .empty-state {
    text-align: center;
    padding: 40px 20px;
    color: #c7c7cc;
    font-size: 15px;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    margin: 0;
}
#vdc-ov .empty-icon {
    font-size: 40px; margin-bottom: 8px; display: block;
    line-height: 1;
}

/* ---- BTN ADD ---- */
#vdc-ov .btn-add {
    background: #ff3b30;
    color: white;
    border: none;
    border-radius: 14px;
    padding: 16px;
    width: 100%;
    font-size: 16px;
    font-weight: 700;
    cursor: pointer;
    margin-bottom: 12px;
    margin-top: 0;
    letter-spacing: 0.3px;
    box-shadow: 0 4px 12px rgba(255,59,48,0.3);
    transition: transform 0.1s, box-shadow 0.1s;
    display: block;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    line-height: 1.4;
}
#vdc-ov .btn-add:active { transform: scale(0.98); box-shadow: none; }

/* [MODIFICA] bottone Splitta Peso */
#vdc-ov .btn-splitta {
    background: linear-gradient(135deg, #ff9500 0%, #ff6b00 100%);
    color: white;
    border: none;
    border-radius: 14px;
    padding: 14px 16px;
    width: 100%;
    font-size: 15px;
    font-weight: 700;
    cursor: pointer;
    margin-bottom: 12px;
    margin-top: 0;
    letter-spacing: 0.3px;
    box-shadow: 0 4px 12px rgba(255,149,0,0.3);
    transition: transform 0.1s, box-shadow 0.1s;
    display: block;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    line-height: 1.4;
}
#vdc-ov .btn-splitta:active { transform: scale(0.98); box-shadow: none; }

/* ---- BTN STAMPA ETICHETTE COLLI ---- */
#vdc-ov .btn-etichetta {
    background: linear-gradient(135deg, #5856d6 0%, #3634a3 100%);
    color: white; border: none; border-radius: 14px;
    padding: 14px 16px; width: 100%; font-size: 15px; font-weight: 700;
    cursor: pointer; margin-bottom: 12px; margin-top: 0;
    letter-spacing: 0.3px; box-shadow: 0 4px 12px rgba(88,86,214,0.3);
    transition: transform 0.1s, box-shadow 0.1s; display: block;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    line-height: 1.4;
}
#vdc-ov .btn-etichetta:active { transform: scale(0.98); box-shadow: none; }

/* ---- BTN STAMPA RIEPILOGO SPEDIZIONE ---- */
#vdc-ov .btn-riepilogo {
    background: linear-gradient(135deg, #00b894 0%, #00856f 100%);
    color: white; border: none; border-radius: 14px;
    padding: 14px 16px; width: 100%; font-size: 15px; font-weight: 700;
    cursor: pointer; margin-bottom: 12px; margin-top: 0;
    letter-spacing: 0.3px; box-shadow: 0 4px 12px rgba(0,184,148,0.3);
    transition: transform 0.1s, box-shadow 0.1s; display: block;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    line-height: 1.4;
}
#vdc-ov .btn-riepilogo:active { transform: scale(0.98); box-shadow: none; }

/* ---- BTN STAMPA ODP (per singola riga ODP) ---- */
#vdc-ov .btn-print-odp {
    background: #5856d6; color: white; border: none; border-radius: 8px;
    padding: 6px 10px; font-size: 13px; cursor: pointer;
    font-family: inherit; margin: 0; line-height: 1; flex-shrink: 0;
}

/* ---- BOTTOM BAR ---- */
#vdc-ov .bottom-bar {
    position: absolute;
    bottom: 0; left: 0; right: 0;
    background: white;
    padding: 12px 16px;
    border-top: 0.5px solid #d1d1d6;
    z-index: 200;
    box-shadow: 0 -4px 20px rgba(0,0,0,0.08);
}
#vdc-ov .btn-confirm-verbale {
    background: linear-gradient(135deg, #34c759 0%, #28a745 100%);
    color: white;
    border: none;
    border-radius: 14px;
    padding: 16px;
    width: 100%;
    font-size: 16px;
    font-weight: 700;
    cursor: pointer;
    box-shadow: 0 4px 14px rgba(52,199,89,0.35);
    transition: transform 0.1s;
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 8px;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    margin: 0;
    line-height: 1.4;
}
#vdc-ov .btn-confirm-verbale:active { transform: scale(0.98); }
#vdc-ov .btn-confirm-verbale:disabled { background: #c7c7cc; box-shadow: none; cursor: not-allowed; }

/* ---- MODAL OVERLAY ---- */
#vdc-ov .modal-overlay {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0,0,0,0.5);
    z-index: 2147483647;
    align-items: flex-end;
    justify-content: center;
    backdrop-filter: blur(2px);
}
#vdc-ov .modal-overlay.show { display: flex; }
#vdc-ov .modal-sheet {
    background: white;
    width: 100%;
    max-width: 640px;
    max-height: 92vh;
    border-radius: 20px 20px 0 0;
    overflow-y: auto;
    animation: vdcSlideUp 0.28s cubic-bezier(0.34, 1.56, 0.64, 1);
    overscroll-behavior: contain;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
@keyframes vdcSlideUp {
    from { transform: translateY(110%); opacity: 0.5; }
    to   { transform: translateY(0);    opacity: 1; }
}
#vdc-ov .modal-handle {
    width: 40px; height: 4px;
    background: #d1d1d6;
    border-radius: 2px;
    margin: 12px auto 0;
}
#vdc-ov .modal-header {
    padding: 16px 20px 12px;
    font-size: 18px;
    font-weight: 700;
    text-align: center;
    border-bottom: 0.5px solid #e5e5ea;
    color: #1c1c1e;
    margin: 0;
    font-family: inherit;
}
#vdc-ov .modal-body { padding: 16px; margin: 0; }
#vdc-ov .modal-field { margin-bottom: 16px; }
#vdc-ov .modal-label {
    font-size: 13px;
    font-weight: 600;
    color: #8e8e93;
    text-transform: uppercase;
    letter-spacing: 0.3px;
    margin-bottom: 6px;
    margin-top: 0;
    padding: 0;
    display: block;
    font-family: inherit;
}
#vdc-ov .modal-input {
    width: 100%;
    padding: 13px 14px;
    border: 1.5px solid #e5e5ea;
    border-radius: 12px;
    font-size: 16px;
    outline: none;
    color: #1c1c1e;
    transition: border-color 0.2s;
    background: white;
    display: block;
    font-family: inherit;
    margin: 0;
}
#vdc-ov .modal-input:focus { border-color: #007aff; }
#vdc-ov .modal-input[readonly] { background: #f9f9f9; color: #8e8e93; }
#vdc-ov .modal-select {
    width: 100%;
    padding: 13px 14px;
    border: 1.5px solid #e5e5ea;
    border-radius: 12px;
    font-size: 16px;
    outline: none;
    color: #1c1c1e;
    background: white;
    cursor: pointer;
    -webkit-appearance: none;
    display: block;
    font-family: inherit;
    margin: 0;
}
#vdc-ov .modal-select:focus { border-color: #007aff; }
#vdc-ov .row-3cols { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 12px; }
#vdc-ov .modal-actions {
    display: flex;
    gap: 10px;
    padding: 12px 16px 20px;
    border-top: 0.5px solid #e5e5ea;
    margin: 0;
}
#vdc-ov .btn-cancel-m {
    flex: 1;
    padding: 14px;
    border: 1.5px solid #d1d1d6;
    border-radius: 12px;
    background: white;
    font-size: 16px;
    font-weight: 600;
    cursor: pointer;
    color: #1c1c1e;
    font-family: inherit;
    margin: 0;
    line-height: 1;
}
#vdc-ov .btn-ok-m {
    flex: 2;
    padding: 14px;
    border: none;
    border-radius: 12px;
    background: #007aff;
    color: white;
    font-size: 16px;
    font-weight: 700;
    cursor: pointer;
    font-family: inherit;
    margin: 0;
    line-height: 1;
}
#vdc-ov .btn-ok-m:hover { background: #0066dd; }

/* ODP modal — [MODIFICA] layout a griglia numero + peso */
#vdc-ov .odp-add-row { display: flex; gap: 10px; margin-bottom: 12px; }
#vdc-ov .odp-add-row .modal-input { flex: 1; margin-bottom: 0; }
#vdc-ov .odp-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-bottom: 12px; }
#vdc-ov .odp-grid .modal-input { margin-bottom: 0; }
#vdc-ov .btn-odp-add {
    padding: 13px 18px;
    background: #007aff;
    color: white;
    border: none;
    border-radius: 12px;
    font-size: 22px;
    cursor: pointer;
    font-weight: 700;
    flex-shrink: 0;
    width: auto;
    font-family: inherit;
    margin: 0;
    line-height: 1;
    height: 52px;
    align-self: end;
}
#vdc-ov .odp-list-modal {
    max-height: 240px;
    overflow-y: auto;
    border: 1.5px solid #e5e5ea;
    border-radius: 12px;
}
#vdc-ov .odp-list-modal-item {
    padding: 12px 14px;
    border-bottom: 0.5px solid #e5e5ea;
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 15px;
    font-weight: 600;
}
#vdc-ov .odp-list-modal-item:last-child { border-bottom: none; }

/* chip */
#vdc-ov .chip {
    display: inline-block;
    background: #e8f4ff;
    color: #007aff;
    border-radius: 20px;
    padding: 3px 10px;
    font-size: 12px;
    font-weight: 600;
    margin-right: 4px;
}

/* toast */
.vdc-toast {
    position: fixed;
    bottom: 90px;
    left: 50%;
    transform: translateX(-50%);
    background: rgba(0,0,0,0.82);
    color: white;
    padding: 12px 24px;
    border-radius: 22px;
    font-size: 14px;
    font-weight: 600;
    z-index: 2147483647;
    white-space: nowrap;
    pointer-events: none;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}

@media (max-width: 400px) {
    #vdc-ov .row-3cols { grid-template-columns: 1fr 1fr; }
    #vdc-ov .field-label { min-width: 120px; font-size: 14px; }
    #vdc-ov .odp-grid { grid-template-columns: 1fr; }
}

/* ---- MENU ENTRY ---- */
#VDC-TM .item-title  { color: #2d5986; font-weight: 700; }
#VDC-TM .item-subtitle { color: #8e8e93; font-size: 12px; }
    `;
    document.head.appendChild(s);
}

/* ================================================================
   BUILD OVERLAY
================================================================ */
function buildOverlay() {
    if (builtOnce) return;
    builtOnce = true;

    const ov = document.createElement('div');
    ov.id = 'vdc-ov';
    ov.innerHTML = `

<!-- TOP BAR -->
<div class="topbar">
    <img src="/Content/GRN/images/logo.png" class="topbar-logo" onerror="this.style.display='none'" alt="Logo">
    <div class="topbar-title">Verbale di Carico Merce</div>
    <button class="btn-back" id="vdc-back">‹ Indietro</button>
</div>

<!-- TABS -->
<div class="tabs">
    <button class="tab-btn active" data-tab="intestazione">📋 Intestazione</button>
    <button class="tab-btn" data-tab="carico">
        📦 Carico <span class="badge hidden" id="badge-carico">0</span>
    </button>
    <button class="tab-btn" data-tab="odp">
        🔢 ODP <span class="badge hidden" id="badge-odp">0</span>
    </button>
</div>

<!-- SCROLL AREA -->
<div class="scroll-area" id="vdc-scroll">

    <!-- ===== TAB INTESTAZIONE ===== -->
    <div class="tab-content active" id="tab-intestazione">

        <div class="section-label">Dati Principali</div>
        <div class="card">
            <div class="field-row">
                <span class="field-label">Business Partner</span>
                <div class="field-value">
                    <select class="field-select" id="vdc-bp"></select>
                </div>
            </div>
            <div class="field-row">
                <span class="field-label">Data</span>
                <div class="field-value">
                    <input type="date" class="field-input" id="vdc-data">
                </div>
            </div>
            <div class="field-row">
                <span class="field-label">Plant</span>
                <div class="field-value">
                    <input type="text" class="field-input" id="vdc-plant" placeholder="es. CE71">
                </div>
            </div>
             <div class="field-row">
                <span class="field-label">Tipo Spedizione</span>
                <div class="field-value">
                    <select class="field-select" id="vdc-tipo-spedizione">
                        <option value="">— Seleziona —</option>
                        <option value="Standard">🚚 Standard</option>
                        <option value="Espresso">⚡ Espresso</option>
                        <option value="Dedicato">🎯 Dedicato</option>
                    </select>
                </div>
            </div>
        </div>

        <div class="section-label">Commessa &amp; Destinazione</div>
        <div class="card">
            <div class="field-row">
                <span class="field-label">Commessa</span>
                <div class="field-value">
                    <select class="field-select" id="vdc-commessa">
                        <option value="">Seleziona...</option>
                        <option value="VODAFONE-NTD">FASTWEB Spa – NTD</option>
                        <option value="VODAFONE-FLM">FASTWEB Spa – FLM</option>
                        <option value="INWIT">INWIT SpA</option>
                        <option value="ZAS">ZAS TRADING SRL</option>
                        <option value="GREENCHEM">GREENCHEM</option>
                        <option value="JOIGUM">JOIGUM</option>
                        <option value="AG-LOGISTICA">AG LOGISTICA</option>
                    </select>
                </div>
            </div>
            <div class="field-row">
                <span class="field-label">Destino</span>
                <div class="field-value">
                    <input type="text" class="field-input" id="vdc-destino"
                        placeholder="Digita per cercare…" autocomplete="off">
                </div>
            </div>
        </div>

        <div class="section-label">Note Generali</div>
        <div class="card">
            <div class="field-row" style="align-items:flex-start;">
                <textarea class="field-input" id="vdc-note" rows="3"
                    placeholder="Note generali sul verbale..."></textarea>
            </div>
        </div>
    </div>

    <!-- ===== TAB CARICO ===== -->
    <div class="tab-content" id="tab-carico">
        <div class="summary-bar">
            <div class="summary-item">
                <div class="summary-value" id="sumColli">0</div>
                <div class="summary-label">Colli Tot.</div>
            </div>
            <div class="summary-item">
                <div class="summary-value" id="sumVolume">0.000</div>
                <div class="summary-label">Volume m³</div>
            </div>
            <div class="summary-item">
                <div class="summary-value" id="sumPeso">0</div>
                <div class="summary-label">Peso kg</div>
            </div>
        </div>
        <div class="card" id="righeContainer">
            <div class="empty-state">
                <div class="empty-icon">📭</div>
                Nessuna riga inserita
            </div>
        </div>
        <button class="btn-add" id="btn-add-riga">➕&nbsp; AGGIUNGI RIGA</button>
        <button class="btn-splitta" id="btn-splitta-peso">⚖️&nbsp; SPLITTA PESO DA ODP</button>
        <button class="btn-etichetta" id="btn-stampa-etichette">🏷️&nbsp; STAMPA ETICHETTE COLLI</button>
        <button class="btn-riepilogo" id="btn-stampa-riepilogo">📋&nbsp; STAMPA ETICHETTA RIEPILOGO SPEDIZIONE</button>
    </div>

    <!-- ===== TAB ODP ===== -->
    <div class="tab-content" id="tab-odp">
        <div class="card" id="odpContainer">
            <div class="empty-state">
                <div class="empty-icon">📂</div>
                Nessun ODP inserito
            </div>
        </div>
        <button class="btn-add" id="btn-add-odp">➕&nbsp; AGGIUNGI ODP</button>
    </div>

</div><!-- /scroll-area -->

<!-- BOTTOM BAR -->
<div class="bottom-bar">
    <button class="btn-confirm-verbale" id="vdc-conferma">
        ✅&nbsp; CONFERMA VERBALE DI CARICO
    </button>
</div>

<!-- MODAL RIGA — identico all'originale, aggiunto solo id al modal-header per modifica -->
<div class="modal-overlay" id="modalRiga">
    <div class="modal-sheet">
        <div class="modal-handle"></div>
        <div class="modal-header" id="modalRigaHeader">Aggiungi Riga Carico</div>
        <div class="modal-body">
            <div class="modal-field">
                <div class="modal-label">Imballo *</div>
                <select class="modal-select" id="m-imballo">
                    <option value="">— Seleziona tipo —</option>
                    <option value="Pallet">🟫 Pallet</option>
                    <option value="Pallet Fuori Misura">📦 Pallet Fuori Misura</option>
                    <option value="Parcel">📫 Parcel</option>
                </select>
            </div>
            <div class="modal-field">
                <div class="modal-label">Quantità *</div>
                <input type="number" class="modal-input" id="m-quantita" value="1" min="1" step="1">
            </div>
            <div class="modal-field">
                <div class="modal-label">Dimensioni (cm)</div>
                <div class="row-3cols">
                    <div>
                        <div class="modal-label" style="font-size:11px; margin-bottom:4px;">Larghezza</div>
                        <input type="number" class="modal-input" id="m-larghezza" value="0" min="0" step="1">
                    </div>
                    <div>
                        <div class="modal-label" style="font-size:11px; margin-bottom:4px;">Profondità</div>
                        <input type="number" class="modal-input" id="m-profondita" value="0" min="0" step="1">
                    </div>
                    <div>
                        <div class="modal-label" style="font-size:11px; margin-bottom:4px;">Altezza</div>
                        <input type="number" class="modal-input" id="m-altezza" value="0" min="0" step="1">
                    </div>
                </div>
            </div>
            <div class="modal-field">
                <div class="modal-label">Volume Totale (m³)
                    <span style="color:#8e8e93; font-size:11px; text-transform:none; font-weight:400;">
                        calcolato automaticamente
                    </span>
                </div>
                <input type="number" class="modal-input" id="m-volume" value="0.0000" readonly>
            </div>
            <div class="modal-field">
                <div class="modal-label">Peso Totale riga (kg)</div>
                <input type="number" class="modal-input" id="m-peso" value="0" min="0" step="0.1">
            </div>
            <div class="modal-field">
                <div class="modal-label">Note</div>
                <input type="text" class="modal-input" id="m-note" placeholder="Eventuali note sulla riga...">
            </div>
        </div>
        <div class="modal-actions">
            <button class="btn-cancel-m" id="btn-annulla-riga">ANNULLA</button>
            <button class="btn-ok-m" id="btn-salva-riga">✓ CONFERMA</button>
        </div>
    </div>
</div>

<!-- MODAL ODP — [MODIFICA] aggiunto campo Peso accanto al numero -->
<div class="modal-overlay" id="modalODP">
    <div class="modal-sheet">
        <div class="modal-handle"></div>
        <div class="modal-header" id="modalODPHeader">Gestione ODP</div>
        <div class="modal-body">
            <div class="modal-field">
                <div class="modal-label">Inserisci ODP e Peso (puoi incollare più valori separati da spazio)</div>
                <div class="odp-grid">
                    <div>
                        <div class="modal-label" style="font-size:11px;margin-bottom:4px;">Numero ODP *</div>
                        <input type="text" class="modal-input" id="m-odp-input" placeholder="es. 6500001">
                    </div>
                    <div>
                        <div class="modal-label" style="font-size:11px;margin-bottom:4px;">Peso (kg)</div>
                        <input type="text" class="modal-input" id="m-odp-peso" placeholder="es. 85 200">
                    </div>
                </div>
                <button class="btn-odp-add" id="btn-odp-add" style="width:100%;margin-top:6px;">＋ AGGIUNGI</button>
            </div>
            <div class="modal-label" style="margin-bottom:8px;">
                ODP Inseriti <span id="odp-count-modal" class="chip">0</span>
            </div>
            <div class="odp-list-modal" id="odpListModal">
                <div style="padding:16px; text-align:center; color:#c7c7cc; font-size:14px;">Nessun ODP aggiunto</div>
            </div>
        </div>
        <div class="modal-actions">
            <button class="btn-ok-m" id="btn-chiudi-odp">✓ CHIUDI</button>
        </div>
    </div>
</div>
    `;

    document.body.appendChild(ov);

    // dropdown destino fuori dall'overlay
    const dd = document.createElement('div');
    dd.id = 'vdc-destino-dd';
    document.body.appendChild(dd);

    bindEvents();
}

/* ================================================================
   BIND EVENTS
================================================================ */
function bindEvents() {
    q('#vdc-back').addEventListener('click', chiudiOverlay);

    qa('#vdc-ov .tab-btn').forEach(btn =>
        btn.addEventListener('click', () => switchTab(btn.dataset.tab)));

    const bpSel = q('#vdc-bp');
    const opt0 = new Option('Seleziona...', '');
    bpSel.appendChild(opt0);
    BUSINESS_PARTNERS.forEach(bp => bpSel.appendChild(new Option(bp, bp)));

    bpSel.value = PROFILO.bp;
bpSel.addEventListener('change', () => {
    const commessaVal = BP_TO_COMMESSA[bpSel.value] || '';
    q('#vdc-commessa').value = commessaVal;
    q('#vdc-destino').value = '';
    hidDD();
    if (commessaVal) caricaDest(commessaVal);
});

    q('#vdc-plant').value = AddOn.config().plant;
    q('#vdc-tipo-spedizione').value = 'Standard';
    q('#vdc-data').value = new Date().toISOString().split('T')[0];
    q('#vdc-commessa').value = PROFILO.commessa;
    if (PROFILO.commessa) caricaDest(PROFILO.commessa);

    q('#vdc-commessa').addEventListener('change', () => {
        const c = q('#vdc-commessa').value;
        q('#vdc-destino').value = '';
        hidDD();
        if (c) caricaDest(c);
    });

    // Destino — [MODIFICA] aggiunto click + focus per aprire lista
    q('#vdc-destino').addEventListener('input', mostraDD);
    q('#vdc-destino').addEventListener('focus', mostraDD);
    q('#vdc-destino').addEventListener('click', mostraDD);
    q('#vdc-destino').addEventListener('blur', () => setTimeout(hidDD, 200));

    // Modal riga — identico all'originale
    q('#btn-add-riga').addEventListener('click', () => apriRiga(null));
    q('#btn-annulla-riga').addEventListener('click', chiudiRiga);
    q('#btn-salva-riga').addEventListener('click', salvaRiga);
    q('#m-imballo').addEventListener('change', onImballo);
    ['m-altezza','m-larghezza','m-profondita'].forEach(id =>
        q('#'+id).addEventListener('input', calcolaVolume));
    q('#m-quantita').addEventListener('input', calcolaVolume);

    // [MODIFICA] bottone Splitta Peso
    q('#btn-splitta-peso').addEventListener('click', () => splittaPeso('manual'));
    q('#btn-stampa-etichette').addEventListener('click', stampaEtichette);
    q('#btn-stampa-riepilogo').addEventListener('click', stampaEtichettaRiepilogo);

    // Modal ODP
    q('#btn-add-odp').addEventListener('click', apriODP);
    q('#btn-odp-add').addEventListener('click', aggiungiODP);
    q('#m-odp-input').addEventListener('keypress', e => {
        if (e.key === 'Enter') { e.preventDefault(); q('#m-odp-peso').focus(); }
    });
    q('#m-odp-peso').addEventListener('keypress', e => {
        if (e.key === 'Enter') { e.preventDefault(); aggiungiODP(); }
    });
    q('#btn-chiudi-odp').addEventListener('click', chiudiODP);

    q('#vdc-conferma').addEventListener('click', confermaVerbale);
}

/* ================================================================
   HELPERS
================================================================ */
const q = sel => document.querySelector(sel);
const qa = sel => document.querySelectorAll(sel);

function hidDD() {
    const dd = document.getElementById('vdc-destino-dd');
    if (dd) dd.style.display = 'none';
}

/* ================================================================
   OPEN / CLOSE OVERLAY
================================================================ */
function apriOverlay() {
    if (!AddOn.profiloPlant()) { AddOn.apriPannello('Per il Verbale di Carico serve prima il plant.'); return; }
    buildOverlay();
    q('#vdc-ov').classList.add('vdc-show');
    document.body.style.overflow = 'hidden';
    switchTab('intestazione');
}

function chiudiOverlay() {
    const ov = document.getElementById('vdc-ov');
    if (ov) ov.classList.remove('vdc-show');
    hidDD();
    document.body.style.overflow = '';
}

/* ================================================================
   TABS
================================================================ */
function switchTab(nome) {
    qa('#vdc-ov .tab-content').forEach(p => p.classList.remove('active'));
    qa('#vdc-ov .tab-btn').forEach(b => b.classList.remove('active'));
    const panel = document.getElementById('tab-' + nome);
    const btn = q('#vdc-ov .tab-btn[data-tab="' + nome + '"]');
    if (panel) panel.classList.add('active');
    if (btn) btn.classList.add('active');
    document.getElementById('vdc-scroll').scrollTop = 0;
}

/* ================================================================
   DESTINAZIONI
   [MODIFICA] fuzzy: normalizza trattini/spazi prima del confronto
================================================================ */
function caricaDest(commessa) {
    if (destinazioni[commessa] !== undefined) return;
    destinazioni[commessa] = null;

    GM_xmlhttpRequest({
        method:  'POST',
        url:     DEST_API_URL,
        headers: { 'Content-Type': 'application/json' },
        data:    JSON.stringify({ mode: 'list', gid: DEST_GID[commessa] }),
        onload:  r => {
            try { destinazioni[commessa] = JSON.parse(r.responseText).data || []; }
            catch { destinazioni[commessa] = []; }
            const dest = q('#vdc-destino');
            if (q('#vdc-commessa').value === commessa && document.activeElement === dest) {
                mostraDD();
            }
        },
        onerror: () => { destinazioni[commessa] = []; }
    });
}

// Normalizza per confronto fuzzy: trattini/slash → spazio, spazi multipli → uno
function normDest(str) {
    return str.toLowerCase()
        .replace(/[-–—\/\\\.]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
}

function mostraDD() {
    const commessa = q('#vdc-commessa').value;
    const testoRaw = (q('#vdc-destino').value || '').trim();
    const testo = normDest(testoRaw);
    const dd = document.getElementById('vdc-destino-dd');
    const inp = q('#vdc-destino');
    const rect = inp.getBoundingClientRect();

    dd.style.top  = (rect.bottom + 4) + 'px';
    dd.style.left = rect.left + 'px';
    dd.style.width = Math.max(rect.width, 240) + 'px';
    dd.innerHTML = '';

    if (!commessa) {
        const h = document.createElement('div');
        h.className = 'dest-hint';
        h.textContent = 'Seleziona prima una commessa';
        dd.appendChild(h);
        dd.style.display = 'block';
        return;
    }

    const lista = destinazioni[commessa];
    if (lista === null) {
        const h = document.createElement('div');
        h.className = 'dest-hint';
        h.textContent = '⏳ Caricamento…';
        dd.appendChild(h);
        dd.style.display = 'block';
        return;
    }
    if (!lista || !lista.length) { dd.style.display = 'none'; return; }

    // [MODIFICA] confronto su versioni normalizzate; se testo vuoto mostra tutto
    const filt = testo
        ? lista.filter(d => normDest(d.destino).includes(testo))
        : lista;

    if (!filt.length) { dd.style.display = 'none'; return; }

    filt.forEach(d => {
        const item = document.createElement('div');
        item.className = 'dest-item';
        item.textContent = d.destino;
        item.addEventListener('mousedown', e => {
            e.preventDefault();
            q('#vdc-destino').value = d.destino;
            dd.style.display = 'none';
        });
        dd.appendChild(item);
    });
    dd.style.display = 'block';
}

/* ================================================================
   MODAL RIGA — uguale all'originale + supporto modifica
================================================================ */
function apriRiga(rigaDaModificare) {
    editRigaId = rigaDaModificare ? rigaDaModificare.id : null;

    if (rigaDaModificare) {
        q('#modalRigaHeader').textContent = 'Modifica Riga Carico';
        q('#m-imballo').value    = rigaDaModificare.imballo;
        q('#m-quantita').value   = rigaDaModificare.quantita;
        q('#m-altezza').value    = rigaDaModificare.altezza;
        q('#m-larghezza').value  = rigaDaModificare.larghezza;
        q('#m-profondita').value = rigaDaModificare.profondita;
        q('#m-volume').value     = (rigaDaModificare.volume * rigaDaModificare.quantita).toFixed(4);
        q('#m-peso').value       = rigaDaModificare.peso;
        q('#m-note').value       = rigaDaModificare.note;
    } else {
        // identico all'originale v5.2
        q('#modalRigaHeader').textContent = 'Aggiungi Riga Carico';
        q('#m-imballo').value    = '';
        q('#m-quantita').value   = 1;
        q('#m-altezza').value    = 0;
        q('#m-larghezza').value  = 0;
        q('#m-profondita').value = 0;
        q('#m-volume').value     = '0.0000';
        q('#m-peso').value       = 0;
        q('#m-note').value       = '';
    }
    q('#modalRiga').classList.add('show');
}

function chiudiRiga() {
    editRigaId = null;
    q('#modalRiga').classList.remove('show');
}

function onImballo() {
    if (q('#m-imballo').value === 'Pallet') {
        q('#m-larghezza').value = 80;
        q('#m-profondita').value = 120;
    }
    calcolaVolume();
}

function calcolaVolume() {
    const h   = parseFloat(q('#m-altezza').value)   || 0;
    const l   = parseFloat(q('#m-larghezza').value)  || 0;
    const p   = parseFloat(q('#m-profondita').value) || 0;
    const qty = parseInt(q('#m-quantita').value)     || 1;
    const volUnit = (h * l * p) / 1_000_000;
    q('#m-volume').value = (volUnit * qty).toFixed(4);
}

function salvaRiga() {
    const imballo = q('#m-imballo').value;
    if (!imballo) { toast('⚠️ Seleziona il tipo di imballo!'); return; }

    const h   = parseFloat(q('#m-altezza').value)   || 0;
    const l   = parseFloat(q('#m-larghezza').value)  || 0;
    const p   = parseFloat(q('#m-profondita').value) || 0;
    const qty = parseInt(q('#m-quantita').value)     || 1;
    const volUnit = (h * l * p) / 1_000_000;

    const dati = {
        imballo,
        quantita:   qty,
        altezza:    h,
        larghezza:  l,
        profondita: p,
        volume:     volUnit,
        peso:       parseFloat(q('#m-peso').value) || 0,
        note:       q('#m-note').value.trim()
    };

    if (editRigaId !== null) {
        const idx = righeCarico.findIndex(r => r.id === editRigaId);
        if (idx !== -1) { dati.id = editRigaId; righeCarico[idx] = dati; }
        toast('✏️ Riga aggiornata');
    } else {
        dati.id = Date.now();
        righeCarico.push(dati);
        toast('✅ Riga aggiunta');
    }

    aggiornaVistaCarico();
    chiudiRiga();
}

function eliminaRiga(id) {
    if (!confirm('Eliminare questa riga?')) return;
    righeCarico = righeCarico.filter(r => r.id !== id);
    aggiornaVistaCarico();
}

function aggiornaVistaCarico() {
    const container = q('#righeContainer');
    const badge = q('#badge-carico');

    badge.textContent = righeCarico.length;
    badge.classList.toggle('hidden', righeCarico.length === 0);

    if (righeCarico.length === 0) {
        container.innerHTML = '<div class="empty-state"><div class="empty-icon">📭</div>Nessuna riga inserita</div>';
        q('#sumColli').textContent  = '0';
        q('#sumVolume').textContent = '0.000';
        q('#sumPeso').textContent   = '0';
        return;
    }

    const totColli  = righeCarico.reduce((s,r) => s + r.quantita, 0);
    const totVolume = righeCarico.reduce((s,r) => s + r.volume * r.quantita, 0);
    const totPeso   = righeCarico.reduce((s,r) => s + r.peso, 0);

    q('#sumColli').textContent  = totColli;
    q('#sumVolume').textContent = fmtIt(totVolume, 3);
    q('#sumPeso').textContent   = fmtIt(totPeso, 1);

    container.innerHTML = '';
    righeCarico.forEach((r, idx) => {
        const div = document.createElement('div');
        div.className = 'row-item';
        div.innerHTML = `
            <div class="row-num">${idx + 1}</div>
            <div class="row-info">
                <div class="row-title">${r.imballo} &times; ${r.quantita}</div>
                <div class="row-sub">
                    ${r.altezza}&times;${r.larghezza}&times;${r.profondita} cm
                    &nbsp;|&nbsp; ${(r.volume * r.quantita).toFixed(3)} m³
                    &nbsp;|&nbsp; ${r.peso} kg
                </div>
                ${r.note ? `<div class="row-note">📝 ${r.note}</div>` : ''}
            </div>
            <div class="row-actions"></div>`;

        const actions = div.querySelector('.row-actions');

        // [MODIFICA] bottone modifica
        const btnEdit = document.createElement('button');
        btnEdit.className = 'btn-edit-row';
        btnEdit.textContent = '✎';
        btnEdit.title = 'Modifica';
        btnEdit.addEventListener('click', e => { e.stopPropagation(); apriRiga(r); });

        const btnDel = document.createElement('button');
        btnDel.className = 'btn-del-row';
        btnDel.textContent = '✕';
        btnDel.addEventListener('click', e => { e.stopPropagation(); eliminaRiga(r.id); });

        actions.appendChild(btnEdit);
        actions.appendChild(btnDel);
        container.appendChild(div);
    });
}

/* ================================================================
   SPLITTA PESO DA ODP
   mode: 'auto'   = silenzioso, alla conferma
         'manual' = bottone utente, mostra sempre pop-up
================================================================ */

// Distribuisce pesoDaSplittare proporzionalmente al volume sulle righe passate
function _distribuisci(righe, pesoDaSplittare) {
    const volTot = righe.reduce((s, r) => s + r.volume * r.quantita, 0);
    righe.forEach(r => {
        const idx = righeCarico.findIndex(x => x.id === r.id);
        if (idx === -1) return;
        if (volTot === 0) {
            righeCarico[idx].peso = Math.round((pesoDaSplittare / righe.length) * 10) / 10;
        } else {
            righeCarico[idx].peso = Math.round((r.volume * r.quantita / volTot) * pesoDaSplittare * 10) / 10;
        }
    });
}

function splittaPeso(mode) {
    // Usa sempre il totale ODP intero — le righe con peso>0 vengono ignorate
    const totPesoODP     = odps.reduce((s, o) => s + (o.peso || 0), 0);
    const righeSenzaPeso = righeCarico.filter(r => r.peso === 0);

    if (totPesoODP <= 0) {
        if (mode === 'manual') toast('\u26a0\ufe0f Nessun peso inserito negli ODP');
        return false;
    }
    if (!righeCarico.length) {
        if (mode === 'manual') toast('\u26a0\ufe0f Nessuna riga di carico inserita');
        return false;
    }
    if (!righeSenzaPeso.length) {
        if (mode === 'manual') toast('\u2139\ufe0f Tutte le righe hanno gi\u00e0 un peso assegnato');
        return false;
    }

    // AUTOMATICO (alla conferma): silenzioso
    if (mode === 'auto') {
        _distribuisci(righeSenzaPeso, totPesoODP);
        aggiornaVistaCarico();
        return true;
    }

    // MANUALE: se righe miste chiedi, se tutte a 0 fai direttamente
    const righeCon = righeCarico.filter(r => r.peso > 0);

    if (righeCon.length > 0) {
        // Righe miste → pop-up di conferma
        const msg = `Distribuisci ${fmtIt(totPesoODP,1)} kg (totale ODP) sulle ${righeSenzaPeso.length} righe con peso = 0?\n\n`
                  + `Le ${righeCon.length} righe con peso gi\u00e0 impostato NON vengono modificate.`;
        if (!confirm(msg)) return false;
    }
    // Tutte a 0 → nessuna domanda, fai direttamente

    _distribuisci(righeSenzaPeso, totPesoODP);
    aggiornaVistaCarico();
    toast(`\u2696\ufe0f ${fmtIt(totPesoODP,1)} kg distribuiti su ${righeSenzaPeso.length} righe`);
    return true;
}

/* ================================================================
   MODAL ODP
================================================================ */
function apriODP() {
    q('#m-odp-input').value = '';
    q('#m-odp-peso').value  = '';
    q('#modalODPHeader').textContent = 'Gestione ODP';
    q('#btn-odp-add').textContent = '＋ AGGIUNGI';
    renderODPModal();
    q('#modalODP').classList.add('show');
    setTimeout(() => q('#m-odp-input').focus(), 320);
}

function chiudiODP() {
    q('#modalODP').classList.remove('show');
    aggiornaVistaODP();
}

function aggiungiODP() {
    const rawNum  = q('#m-odp-input').value.trim();
    const rawPeso = q('#m-odp-peso').value.trim();
    if (!rawNum) { toast('⚠️ Inserisci il numero ODP'); return; }

    // Split numeri su qualsiasi separatore (spazio, tab, virgola, punto e virgola, newline)
    const numeri = rawNum.split(/[\s\t\n\r;,]+/).map(v => v.trim()).filter(v => v);

    // Split pesi sullo stesso separatore — accetta sia punto che virgola decimale
    const pesi = rawPeso
        ? rawPeso.split(/[\s\t\n\r;,]+/)
            .map(v => parseFloat(v.replace(',', '.')))
            .filter(v => !isNaN(v) && v >= 0)
        : [];

    // Funzione per ottenere il peso per posizione i:
    // - se pesi ha un solo valore → usato per tutti
    // - se pesi ha tanti valori quanto numeri → abbinamento posizionale
    // - altrimenti → 0
    const getPeso = i => {
        if (pesi.length === 0)       return 0;
        if (pesi.length === 1)       return pesi[0];
        return pesi[i] !== undefined ? pesi[i] : 0;
    };

    let aggiunti = 0, duplicati = 0;
    numeri.forEach((num, i) => {
        if (odps.find(o => o.numero === num)) {
            duplicati++;
        } else {
            odps.push({ id: Date.now() + Math.random(), numero: num, peso: getPeso(i) });
            aggiunti++;
        }
    });

    q('#m-odp-input').value = '';
    q('#m-odp-peso').value  = '';
    renderODPModal();
    q('#m-odp-input').focus();

    if (duplicati > 0 && aggiunti === 0)
        toast(`⚠️ Tutti gli ODP erano già presenti!`);
    else if (duplicati > 0)
        toast(`✅ ${aggiunti} aggiunt${aggiunti>1?'i':'o'}, ${duplicati} già present${duplicati>1?'i':'e'}`);
    else if (aggiunti > 1)
        toast(`✅ ${aggiunti} ODP aggiunti`);
    else
        toast(`✅ ODP aggiunto`);
}

function modificaODPModal(odp) {
    q('#m-odp-input').value = odp.numero;
    q('#m-odp-peso').value  = odp.peso > 0 ? odp.peso : '';
    // rimuovo e sostituisco con un id temporaneo per evitare duplicato
    odps = odps.filter(o => o.id !== odp.id);
    q('#m-odp-input').focus();
    renderODPModal();
}

function eliminaODPModal(id) {
    odps = odps.filter(o => o.id !== id);
    renderODPModal();
}

function renderODPModal() {
    const el = q('#odpListModal');
    q('#odp-count-modal').textContent = odps.length;

    if (!odps.length) {
        el.innerHTML = '<div style="padding:16px; text-align:center; color:#c7c7cc; font-size:14px;">Nessun ODP aggiunto</div>';
        return;
    }
    el.innerHTML = '';
    odps.forEach((odp, i) => {
        const div = document.createElement('div');
        div.className = 'odp-list-modal-item';

        const info = document.createElement('div');
        info.className = 'odp-item-info';
        info.innerHTML = `
            <span><span style="color:#8e8e93;font-size:12px;">#${i+1}&nbsp;</span><strong>${odp.numero}</strong></span>
            ${odp.peso > 0
                ? `<span class="odp-item-peso">⚖️ ${fmtIt(odp.peso,1)} kg</span>`
                : `<span style="font-size:11px;color:#c7c7cc;">peso non impostato</span>`}`;

        const acts = document.createElement('div');
        acts.className = 'odp-item-actions';

        const btnEdit = document.createElement('button');
        btnEdit.className = 'btn-edit-odp';
        btnEdit.textContent = '✎';
        btnEdit.addEventListener('click', () => modificaODPModal(odp));

        const btnDel = document.createElement('button');
        btnDel.className = 'btn-del-row';
        btnDel.textContent = '✕';
        btnDel.addEventListener('click', () => eliminaODPModal(odp.id));

        acts.appendChild(btnEdit);
        acts.appendChild(btnDel);
        div.appendChild(info);
        div.appendChild(acts);
        el.appendChild(div);
    });
}

function aggiornaVistaODP() {
    const container = q('#odpContainer');
    const badge = q('#badge-odp');

    badge.textContent = odps.length;
    badge.classList.toggle('hidden', odps.length === 0);

    if (!odps.length) {
        container.innerHTML = '<div class="empty-state"><div class="empty-icon">📂</div>Nessun ODP inserito</div>';
        return;
    }
    container.innerHTML = '';
    odps.forEach((odp, i) => {
        const div = document.createElement('div');
        div.className = 'odp-item';

        const sp = document.createElement('span');
        sp.innerHTML = `<span class="odp-number">${odp.numero}</span><span class="odp-idx">#${i+1}</span>`
            + (odp.peso > 0 ? `<span class="odp-peso-badge">⚖️ ${fmtIt(odp.peso,1)} kg</span>` : '');

        const acts = document.createElement('div');
        acts.style.cssText = 'display:flex;gap:6px;';

        // Bottone stampa etichetta ODP 10x5
        const btnPrint = document.createElement('button');
        btnPrint.className = 'btn-print-odp';
        btnPrint.textContent = '🏷️ Stampa';
        btnPrint.title = 'Stampa etichetta ODP';
        btnPrint.addEventListener('click', () => stampaEtichetteODP(odp));

        const btnEdit = document.createElement('button');
        btnEdit.className = 'btn-edit-odp';
        btnEdit.textContent = '✎';
        btnEdit.addEventListener('click', () => {
            apriODP();
            setTimeout(() => {
                q('#m-odp-input').value = odp.numero;
                q('#m-odp-peso').value = odp.peso > 0 ? odp.peso : '';
                odps = odps.filter(o => o.id !== odp.id);
                renderODPModal();
            }, 50);
        });

        const btnDel = document.createElement('button');
        btnDel.className = 'btn-del-row';
        btnDel.textContent = '✕';
        btnDel.addEventListener('click', () => {
            if (!confirm('Eliminare questo ODP?')) return;
            odps = odps.filter(o => o.id !== odp.id);
            aggiornaVistaODP();
        });

        acts.appendChild(btnPrint);
        acts.appendChild(btnEdit);
        acts.appendChild(btnDel);
        div.appendChild(sp);
        div.appendChild(acts);
        container.appendChild(div);
    });
}

/* ================================================================
   TOAST
================================================================ */
function toast(msg, ms = 2200) {
    const t = document.createElement('div');
    t.className = 'vdc-toast';
    t.textContent = msg;
    document.body.appendChild(t);
    setTimeout(() => t.remove(), ms);
}

    /* ================================================================
   STAMPA ETICHETTE COLLI — 10×10 cm, una per ogni collo fisico
================================================================ */
function stampaEtichette() {
    if (!righeCarico.length) {
        toast('⚠️ Nessuna riga di carico inserita!');
        switchTab('carico');
        return;
    }

    const commessa  = q('#vdc-commessa').value  || '—';
    const destino   = (q('#vdc-destino').value  || '').trim() || '—';
    const tipoSped  = q('#vdc-tipo-spedizione').value || '—';
    const bp        = q('#vdc-bp').value || '—';
    const data      = q('#vdc-data').value;
    const dataFmt   = data ? data.split('-').reverse().join('/') : '—';
    const plant     = q('#vdc-plant').value || '—';
    const logoUrl   = 'https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/logo%20ats.jpg';

    // Espandi ogni riga in N colli fisici
    const colli = [];
    righeCarico.forEach(r => {
        const pesoUnit = r.quantita > 0 ? (r.peso / r.quantita) : 0;
        for (let i = 0; i < r.quantita; i++) {
            colli.push({ imballo: r.imballo, peso: pesoUnit, volume: r.volume, note: r.note || '' });
        }
    });

    const totColli = colli.length;
    const odpStr   = odps.length ? odps.map(o => o.numero).join(' ; ') : '—';

    let labelsHtml = '';
    colli.forEach((c, i) => {
        const pesoStr   = c.peso > 0   ? c.peso.toFixed(1).replace('.', ',') + ' kg'   : '—';
        const volumeStr = c.volume > 0 ? c.volume.toFixed(4).replace('.', ',') + ' m³' : '—';
        labelsHtml += `
        <div class="label">
            <div class="label-header">
                <img src="${logoUrl}" class="label-logo" alt="ATS">
                <div class="label-brand">
                    <div class="label-company">ATS GRUPPO</div>
                    <div class="label-sub">Verbale di Carico Merce</div>
                </div>
                <div class="label-date">${dataFmt}</div>
            </div>
            <div class="label-body">
               <div class="label-row">
             <span class="lbl">Commessa</span>
            <span style="font-size:18pt;color:Black;font-weight:900;flex:1;line-height:1.3;word-break:break-word;">${commessa}</span>
               </div>
               <div class="label-row">
                <span class="lbl">Destino</span>
                <span style="font-size:20pt;color:Black;font-weight:900;flex:1;line-height:1.3;word-break:break-word;">${destino}</span>
               </div>
                <div class="label-row">
                    <span class="lbl">Imballo</span>
                    <span class="val">${c.imballo} <span class="val-secondary">&nbsp;|&nbsp;${pesoStr}&nbsp;|&nbsp;${volumeStr}</span></span>
                </div>
                <div class="label-row">
                    <span class="lbl">ODP</span>
                    <span class="val val-odp" style="font-size:10pt;">${odpStr}</span>
                </div>
                ${c.note ? `<div class="label-row"><span class="lbl">Note</span><span class="val val-note">${c.note}</span></div>` : ''}
            </div>
            <div class="label-footer">
                <div class="footer-left">
                    <div class="footer-plant">PLANT : ${plant}</div>
                    <span class="val">SPEDIZIONE : ${tipoSped}</span>
                </div>
                <div class="collo-num">
                    <span class="collo-cur">${i + 1}</span>
                    <span class="collo-sep">/</span>
                    <span class="collo-tot">${totColli}</span>
                </div>
            </div>
        </div>`;
    });

    const html = buildLabelPage({
        titolo: `🏷️ ${totColli} etichett${totColli===1?'a':'e'} — ${commessa} → ${destino}`,
        size: '10cm 10cm',
        headerColor: '#1e3a5f',
        labelsHtml,
        extraCSS: `
.label { width:10cm; height:10cm; background:white; border:2px solid #1e3a5f; border-radius:6px; display:flex; flex-direction:column; overflow:hidden; }
.label-header { background:linear-gradient(135deg,#1e3a5f 0%,#2d5986 100%); padding:5px 8px; display:flex; align-items:center; gap:8px; flex-shrink:0; min-height:1.4cm; }
.label-logo { height:26px; width:auto; object-fit:contain; background:white; border-radius:3px; padding:2px 4px; flex-shrink:0; }
.label-brand { flex:1; display:flex; flex-direction:column; }
.label-company { color:Black; font-size:11pt; font-weight:900; letter-spacing:1px; line-height:1; }
.label-sub { color:Black; font-size:6.5pt; margin-top:2px; }
.label-date { color:Black; font-size:8pt; font-weight:700; flex-shrink:0; }
.label-body { flex:1; padding:5px 8px 3px; display:flex; flex-direction:column; overflow:hidden; }
.label-row { display:flex; align-items:flex-start; padding:4px 0; border-bottom:0.5px solid Black; gap:5px; }
.label-row:last-child { border-bottom:none; }
.lbl { font-size:8pt; color:Black; text-transform:uppercase; font-weight:700; min-width:58px; flex-shrink:0; padding-top:1px; }
.val-big { font-size:14pt; color:Black; font-weight:900; }
.val-secondary { font-size:7pt; color:Black; font-weight:600; }
.val-odp { font-size:7pt; color:Black; word-break:break-all; font-weight:600; }
.val-note { font-size:7pt; color:Black; font-style:italic; }
.label-footer {padding:4px 10px; display:flex; align-items:center; justify-content:space-between; flex-shrink:0; min-height:1.6cm; }
.footer-left { display:flex; flex-direction:column; gap:2px; }
.footer-plant { color:Black; font-size:8pt; font-weight:600; }
.val { font-size:8pt; font-weight:700; color:Black; flex:1; line-height:1.3; word-break:break-word; }
.collo-num { display:flex; align-items:baseline; gap:1px; line-height:1; }
.collo-cur { font-size:36pt; font-weight:900; color:Black; line-height:1; }
.collo-sep { font-size:22pt; font-weight:700; color:Black; margin:0 1px; }
.collo-tot { font-size:22pt; font-weight:700; color:Black; line-height:1; }`
    });

    apriFinestra(html);
}

/* ================================================================
   STAMPA ETICHETTA RIEPILOGO SPEDIZIONE — A4, singola
================================================================ */
function stampaEtichettaRiepilogo() {
    const commessa  = q('#vdc-commessa').value  || '—';
    const destino   = (q('#vdc-destino').value  || '').trim() || '—';
    const tipoSped  = q('#vdc-tipo-spedizione').value || '—';
    const bp        = q('#vdc-bp').value || '—';
    const data      = q('#vdc-data').value;
    const dataFmt   = data ? data.split('-').reverse().join('/') : '—';
    const plant     = q('#vdc-plant').value || '—';
    const note      = q('#vdc-note').value || '';
    const logoUrl   = 'https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/logo%20ats.jpg';

    const totColli  = righeCarico.reduce((s,r) => s + r.quantita, 0);
    const totVolume = righeCarico.reduce((s,r) => s + r.volume * r.quantita, 0);
    const totPeso   = righeCarico.reduce((s,r) => s + r.peso, 0);
    const odpStr    = odps.length ? odps.map(o => o.numero).join(' · ') : '—';

    /* --- TABELLA RIGHE CARICO --- */
    let righeRows = '';
    righeCarico.forEach((r, i) => {
        const volTot = (r.volume * r.quantita).toFixed(4).replace('.',',');
        const pesoStr = r.peso.toFixed(1).replace('.',',');
        righeRows += `
        <tr>
            <td style="text-align:center;">${i + 1}</td>
            <td>${r.imballo}</td>
            <td style="text-align:center;">${r.quantita}</td>
            <td style="text-align:center;">${r.altezza} × ${r.larghezza} × ${r.profondita}</td>
            <td style="text-align:right;">${volTot}</td>
            <td style="text-align:right;">${pesoStr}</td>
            <td>${r.note || ''}</td>
        </tr>`;
    });
    if (!righeRows) {
        righeRows = `<tr><td colspan="7" style="text-align:center;color:#aaa;font-style:italic;">Nessuna riga inserita</td></tr>`;
    }

    /* --- TABELLA ODP --- */
    let odpRows = '';
    odps.forEach((o, i) => {
        odpRows += `
        <tr>
            <td style="text-align:center;">${i + 1}</td>
            <td style="font-weight:700;">${o.numero}</td>
            <td style="text-align:right;">${o.peso > 0 ? o.peso.toFixed(1).replace('.',',') + ' kg' : '—'}</td>
        </tr>`;
    });
    if (!odpRows) {
        odpRows = `<tr><td colspan="3" style="text-align:center;color:#aaa;font-style:italic;">Nessun ODP inserito</td></tr>`;
    }

    const html = `<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8">
<title>Riepilogo Spedizione – ${commessa} – ${dataFmt}</title>
<style>
* { margin:0; padding:0; box-sizing:border-box; }
body {
    font-family: Arial, Helvetica, sans-serif;
    font-size: 10pt;
    color: #1c1c1e;
    background: #e8e8e8;
}

/* ---- PRINT BAR (solo schermo) ---- */
@media screen {
    body { padding: 24px; }
    .print-bar {
        position: sticky; top: 0; z-index: 99;
        background: #1e3a5f;
        padding: 12px 20px;
        display: flex; align-items: center; justify-content: space-between;
        border-radius: 10px; margin-bottom: 20px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.25);
    }
    .print-info { color: white; font-size: 14px; font-weight: 700; }
    .btn-print {
        padding: 10px 28px;
        background: #34c759; color: white;
        border: none; border-radius: 8px;
        font-size: 15px; font-weight: 700; cursor: pointer;
    }
    .page { box-shadow: 0 4px 24px rgba(0,0,0,0.2); }
}

/* ---- PAGINA A4 ---- */
.page {
    width: 21cm;
    min-height: 29.7cm;
    background: white;
    margin: 0 auto;
    padding: 1.2cm 1.4cm 1.2cm;
    display: flex;
    flex-direction: column;
    gap: 14px;
}

/* ---- HEADER ---- */
.doc-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    border-bottom: 3px solid #1e3a5f;
    padding-bottom: 12px;
}
.header-left { display: flex; align-items: center; gap: 14px; }
.header-logo { height: 48px; width: auto; object-fit: contain; }
.header-brand-name {
    font-size: 18pt; font-weight: 900;
    color: #1e3a5f; letter-spacing: 1px; line-height: 1;
}
.header-brand-sub { font-size: 8pt; color: #666; margin-top: 3px; }
.header-right { text-align: right; }
.doc-title {
    font-size: 15pt; font-weight: 900;
    color: #1e3a5f; line-height: 1.1;
}
.doc-subtitle { font-size: 8.5pt; color: #666; margin-top: 4px; }

/* ---- SEZIONE INFO ---- */
.info-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
}
.info-box {
    border: 1px solid #dde3f0;
    border-radius: 6px;
    overflow: hidden;
}
.info-box-title {
    background: #1e3a5f;
    color: white;
    font-size: 7.5pt;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    padding: 4px 10px;
}
.info-box-body { padding: 8px 10px; }
.info-row {
    display: flex; justify-content: space-between;
    align-items: baseline;
    border-bottom: 0.5px solid #eee;
    padding: 3px 0;
    font-size: 9pt;
}
.info-row:last-child { border-bottom: none; }
.info-lbl { color: #666; min-width: 90px; flex-shrink: 0; }
.info-val { font-weight: 700; color: #1c1c1e; text-align: right; word-break: break-word; }
.info-val-big {
    font-size: 13pt; font-weight: 900;
    color: #1e3a5f; word-break: break-word;
}

/* ---- TOTALI BAR ---- */
.totali-bar {
    background: #1e3a5f;
    border-radius: 8px;
    display: flex;
    justify-content: space-around;
    padding: 14px 20px;
    gap: 10px;
}
.tot-item { text-align: center; }
.tot-val {
    font-size: 22pt; font-weight: 900;
    color: white; line-height: 1;
}
.tot-lbl {
    font-size: 7.5pt; color: rgba(255,255,255,0.75);
    text-transform: uppercase; letter-spacing: 0.5px;
    margin-top: 3px;
}

/* ---- SEZIONE TITOLO ---- */
.section-title {
    font-size: 8.5pt; font-weight: 700;
    text-transform: uppercase; letter-spacing: 0.5px;
    color: #1e3a5f;
    border-left: 3px solid #1e3a5f;
    padding-left: 8px;
    margin-bottom: 6px;
}

/* ---- TABELLE ---- */
table {
    width: 100%;
    border-collapse: collapse;
    font-size: 9pt;
}
thead tr {
    background: #1e3a5f;
    color: white;
}
thead th {
    padding: 6px 8px;
    font-weight: 700;
    font-size: 8pt;
    text-transform: uppercase;
    letter-spacing: 0.3px;
    text-align: left;
}
tbody tr { border-bottom: 0.5px solid #e8e8e8; }
tbody tr:last-child { border-bottom: none; }
tbody tr:nth-child(even) { background: #f7f9ff; }
tbody td { padding: 6px 8px; vertical-align: middle; }

/* ---- NOTE ---- */
.note-box {
    border: 1px solid #dde3f0;
    border-radius: 6px;
    padding: 8px 12px;
    font-size: 9pt;
    color: #444;
    font-style: italic;
    background: #fafbff;
}

/* ---- FIRMA ---- */
.firma-grid {
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    gap: 16px;
    margin-top: auto;
    padding-top: 10px;
}
.firma-box {
    border-top: 1.5px solid #1e3a5f;
    padding-top: 6px;
    font-size: 8pt;
    color: #666;
    text-align: center;
}

/* ---- FOOTER ---- */
.doc-footer {
    border-top: 1px solid #dde3f0;
    padding-top: 6px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 7.5pt;
    color: #999;
}

/* ---- STAMPA ---- */
@media print {
    body { background: white; padding: 0; }
    .print-bar { display: none !important; }
    .page {
        width: 100%; min-height: 100vh;
        box-shadow: none;
        padding: 0.8cm 1cm;
        margin: 0;
    }
    @page { size: A4 portrait; margin: 0; }
    thead { display: table-header-group; }
    tr { page-break-inside: avoid; }
}
</style></head><body>

<div class="print-bar">
    <div class="print-info">📋 Riepilogo Spedizione — ${commessa} → ${destino} — ${dataFmt}</div>
    <button class="btn-print" onclick="window.print()">🖨️ STAMPA</button>
</div>

<div class="page">

    <!-- HEADER -->
    <div class="doc-header">
        <div class="header-left">
            <img src="${logoUrl}" class="header-logo" alt="ATS">
            <div>
                <div class="header-brand-name">ATS GRUPPO</div>
                <div class="header-brand-sub">Magazzino ${PROFILO.magazzino} — Verbale di Carico Merce</div>
            </div>
        </div>
        <div class="header-right">
            <div class="doc-title">Riepilogo Spedizione</div>
            <div class="doc-subtitle">Data: ${dataFmt} &nbsp;|&nbsp; Plant: ${plant}</div>
        </div>
    </div>

    <!-- INFO GRID -->
    <div class="info-grid">
        <div class="info-box">
            <div class="info-box-title">Dati Spedizione</div>
            <div class="info-box-body">
                <div class="info-row">
                    <span class="info-lbl">Business Partner</span>
                    <span class="info-val">${bp}</span>
                </div>
                <div class="info-row">
                    <span class="info-lbl">Tipo Spedizione</span>
                    <span class="info-val">${tipoSped}</span>
                </div>
                <div class="info-row">
                    <span class="info-lbl">Data</span>
                    <span class="info-val">${dataFmt}</span>
                </div>
                <div class="info-row">
                    <span class="info-lbl">Plant</span>
                    <span class="info-val">${plant}</span>
                </div>
            </div>
        </div>
        <div class="info-box">
            <div class="info-box-title">Commessa &amp; Destinazione</div>
            <div class="info-box-body">
                <div class="info-row">
                    <span class="info-lbl">Commessa</span>
                    <span class="info-val">${commessa}</span>
                </div>
                <div class="info-row" style="align-items:flex-start;">
                    <span class="info-lbl">Destino</span>
                    <span class="info-val-big">${destino}</span>
                </div>
                <div class="info-row">
                    <span class="info-lbl">N° ODP</span>
                    <span class="info-val">${odps.length}</span>
                </div>
            </div>
        </div>
    </div>

    <!-- TOTALI -->
    <div class="totali-bar">
        <div class="tot-item">
            <div class="tot-val">${totColli}</div>
            <div class="tot-lbl">Colli Totali</div>
        </div>
        <div class="tot-item">
            <div class="tot-val">${totVolume.toFixed(3).replace('.',',')} m³</div>
            <div class="tot-lbl">Volume Totale</div>
        </div>
        <div class="tot-item">
            <div class="tot-val">${totPeso.toFixed(1).replace('.',',')} kg</div>
            <div class="tot-lbl">Peso Totale</div>
        </div>
        <div class="tot-item">
            <div class="tot-val">${odps.length}</div>
            <div class="tot-lbl">ODP</div>
        </div>
    </div>

    <!-- DETTAGLIO CARICO -->
    <div>
        <div class="section-title">Dettaglio Righe di Carico</div>
        <table>
            <thead>
                <tr>
                    <th style="width:30px;">#</th>
                    <th>Imballo</th>
                    <th style="text-align:center;">Qtà</th>
                    <th style="text-align:center;">Dim. (cm) L×P×H</th>
                    <th style="text-align:right;">Volume Tot. (m³)</th>
                    <th style="text-align:right;">Peso Tot. (kg)</th>
                    <th>Note</th>
                </tr>
            </thead>
            <tbody>${righeRows}</tbody>
        </table>
    </div>

    <!-- ODP -->
    <div>
        <div class="section-title">Elenco ODP</div>
        <table>
            <thead>
                <tr>
                    <th style="width:30px;">#</th>
                    <th>Numero ODP</th>
                    <th style="text-align:right;">Peso ODP (kg)</th>
                </tr>
            </thead>
            <tbody>${odpRows}</tbody>
        </table>
    </div>

    ${note ? `
    <!-- NOTE -->
    <div>
        <div class="section-title">Note Generali</div>
        <div class="note-box">${note}</div>
    </div>` : ''}

    <!-- FIRME -->
    <div class="firma-grid">
        <div class="firma-box">Compilato da</div>
        <div class="firma-box">Verificato da</div>
        <div class="firma-box">Autista / Vettore</div>
    </div>

    <!-- FOOTER -->
    <div class="doc-footer">
        <span>ATS Gruppo — Magazzino ${PROFILO.magazzino}</span>
        <span>Commessa: ${commessa} | Destino: ${destino}</span>
        <span>Generato il ${dataFmt}</span>
    </div>

</div>
</body></html>`;

    apriFinestra(html);
}

/* ================================================================
   STAMPA ETICHETTE ODP — 10×5 cm, N etichette per N colli
================================================================ */
function stampaEtichetteODP(odp) {
    const destino   = (q('#vdc-destino').value || '').trim() || '—';
    const data      = q('#vdc-data').value;
    const dataFmt   = data ? data.split('-').reverse().join('/') : '—';
    const commessa  = q('#vdc-commessa').value || '—';
    const logoUrl   = 'https://raw.githubusercontent.com/Daniele1995-design/WebAppSap/refs/heads/main/logo%20ats.jpg';

    const nColliStr = window.prompt(`ODP: ${odp.numero}\nQuanti colli ha questo ODP?`, '1');
    if (nColliStr === null) return;
    const nColli = parseInt(nColliStr);
    if (isNaN(nColli) || nColli < 1) { toast('⚠️ Numero colli non valido'); return; }

    let labelsHtml = '';
    for (let i = 1; i <= nColli; i++) {
        labelsHtml += `
        <div class="label">
            <div class="label-header">
                <img src="${logoUrl}" class="label-logo" alt="ATS">
                <div class="label-brand">
                    <div class="label-company">ATS GRUPPO</div>
                    <div class="label-sub">${commessa}</div>
                </div>
                <div class="label-date">${dataFmt}</div>
            </div>
           <div class="label-body">
           <div class="odp-big">${odp.numero}</div>
           <div class="destino-label">Destino</div>
           <div class="destino-line">${destino}</div>
           </div>
            <div class="label-footer">
                <div class="footer-collo">
                    Collo <span class="collo-cur">${i}</span>/<span class="collo-tot">${nColli}</span>
                </div>
                ${odp.peso > 0 ? `<div class="footer-peso">⚖️ ${odp.peso.toFixed(1).replace('.',',')} kg</div>` : ''}
            </div>
        </div>`;
    }

    const html = buildLabelPage({
        titolo: `🏷️ ODP ${odp.numero} — ${nColli} etichett${nColli===1?'a':'e'} → ${destino}`,
        size: '10cm 5cm',
        headerColor: '#5856d6',
        labelsHtml,
        extraCSS: `
.label { width:10cm; height:5cm; background:white; border:2px solid #1e3a5f; border-radius:6px; display:flex; flex-direction:column; overflow:hidden; }
.label-header { background:linear-gradient(135deg,#1e3a5f 0%,#2d5986 100%); padding:4px 8px; display:flex; align-items:center; gap:8px; flex-shrink:0; min-height:1cm; }
.label-logo { height:20px; width:auto; object-fit:contain; background:white; border-radius:3px; padding:2px 4px; flex-shrink:0; }
.label-brand { flex:1; }
.label-company { color:Black; font-size:9pt; font-weight:900; letter-spacing:1px; line-height:1; }
.label-sub { color:Black; font-size:5.5pt; margin-top:1px; }
.label-date { color:Black; font-size:8pt; font-weight:700; flex-shrink:0; }
.label-body { flex:1; display:flex; flex-direction:column; align-items:center; justify-content:center; padding:2px 8px; gap:2px; }
.odp-big { font-size:26pt; font-weight:900; color:Black; letter-spacing:2px; line-height:1; text-align:center; }
.destino-line { font-size:18pt; color:Black; font-weight:900; text-align:center; line-height:1.1; width:100%; word-break:break-word; }
.label-footer { background:#1e3a5f; padding:4px 12px; display:flex; align-items:center; justify-content:space-between; flex-shrink:0; min-height:0.9cm; }
.footer-collo { color:Black; font-size:10pt; font-weight:700; }
.collo-cur { font-size:18pt; font-weight:900; color:Black; }
.collo-tot { font-size:13pt; font-weight:700; color:Black; }
.footer-peso { color:Black; font-size:9pt; font-weight:700; }
.odp-label { font-size:7pt; color:Black; font-weight:700; text-transform:uppercase; letter-spacing:0.5px; margin-bottom:2px; }
.destino-label { font-size:7pt; color:Black; font-weight:700; text-transform:uppercase; letter-spacing:0.5px; margin-bottom:1px; }`
    });

    apriFinestra(html);
}

/* ================================================================
   HELPER — costruisce la pagina HTML di stampa
================================================================ */
function buildLabelPage({ titolo, size, headerColor, labelsHtml, extraCSS }) {
    return `<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8">
<title>${titolo}</title>
<style>
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:Arial,Helvetica,sans-serif; background:#d0d0d0; }
@media screen {
    body { padding:24px; }
    .label { margin:16px auto; box-shadow:0 4px 18px rgba(0,0,0,0.25); }
    .print-bar { position:sticky; top:0; z-index:99; background:${headerColor}; padding:12px 20px; display:flex; align-items:center; justify-content:space-between; border-radius:10px; margin-bottom:20px; }
    .print-info { color:white; font-size:14px; font-weight:600; }
    .btn-print { padding:10px 28px; background:#34c759; color:white; border:none; border-radius:8px; font-size:15px; font-weight:700; cursor:pointer; }
}
@media print {
    body { background:white; padding:0; }
    .print-bar { display:none !important; }
    .label { page-break-after:always; margin:0 !important; box-shadow:none !important; border-radius:0 !important; }
    .label:last-child { page-break-after:avoid; }
    @page { size:${size}; margin:0; }
}
${extraCSS}
</style></head><body>
<div class="print-bar">
    <div class="print-info">${titolo}</div>
    <button class="btn-print" onclick="window.print()">🖨️ STAMPA</button>
</div>
${labelsHtml}
</body></html>`;
}

/* Helper — apre la finestra di stampa */
function apriFinestra(html) {
    const win = window.open('', '_blank', 'width=820,height=750');
    if (!win) { toast('⚠️ Pop-up bloccato! Consenti i pop-up per questo sito.'); return; }
    win.document.write(html);
    win.document.close();
}

/* ================================================================
   CONFERMA VERBALE
================================================================ */
async function confermaVerbale() {
    const bp      = q('#vdc-bp').value;
    const data    = q('#vdc-data').value;
    const destino = (q('#vdc-destino').value || '').trim();

    if (!bp)   { toast('⚠️ Seleziona il Business Partner'); switchTab('intestazione'); return; }
    if (!data) { toast('⚠️ Inserisci la data del verbale'); switchTab('intestazione'); return; }

    if (!odps.length) {
        toast('⚠️ Inserisci almeno un ODP prima di confermare!');
        switchTab('odp');
        return;
    }

    if (!righeCarico.length && !confirm('Non hai inserito righe di carico. Confermare ugualmente?')) return;

    // [MODIFICA] se ci sono righe con peso=0 e ODP con peso → splitta automaticamente
    const righeSenzaPeso = righeCarico.filter(r => r.peso === 0);
    const totPesoODP = odps.reduce((s, o) => s + (o.peso || 0), 0);
    if (righeSenzaPeso.length > 0 && totPesoODP > 0) {
        splittaPeso('auto'); // silenzioso
    }

    const docNum = generateDocNum();

    const totColli       = righeCarico.reduce((s,r) => s + r.quantita, 0);
    const totVolume      = righeCarico.reduce((s,r) => s + r.volume * r.quantita, 0);
    const totPeso        = righeCarico.reduce((s,r) => s + r.peso, 0);
    const tipoSpedizione = q('#vdc-tipo-spedizione').value || '';

    const riepilogo = `Sei sicuro di voler confermare il verbale?\n\n`
        + `📋 Business Partner: ${bp}\n`
        + `📅 Data: ${data.split('-').reverse().join('/')}\n`
        + `📦 Commessa: ${q('#vdc-commessa').value || '—'}\n`
        + `📍 Destino: ${destino || '—'}\n`
        + `🚚 Tipo Spedizione: ${tipoSpedizione || '—'}\n`
        + `🔢 ODP inseriti: ${odps.length}\n`
        + `🗳️ Colli: ${totColli} | Volume: ${totVolume.toFixed(3).replace('.',',')} m³ | Peso: ${totPeso.toFixed(1).replace('.',',')} kg`;

    if (!confirm(riepilogo)) return;

    const btnEl = q('#vdc-conferma');
    btnEl.disabled = true;
    btnEl.textContent = '⏳ Elaborazione...';

    try {
        const dataFmt   = data.split('-').reverse().join('/');
        const commessa  = q('#vdc-commessa').value || '';
        const plant     = q('#vdc-plant').value || '';
        const note      = q('#vdc-note').value || '';
        const dataExcel = data.replace(/-/g, '');

        const wb = XLSX.utils.book_new();

        /* --- SHEET 1: INTESTAZIONE --- */
        const codeBP  = bp.split('–')[0].trim();
        const namesBP = bp.split('–')[1].trim();

        const hdrInt  = ['DocNum','U_CodeBP','U_NameBP','U_AWB','U_Data','U_Plant','U_TipoSpedizione','U_Commessa','U_Destino','U_Note','U_TotColli','U_VolumeTot','U_PesoTot'];
        const hdrInt2 = ['DocNum','Code_BP','Business_Partner','AWB','Data','Plant','Tipo_Spedizione','Commessa','Destino','Note','Totale_Colli','Volume_Totale_MC','Peso_Totale_Kg'];
        const rowInt  = [docNum, codeBP, namesBP, '', dataExcel, plant, tipoSpedizione, commessa, destino, note, totColli, totVolume.toFixed(3).replace('.',','), totPeso.toFixed(1).replace('.',',')];

        const ws1 = XLSX.utils.aoa_to_sheet([hdrInt, hdrInt2, rowInt]);
        ws1['!cols'] = [5,10,28,12,12,8,18,30,30,12,18,16].map(w => ({wch:w}));
        ws1['!rows'] = [{ hidden: true }, {}, {}];
        XLSX.utils.book_append_sheet(wb, ws1, 'Intestazione');

        /* --- SHEET 2: DETTAGLI CARICO --- */
        const hdrCar  = ['DocNum','LineNum','U_TipoImballo','U_Qta','U_Altezza','U_Larghezza','U_Profondita','U_VolumeU','U_VolumeTotR','U_TotPesoR','U_NoteR'];
        const hdrCar2 = ['DocNum','LineNum','Imballo','Quantity','Altezza_Cm','Larghezza_Cm','Profondita_Cm','Volume_Unitario_Mc','Volume_Totale_Riga_Mc','Peso_Totale_Riga_Kg','Note'];
        const rowsCar = righeCarico.map((r,i) => [
            docNum, i, r.imballo, r.quantita,
            r.altezza, r.larghezza, r.profondita,
            r.volume.toFixed(4).replace('.',','),
            (r.volume * r.quantita).toFixed(4).replace('.',','),
            r.peso.toFixed(1).replace('.',','),
            r.note || ''
        ]);
        const ws2 = XLSX.utils.aoa_to_sheet([hdrCar, hdrCar2, ...rowsCar]);
        ws2['!cols'] = [5,22,10,14,14,14,20,22,20,30].map(w => ({wch:w}));
        ws2['!rows'] = [{ hidden: true }, {}, ...rowsCar.map(() => ({}))];
        XLSX.utils.book_append_sheet(wb, ws2, 'Dettagli Carico');

        /* --- SHEET 3: ODP — [MODIFICA] aggiunta colonna Peso --- */
        const hdrODP  = ['DocNum','LineNum','U_ODP','U_PesoODP'];
        const hdrODP2 = ['DocNum','LineNum','Numero_ODP','Peso_ODP_Kg'];
        const rowsODP = odps.map((o,i) => [
            docNum, i, o.numero,
            (o.peso || 0).toFixed(1).replace('.',',')
        ]);
        const ws3 = XLSX.utils.aoa_to_sheet([hdrODP, hdrODP2, ...rowsODP]);
        ws3['!cols'] = [{wch:5},{wch:8},{wch:25},{wch:14}];
        ws3['!rows'] = [{ hidden: true }, {}, ...rowsODP.map(() => ({}))];
        XLSX.utils.book_append_sheet(wb, ws3, 'Dettagli ODP');

        /* --- NOME FILE --- */
        const commessaShort = commessa ? commessa.replace(/[^a-zA-Z0-9\-]/g,'_') : 'NoCommessa';
        const destShort     = destino  ? destino.substring(0,25).replace(/[^a-zA-Z0-9]/g,'_') : 'NoDestino';
        const dataStr       = data.replace(/-/g,'');
        const fileName      = `VDC_${commessaShort}_${destShort}_${dataStr}.xlsx`;

        XLSX.writeFile(wb, fileName);

        /* --- INVIO GAS --- */
        const wbArr  = XLSX.write(wb, { bookType:'xlsx', type:'array' });
        const base64 = btoa(String.fromCharCode(...new Uint8Array(wbArr)));

        const soggetto = `Verbale di Carico – ${destino || commessa} –${commessa} – ${dataFmt}`;
        const corpo    = `Verbale di Carico del ${dataFmt}\n`
                       + `Business Partner: ${bp}\nDestino: ${destino}\nCommessa: ${commessa}\n\n`
                       + `Colli: ${totColli} | Volume: ${totVolume.toFixed(3).replace('.',',')} m³ | Peso: ${totPeso.toFixed(1).replace('.',',')} kg\n\n`
                       + `File allegato: ${fileName}`;

        GM_xmlhttpRequest({
            method:  'POST',
            url:     GAS_URL,
            headers: { 'Content-Type': 'application/json' },
            data:    JSON.stringify({ fileName, content: base64, emailTo: EMAIL_TO, subject: soggetto, body: corpo }),
            onload:  r => console.log('VDC GAS:', r.responseText.slice(0,100)),
            onerror: e => console.warn('VDC GAS err:', e)
        });

        toast(`✅ Verbale confermato! Email → ${EMAIL_TO}`, 3000);

        setTimeout(() => {
            righeCarico = [];
            odps        = [];
            aggiornaVistaCarico();
            aggiornaVistaODP();
            chiudiOverlay();
        }, 1500);

    } catch(err) {
        alert('❌ Errore durante la conferma: ' + err.message);
    } finally {
        btnEl.disabled = false;
        btnEl.innerHTML = '✅&nbsp; CONFERMA VERBALE DI CARICO';
    }
}

/* ================================================================
   INIETTA BOTTONE NEL MENU GRN
================================================================ */
function injectMenuBtn() {
    if (document.getElementById('VDC-TM')) return true;
    const vds = document.getElementById('VDS');
    if (!vds) return false;

    const li = document.createElement('li');
    li.id = 'VDC-TM';

    const a = document.createElement('a');
    a.href = 'javascript:void(0)';
    a.className = 'item-link item-content';
    a.style.textDecoration = 'none';
    a.innerHTML = `
        <div class="item-media">
            <img src="/Content/GRN/images/audit.png" width="44" onerror="this.style.display='none'">
        </div>
        <div class="item-inner">
            <div class="item-title-row">
                <div class="item-title">Verbale di Carico</div>
            </div>
            <div class="item-subtitle">Inserimento dati carico merce</div>
        </div>`;
    a.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); apriOverlay(); });

    li.appendChild(a);
    vds.parentNode.insertBefore(li, vds);
    return true;
}

/* ================================================================
   BOOTSTRAP
================================================================ */
injectCSS();
buildOverlay();

let n = 0;
const ti = setInterval(() => {
    if (injectMenuBtn() || ++n > 60) clearInterval(ti);
}, 500);

new MutationObserver(injectMenuBtn)
    .observe(document.body, { childList: true, subtree: false });

})();
}
});

/* ================================================================================
   MODULO: Trasferimento: Template Lotti/Seriali   (origine: 6.0)
================================================================================ */
MODULI.push({
id: 'wh-lotti',
nome: 'Trasferimento: Template Lotti/Seriali',
descrizione: 'Articolo, seriale, ubicazione e quantità da Excel o CSV',
pagine: ['http://172.18.20.20/Transfer/Whs/*'],
avvia() {
/* global XLSX */

(function() {
    'use strict';
    const wm = unsafeWindow.wm;
    let dati = [];
    let report = [];

    function delay(ms){ return new Promise(r => setTimeout(r, ms)); }

    async function waitForElement(selector, timeout = 8000) {
        const start = Date.now();
        while(Date.now() - start < timeout) {
            const el = document.querySelector(selector);
            if(el) return el;
            await delay(70);
        }
        return null;
    }

    async function clearKeyboard() {
        const delBtn = await waitForElement(".keypad-delete-button", 2000);
        if (!delBtn) return;
        for(let i=0; i<20; i++) { delBtn.click(); await delay(50); }
    }

    async function writeQuantity(qty) {
        const inputQty = document.querySelector('#lastQty');
        if (!inputQty) {
            console.warn("[writeQuantity] Input #lastQty non trovato!");
            return false;
        }

        let keypad = null;
        for (let i = 0; i < 15; i++) {
            keypad = document.querySelector(".keypad-buttons");
            if (keypad) break;

            if (i === 5 || i === 10) {
                inputQty.click();
                inputQty.focus();
            }

            await delay(100);
        }

        if (!keypad) {
            console.error("[writeQuantity] Keypad non trovato dopo 15 tentativi!");
            return false;
        }

        await clearKeyboard();
        await delay(70);

        for (const digit of qty) {
            const btn = [...document.querySelectorAll(".keypad-button")]
                .find(b => b.textContent.trim() === digit ||
                          b.querySelector(".keypad-button-number")?.textContent === digit);
            if (btn) {
                btn.click();
                await delay(50);
            }
        }

        const okBtn = document.querySelector('.popover-close, a.link.sheet-close');
        if (okBtn) okBtn.click();
        await delay(150);
        return true;
    }

    async function insertUbicazioneWithCheckbox(ubicazione) {
        if (!ubicazione) return;
        const checkbox = document.querySelector('li[class*="pointer"] input[type="checkbox"][name="wm-checkbox-label"]');
        if (checkbox && !checkbox.checked) {
            checkbox.click();
            await delay(70);
        }
        wm.scanG(ubicazione);
        await delay(400);
        if (checkbox && checkbox.checked) {
            checkbox.click();
            await delay(100);
        }
    }

    async function insertData(i) {
        if (i >= dati.length) {
            downloadReport();
            return;
        }

        const r = dati[i];
        let entry = {
            articolo: r.articolo,
            seriale: r.seriale,
            ubicazione: r.ubicazione,
            quantita: r.quantita,
            stato: "OK",
            errore: ""
        };

        try {
            wm.scanG(r.articolo);
            await delay(400);

            let hasKeypad = false;
            for (let t = 0; t < 5; t++) {
                if (document.querySelector(".keypad-buttons")) { hasKeypad = true; break; }
                await delay(100);
            }

            const hasLastBatchNum = document.querySelector("#lastBatchnum")?.textContent.trim().length > 0;

            if (hasKeypad) {
                await writeQuantity(r.quantita);
                await insertUbicazioneWithCheckbox(r.ubicazione);
            } else if (hasLastBatchNum) {
                await insertUbicazioneWithCheckbox(r.ubicazione);
            } else {
                wm.scanG(r.seriale);
                await delay(500);

                hasKeypad = false;
                for (let t = 0; t < 8; t++) {
                    if (document.querySelector(".keypad-buttons")) { hasKeypad = true; break; }
                    await delay(100);
                }

                if (hasKeypad) {
                    await writeQuantity(r.quantita);
                } else {
                    if (r.ubicazionePrelievo) {
                        await insertUbicazioneWithCheckbox(r.ubicazionePrelievo);
                        await delay(400);
                    }
                    await writeQuantity(r.quantita);
                }
                await insertUbicazioneWithCheckbox(r.ubicazione);
            }

        } catch(err) {
            entry.stato = "ERRORE";
            entry.errore = "Eccezione: " + err.message;
            console.error(`[Riga ${i}] Errore:`, err);
        }

        report.push(entry);

        // Pausa di sicurezza tra una riga e l'altra per dare tempo all'UI di resettarsi
        await delay(300);

        // AWAIT qui: aspetta che la riga corrente sia completamente finita prima di passare alla prossima
        await insertData(i + 1);
    }

    // PARSING EXCEL
    function parseExcel(arrayBuffer) {
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];

        const rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: "",
            raw: false
        });

        return rows.slice(1)
            .filter(row => row && row[1])
            .map(row => ({
                articolo: String(row[1] || "").trim(),
                quantita: String(row[6] || "").trim(),
                seriale: String(row[7] || "").trim(),
                ubicazione: String(row[9] || "").trim(),
                ubicazionePrelievo: String(row[10] || "").trim() || null
            }));
    }

    // PARSING CSV
    function parseCSV(text) {
        const lines = text.split(/\r?\n/);

        return lines.slice(1)
            .filter(ln => ln.trim())
            .map(ln => {
                const p = ln.split(";");
                return {
                    articolo: (p[1] || "").trim(),
                    quantita: (p[6] || "").trim(),
                    seriale: (p[7] || "").trim(),
                    ubicazione: (p[9] || "").trim(),
                    ubicazionePrelievo: (p[10] || "").trim() || null
                };
            });
    }

    function startProcess() {
        const input = document.createElement("input");
        input.type = "file";
        input.accept = ".xlsx,.xls,.csv";

        input.onchange = e => {
            const file = e.target.files[0];
            if (!file) return;

            const fileName = file.name.toLowerCase();
            const isExcel = fileName.endsWith('.xlsx') || fileName.endsWith('.xls');
            const isCSV = fileName.endsWith('.csv');

            const reader = new FileReader();

            reader.onload = evt => {
                try {
                    let parsed = [];

                    if (isExcel) {
                        parsed = parseExcel(evt.target.result);
                    }
                    else if (isCSV) {
                        parsed = parseCSV(evt.target.result);
                    }
                    else {
                        alert("⚠️ Formato file non riconosciuto!\n\nFormati supportati:\n- Excel (.xlsx, .xls)\n- CSV (.csv)");
                        return;
                    }

                    if (parsed.length === 0) {
                        alert("⚠️ Nessun dato valido trovato nel file!");
                        return;
                    }

                    console.log(`✅ Caricate ${parsed.length} righe`);
                    dati = parsed;
                    report = [];
                    insertData(0);

                } catch (error) {
                    console.error("❌ Errore durante il parsing:", error);
                    alert("❌ Errore durante la lettura del file:\n\n" + error.message);
                }
            };

            reader.onerror = () => {
                alert("❌ Impossibile leggere il file!");
            };

            if (isExcel) {
                reader.readAsArrayBuffer(file);
            } else {
                reader.readAsText(file);
            }
        };

        input.click();
    }

    function downloadReport() {

        const righeWebApp = document.querySelectorAll("label.item-checkbox.item-content");

        // Mappa seriale → quantità effettiva letta dalla pagina
        const quantitaReali = {};

        righeWebApp.forEach(el => {
            const lottoSpan = el.querySelector(".fa-chain")?.parentElement;
            const qtyEl = el.querySelector(".bqty");
            if (lottoSpan && qtyEl) {
                const lotto = lottoSpan.textContent.trim();
                const qty = qtyEl.textContent.trim();
                if (lotto) quantitaReali[lotto] = qty;
            }
        });

        // Scorri il report e segnala errore se il seriale non è presente nella pagina
        const serialiPresenti = new Set(Object.keys(quantitaReali));
        report.forEach(r => {
            const lottoReport = r.seriale?.trim();
            if (lottoReport && !serialiPresenti.has(lottoReport)) {
                r.stato = "ERRORE";
                r.errore = "Quantità 0 - lotto non trovato nella pagina";
            }
        });

        // --- Costruisce la colonna QuantitàEffettiva in ordine INVERSO ---
        // Le righe del report sono in ordine 0,1,2...N
        // La colonna QuantitàEffettiva viene assegnata partendo dall'ultima riga della pagina
        // cioè: report[0] prende l'ultima quantità reale, report[N] prende la prima
        const serialiOrdinati = Object.keys(quantitaReali); // ordine di apparizione nella pagina
        const serialiInversi  = [...serialiOrdinati].reverse(); // invertito

        report.forEach((r, i) => {
            const serialeInverso = serialiInversi[i];
            r.quantitaEffettiva = serialeInverso ? (quantitaReali[serialeInverso] ?? "0") : "0";

            // Confronto: QuantitàEffettiva vs Quantità del report
            const qAttesa   = String(r.quantita || "").trim();
            const qEffettiva = String(r.quantitaEffettiva || "0").trim();
            r.Errore1 = (qAttesa !== "" && qEffettiva !== qAttesa)
                ? "ERRORE quantità non trovata"
                : "";
        });

        // EXPORT CSV - tutto in ordine normale, solo QuantitàEffettiva è già invertita dentro ogni riga
        const header = "Articolo;Seriale;Ubicazione;Quantità;QuantitàEffettiva;Errore1;Stato;Errore";

        const rows = report.map(r => {
            const serialeTesto = r.seriale ? "'" + r.seriale : '';
            return `${r.articolo || ''};${serialeTesto};${r.ubicazione || ''};${r.quantita || ''};${r.quantitaEffettiva || '0'};${r.Errore1 || ''};${r.stato};${r.errore}`;
        });

        const txt = [header, ...rows].join("\n");

        GM_download({
            url: "data:text/csv;charset=utf-8," + encodeURIComponent(txt),
            name: "report_lotti.csv",
            saveAs: true
        });

        // Applica gli stili dopo il completamento del template
        setTimeout(() => {
            applicaStiliLista();
        }, 300);
    }


    // PULSANTE NEL MENU
    const addMenuBtn = () => {
        const obs = new MutationObserver(() => {
            const menu = document.querySelector('.sheet-modal.userinfo-swipe-to-close');
            if (!menu || document.getElementById("btnCaricaLottiMenu")) return;

            const trasferisci = menu.querySelector('a[onclick="wm.trasferisci();"]');
            if (!trasferisci) return;

            const div = document.createElement('div');
            div.className = 'padding-horizontal padding-bottom';
            div.innerHTML = `
                <a class="button button-large button-fill" id="btnCaricaLottiMenu" style="background:#e74c3c;color:white;">
                    <i class="icon material-icons md-only">inbox</i>
                    <span style="margin-left:12px;font-weight:bold;">Carica Template Lotti/Seriali (Excel/CSV)</span>
                </a>
            `;

            trasferisci.parentNode.parentNode.insertBefore(div, trasferisci.parentNode);

            div.querySelector('a').onclick = () => {
                menu.querySelector('.sheet-close')?.click();
                setTimeout(startProcess, 300);
            };
        });
        obs.observe(document.body, { childList: true, subtree: true });
    };

    addMenuBtn();

    function addScrollbar() {
        const lista = document.querySelector('#listaImballi');
        if (lista) {
            lista.style.height = "80vh";
            lista.style.overflowY = "auto";
            lista.style.display = "block";
            lista.style.border = "1px solid #ccc";
            console.log("✅ Scrollbar applicata a #listaImballi");
        } else {
            console.warn("⚠️ #listaImballi non trovato!");
        }
    }

    // FUNZIONE CHE APPLICA TUTTI GLI STILI ALLA LISTA
    function applicaStiliLista() {
        const sidebar = document.querySelector('.sheet-modal.userinfo-swipe-to-close');
        if (sidebar) {
            sidebar.style.height = "100%";
            sidebar.style.maxHeight = "100vh";
            sidebar.style.display = "flex";
            sidebar.style.flexDirection = "column";
            sidebar.style.overflow = "hidden";
        }

        const lista = document.getElementById("listaImballi");
        if (lista) {
            lista.style.flexGrow = "1";
            lista.style.overflowY = "auto";
            lista.style.marginRight = "55px";
            lista.style.padding = "0 5px";
            lista.style.fontSize = "0.95rem";
            lista.style.lineHeight = "1.2";

            lista.querySelectorAll("i.fa").forEach(icon => {
                icon.style.fontSize = "1.3em";
                icon.style.marginRight = "4px";
            });

            lista.querySelectorAll(".bqty").forEach(el => {
                el.style.fontSize = "1.3rem";
                el.style.fontWeight = "bold";
            });

            lista.querySelectorAll(".item-title > div").forEach(el => {
                el.style.fontSize = "0.85rem";
                el.style.fontWeight = "bold";
                el.style.lineHeight = "1.1";
                el.style.margin = "2px 0";
            });

            lista.querySelectorAll(".item-after").forEach(el => {
                el.style.fontSize = "0.8rem";
                el.style.lineHeight = "1.1";
            });

            lista.querySelectorAll(".item-content").forEach(el => {
                el.style.paddingTop = "4px";
                el.style.paddingBottom = "4px";
                el.style.minHeight = "auto";
            });

            lista.querySelectorAll("li").forEach(el => {
                el.style.paddingTop = "3px";
                el.style.paddingBottom = "3px";
            });
        }
    }

    // APPLICA GLI STILI AL CARICAMENTO DELLA PAGINA
    window.addEventListener("load", () => {
        setTimeout(() => {
            addScrollbar();
            applicaStiliLista();
        }, 500);
    });

})();
}
});

/* ################################################################
   4. PANNELLO NEL MENU UTENTE
################################################################ */
const stato = {}; // id → 'ok' | messaggio di errore (solo moduli previsti in questa pagina)

(function pannello() {
    if (unsafeWindow.top !== unsafeWindow.self) return; // niente pannello negli iframe

    const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

    AddOn.apriPannello = function (avviso = '') {
        document.getElementById('addon-pannello')?.remove();
        const cfg = AddOn.configSalvata(); // comprende eventuali modifiche appena arrivate da Drive
        const host = document.createElement('div');
        host.id = 'addon-pannello';
        host.style.cssText = 'position:fixed; inset:0; z-index:2147483000;';
        // Shadow DOM: lo stile della WebApp non tocca il pannello e viceversa
        const root = host.attachShadow({ mode: 'open' });

        const righe = MODULI.map(m => {
            const s = stato[m.id];
            const tag = !s ? '' : s === 'ok' ? '<em class="ok">in uso su questa pagina</em>'
                                             : `<em class="ko" title="${esc(s)}">errore: ${esc(s)}</em>`;
            return `<label class="mod">
                <input type="checkbox" data-id="${m.id}" ${cfg.moduli[m.id] !== false ? 'checked' : ''}>
                <span class="sw"></span>
                <span class="tx"><b>${esc(m.nome)}</b> ${tag}<small>${esc(m.descrizione)}</small></span>
            </label>`;
        }).join('');

        root.innerHTML = `
        <style>
            * { box-sizing:border-box; font-family:'Segoe UI',Roboto,Arial,sans-serif; }
            .bg { position:absolute; inset:0; background:rgba(0,0,0,.5); display:flex; align-items:center; justify-content:center; padding:12px; }
            .box { background:#fff; color:#1c1c1e; width:100%; max-width:560px; max-height:94vh; border-radius:10px; display:flex; flex-direction:column; overflow:hidden; }
            header { background:#1e3a5f; color:#fff; padding:14px 18px; font-size:17px; font-weight:700; }
            main { overflow-y:auto; padding:14px 18px; }
            .avviso { background:#fff3cd; border:1px solid #ffc107; border-radius:6px; padding:9px 12px; font-size:14px; margin-bottom:12px; }
            .campi { display:grid; grid-template-columns:1.6fr 1fr; gap:12px; }
            .campi label { font-size:13px; font-weight:600; color:#444; }
            .campi input, .campi select { display:block; width:100%; margin-top:4px; padding:10px; font-size:16px; border:1px solid #b9c0ca; border-radius:6px; background:#fff; color:#1c1c1e; }
            h4 { margin:18px 0 4px; font-size:14px; color:#1e3a5f; }
            .mod { display:flex; gap:12px; align-items:center; padding:10px 0; border-bottom:1px solid #eceff3; cursor:pointer; }
            .mod input { position:absolute; opacity:0; }
            .sw { flex:none; width:42px; height:24px; border-radius:12px; background:#b9c0ca; position:relative; transition:background .15s; }
            .sw::after { content:''; position:absolute; top:3px; left:3px; width:18px; height:18px; border-radius:50%; background:#fff; transition:left .15s; }
            .mod input:checked + .sw { background:#28a745; }
            .mod input:checked + .sw::after { left:21px; }
            .mod input:focus-visible + .sw { outline:2px solid #0d6efd; outline-offset:2px; }
            .tx { font-size:14px; line-height:1.35; }
            .tx small { display:block; color:#666; font-size:12.5px; }
            em { font-style:normal; font-size:12px; font-weight:600; margin-left:4px; }
            em.ok { color:#1e7e34; } em.ko { color:#c82333; }
            footer { border-top:1px solid #dde1e7; padding:12px 18px; }
            #msg { font-size:13px; color:#555; min-height:18px; margin-bottom:8px; }
            #msg.err { color:#c82333; font-weight:600; }
            .btns { display:flex; justify-content:flex-end; gap:10px; }
            button { padding:10px 16px; font-size:14px; font-weight:600; border:0; border-radius:6px; cursor:pointer; background:#e5e7eb; color:#222; }
            button.p { background:#0d6efd; color:#fff; }
            button:disabled { opacity:.6; cursor:default; }
        </style>
        <div class="bg"><div class="box" role="dialog" aria-label="Add-on WebApp">
            <header>⚙️ Add-on WebApp</header>
            <main>
                ${avviso ? `<div class="avviso">${esc(avviso)}</div>` : ''}
                <div class="campi">
                    <label>Postazione
                        <input id="post" list="elenco" maxlength="60" autocomplete="off" placeholder="es. Banchina 1" value="${esc(cfg.postazione)}">
                        <datalist id="elenco"></datalist>
                    </label>
                    <label>Plant
                        <select id="plant"><option value="">Seleziona…</option>${Object.keys(PLANTS).map(p =>
                            `<option ${p === cfg.plant ? 'selected' : ''}>${p}</option>`).join('')}</select>
                    </label>
                </div>
                <h4>Funzionalità</h4>
                ${righe}
            </main>
            <footer>
                <div id="msg">Salvando, la pagina si ricarica: chiudi prima il documento che stai lavorando.</div>
                <div class="btns"><button id="chiudi">Chiudi</button><button id="salva" class="p">Salva e ricarica</button></div>
            </footer>
        </div></div>`;
        document.body.appendChild(host);
        ['keydown', 'keypress', 'keyup'].forEach(t => host.addEventListener(t, e => e.stopPropagation()));

        const $ = id => root.getElementById(id);
        const msg = (t, err) => { $('msg').textContent = t; $('msg').className = err ? 'err' : ''; };
        $('chiudi').onclick = () => { sessionStorage.setItem('addon_rimandato', '1'); host.remove(); };

        // Postazioni già note su Drive: scegliendone una si ricaricano plant e funzionalità
        let note = {};
        if (AddOn.driveAttivo) {
            AddOn.leggiPostazioni().then(p => {
                note = p;
                $('elenco').innerHTML = Object.keys(p).sort().map(n => `<option value="${esc(n)}">`).join('');
            }).catch(err => msg('⚠️ Drive non raggiungibile: ' + err.message, true));
        } else {
            msg('Drive non ancora collegato: la configurazione resta solo su questo PC. Salvando, la pagina si ricarica.');
        }
        $('post').addEventListener('change', () => {
            const nome = $('post').value.trim();
            if (nome === cfg.postazione || !Object.prototype.hasOwnProperty.call(note, nome)) return;
            const r = note[nome];
            $('plant').value = r.plant || '';
            root.querySelectorAll('input[data-id]').forEach(c => { c.checked = (r.moduli || {})[c.dataset.id] !== false; });
            msg(`Caricata la configurazione di "${nome}".`);
        });

        $('salva').onclick = async () => {
            const postazione = $('post').value.trim(), plant = $('plant').value;
            if (!postazione) { msg('Inserisci il nome della postazione', true); $('post').focus(); return; }
            if (!plant) { msg('Seleziona il plant', true); $('plant').focus(); return; }
            const moduli = {};
            root.querySelectorAll('input[data-id]').forEach(c => { moduli[c.dataset.id] = c.checked; });
            $('salva').disabled = true;
            msg('Salvataggio…');
            try { await AddOn.salva({ postazione, plant, moduli }); }
            catch (err) { alert('Configurazione salvata su questo PC.\nDrive non ha risposto (' + err.message + '): ritento al prossimo caricamento.'); }
            location.reload();
        };
    };

    // Voce nel menu utente; dove il menu non esiste resta un pulsante ⚙️ in basso a sinistra
    let giri = 0;
    function agganciaMenu() {
        if (document.getElementById('addon-menu')) return;
        const trasferisci = document.querySelector('.sheet-modal.userinfo-swipe-to-close a[onclick="wm.trasferisci();"]');
        const menu = document.querySelector('.sheet-modal-inner .sheet-modal-swipe-step')
                  || document.querySelector('.sheet-modal.userinfo-swipe-to-close');
        if (trasferisci || menu) {
            const div = document.createElement('div');
            div.id = 'addon-menu';
            div.className = 'padding-horizontal padding-bottom';
            div.innerHTML = '<a class="button button-large button-fill" style="background:#1e3a5f; color:#fff; cursor:pointer;">⚙️ Add-on WebApp</a>';
            div.firstChild.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); AddOn.apriPannello(); });
            if (trasferisci) trasferisci.parentNode.parentNode.insertBefore(div, trasferisci.parentNode);
            else menu.appendChild(div);
            document.getElementById('addon-float')?.remove();
        } else if (++giri > 4 && !document.getElementById('addon-float')) {
            const b = document.createElement('div');
            b.id = 'addon-float';
            b.title = 'Add-on WebApp';
            b.textContent = '⚙️';
            b.style.cssText = 'position:fixed; bottom:12px; left:12px; z-index:9999; width:42px; height:42px; line-height:42px; text-align:center; font-size:20px; background:#1e3a5f; border-radius:50%; cursor:pointer;';
            b.onclick = () => AddOn.apriPannello();
            document.body.appendChild(b);
        }
    }
    agganciaMenu();
    setInterval(agganciaMenu, 1000);
    GM_registerMenuCommand('⚙️ Add-on WebApp', () => AddOn.apriPannello());
})();

/* ################################################################
   5. AVVIO
################################################################ */
// Stessa logica dei vecchi @match: URL completo, * = qualsiasi testo
const paginaPrevista = m => m.pagine.some(p =>
    new RegExp('^' + p.replace(/[.+?^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*') + '$').test(location.href.split('#')[0]));

MODULI.forEach(m => {
    if (!paginaPrevista(m) || !AddOn.moduloAttivo(m.id)) return;
    try { m.avvia(); stato[m.id] = 'ok'; }
    catch (err) { // un modulo in errore non ferma gli altri
        stato[m.id] = err.message;
        console.error(`[Add-on] ${m.nome}:`, err);
    }
});

AddOn.sincronizza().catch(err => console.warn('[Add-on] Drive:', err.message));

// Primo accesso
if (unsafeWindow.top === unsafeWindow.self && !AddOn.profiloPlant() && !sessionStorage.getItem('addon_rimandato')) {
    AddOn.apriPannello('Primo accesso: indica la postazione e il plant di riferimento.');
}

})();