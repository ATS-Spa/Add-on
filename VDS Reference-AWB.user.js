// ==UserScript==
// @name         VDS Reference/AWB
// @namespace    http://tampermonkey.net/
// @version      3.4
// @description  Gestione AWB/DDT/NumPO/PosizionePO/TipoMerce con popup + totali peso/volume righe + upload Verbale su Drive + archivio verbali con download Excel ed eliminazione
// @author       Daniele Izzo
// @match        http://172.18.20.20/GRN/VDS/*
// @grant        GM_xmlhttpRequest
// @connect      script.google.com
// @connect      script.googleusercontent.com
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// ==/UserScript==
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
