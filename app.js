/* ==========================================================================
   FACTURAGEN PREMIUM - APPLICATION LOGIC (FIXED)
   Core features: Local Storage CRUD, Excel Import/Export, Auto-translation,
   BCE API Integration, html2pdf.js PDF generator.
   ========================================================================== */

// --- Global State ---
let invoices = [];
let currentEditingId = null; // null means creating a new one
let isEnglishEdited1 = false;
let isEnglishEdited2 = false;

// Default Emisor & Payment details (from user model)
const DEFAULT_EMISOR = {
    nombre: "JORGE AUGUSTO ANDRADE MASCOBETTO",
    nif: "Y9947804L",
    direccion: "PASSATGE DEL SAFAREIG, 13, 3RO. 1RA.\n08130 SANTA PERPETUA DE MOGODA, BARCELONA ESPAÑA"
};

const DEFAULT_PAGO = {
    metodo: "Transferencia Bancaria",
    banco: "Wise / Revolut Pro",
    swift: "SWIFT-BIC-CODE",
    iban: "ESXX XXXX XXXX XXXX XXXX XXXX"
};

// Seed Invoices (Demo Data)
const SEED_INVOICES = [
    {
        id: "seed-1",
        numero: "2026-001",
        fecha: "2026-08-31",
        estado: "Pagada",
        emisor: { ...DEFAULT_EMISOR },
        pago: { ...DEFAULT_PAGO },
        receptor: {
            nombre: "Bright Accounting Services Inc.",
            taxid: "EIN 12-3456789",
            direccion: "456 Sunshine Blvd, Suite 100\nMiami, FL 33131",
            pais: "ESTADOS UNIDOS / UNITED STATES"
        },
        items: [
            {
                descES: "Servicios online de soporte administrativo y bookkeeping correspondientes al mes de agosto 2026.",
                descEN: "Remote QuickBooks Consulting and Independent Bookkeeping Services for August 2026.",
                cantidad: 1,
                valorUSD: 800.00,
                cambio: 0.9200
            }
        ],
        tasaIVA: 0,
        tasaIRPF: 0
    },
    {
        id: "seed-2",
        numero: "2026-002",
        fecha: "2026-09-30",
        estado: "Pendiente",
        emisor: { ...DEFAULT_EMISOR },
        pago: { ...DEFAULT_PAGO },
        receptor: {
            nombre: "Apex Global Solutions LLC",
            taxid: "EIN 98-7654321",
            direccion: "789 Broadway Ave, Floor 14\nNew York, NY 10003",
            pais: "ESTADOS UNIDOS / UNITED STATES"
        },
        items: [
            {
                descES: "Servicios online de soporte administrativo correspondientes al mes de septiembre 2026.",
                descEN: "Online administrative support services for September 2026.",
                cantidad: 1,
                valorUSD: 750.00,
                cambio: 0.9150
            },
            {
                descES: "Configuración y conciliación adicional de cuentas bancarias.",
                descEN: "Additional setup and bank account reconciliation.",
                cantidad: 1,
                valorUSD: 150.00,
                cambio: 0.9150
            }
        ],
        tasaIVA: 0,
        tasaIRPF: 0
    }
];

// --- Helper Functions to Safeguard DOM Queries ---
function addListenerSafe(id, event, handler) {
    const el = document.getElementById(id);
    if (el) {
        el.addEventListener(event, handler);
    } else {
        console.warn(`Elemento con ID '${id}' no encontrado. Evento '${event}' no asignado.`);
    }
}

function getValueSafe(id, defaultVal = "") {
    const el = document.getElementById(id);
    return el ? el.value : defaultVal;
}

function getFloatValueSafe(id, defaultVal = 0) {
    const el = document.getElementById(id);
    if (!el) return defaultVal;
    return parseFloat(el.value) || defaultVal;
}

function getIntValueSafe(id, defaultVal = 1) {
    const el = document.getElementById(id);
    if (!el) return defaultVal;
    return parseInt(el.value) || defaultVal;
}

function setValueSafe(id, val) {
    const el = document.getElementById(id);
    if (el) el.value = val;
}

function setTextSafe(id, text) {
    const el = document.getElementById(id);
    if (el) el.textContent = text;
}

function setHtmlSafe(id, html) {
    const el = document.getElementById(id);
    if (el) el.innerHTML = html;
}

// --- Check Dependencies ---
function checkXLSXLoaded() {
    if (typeof XLSX === 'undefined') {
        alert("La librería para procesar archivos de Excel (SheetJS) no ha cargado. Verifica tu conexión a Internet o que los scripts no estén bloqueados.");
        return false;
    }
    return true;
}

// --- Intelligent Bilingual Translation Engine ---
function translateConceptFallback(esText) {
    if (!esText) return "";
    
    // Normalizar texto
    const normalized = esText.toLowerCase().replace(/\s+/g, ' ').trim();
    
    // Diccionarios de fechas
    const mesesES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
    const monthsEN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    
    let detectedMonth = "";
    for (let i = 0; i < mesesES.length; i++) {
        if (normalized.includes(mesesES[i])) {
            detectedMonth = monthsEN[i];
            break;
        }
    }
    
    const yearMatch = normalized.match(/\b(20\d{2})\b/);
    const detectedYear = yearMatch ? yearMatch[1] : "";
    
    // Identificar fórmula de servicios principal
    let serviceTranslation = "";
    
    if (normalized.includes("soporte administrativo") && normalized.includes("bookkeeping")) {
        serviceTranslation = "Remote QuickBooks Consulting and Independent Bookkeeping Services";
    } else if (normalized.includes("bookkeeping")) {
        serviceTranslation = "Independent Bookkeeping Services";
    } else if (normalized.includes("soporte administrativo")) {
        serviceTranslation = "Online Administrative Support Services";
    } else if (normalized.includes("desarrollo de software") || normalized.includes("desarrollo software")) {
        serviceTranslation = "Software Development Services";
    } else if (normalized.includes("consultoría") || normalized.includes("consultoria")) {
        serviceTranslation = "Independent Consulting Services";
    } else if (normalized.includes("marketing digital") || normalized.includes("marketing")) {
        serviceTranslation = "Digital Marketing Services";
    }
    
    if (serviceTranslation) {
        if (detectedMonth && detectedYear) {
            return `${serviceTranslation} for ${detectedMonth} ${detectedYear}.`;
        } else if (detectedMonth) {
            return `${serviceTranslation} for ${detectedMonth}.`;
        }
        return serviceTranslation;
    }
    
    // Mapeo genérico por reemplazo de palabras clave si no encaja en las fórmulas principales
    let translated = esText;
    for (let i = 0; i < mesesES.length; i++) {
        const regex = new RegExp(`\\b${mesesES[i]}\\b`, 'gi');
        translated = translated.replace(regex, monthsEN[i]);
    }
    
    const replacements = [
        { es: /servicios online/gi, en: "online services" },
        { es: /soporte administrativo/gi, en: "administrative support" },
        { es: /desarrollo de/gi, en: "development of" },
        { es: /consultoría de/gi, en: "consulting of" },
        { es: /correspondientes al mes de/gi, en: "for the month of" },
        { es: /correspondiente al mes de/gi, en: "for the month of" },
        { es: /del mes de/gi, en: "of the month of" },
        { es: /en el mes de/gi, en: "in the month of" }
    ];
    
    for (const rep of replacements) {
        translated = translated.replace(rep.es, rep.en);
    }
    
    // Capitalizar
    if (translated.length > 0) {
        translated = translated.charAt(0).toUpperCase() + translated.slice(1);
    }
    
    return translated;
}

// --- Translation API with Fallback ---
async function translateConcept(esText) {
    if (!esText) return "";
    try {
        const response = await fetch(`https://api.mymemory.translated.net/get?q=${encodeURIComponent(esText)}&langpair=es|en`);
        const data = await response.json();
        if (data && data.responseData && data.responseData.translatedText) {
            return data.responseData.translatedText;
        }
    } catch (e) {
        console.warn("Translation API failed, using fallback", e);
    }
    return translateConceptFallback(esText);
}

// Debounce helper
function debounce(func, wait) {
    let timeout;
    return function(...args) {
        clearTimeout(timeout);
        timeout = setTimeout(() => func.apply(this, args), wait);
    };
}

function updateBadgeStyle(id, isActive) {
    const el = document.getElementById(id);
    if (!el) return;
    if (isActive) {
        el.style.backgroundColor = 'var(--pastel-blue-bg)';
        el.style.color = 'var(--pastel-blue-text)';
        el.textContent = 'Auto';
    } else {
        el.style.backgroundColor = 'var(--pastel-gray-bg)';
        el.style.color = 'var(--text-muted)';
        el.textContent = 'Manual';
    }
}

// --- Formatting Helpers ---
function formatEUR(val) {
    return val.toLocaleString('es-ES', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €';
}

function formatUSD(val) {
    return '$' + val.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' USD';
}

function formatRate(val) {
    return val.toLocaleString('es-ES', { minimumFractionDigits: 4, maximumFractionDigits: 4 });
}

function formatDateDisplay(dateStr) {
    if (!dateStr) return "[DD-MM-AAAA]";
    const parts = dateStr.split('-');
    if (parts.length === 3) {
        return `${parts[2]}-${parts[1]}-${parts[0]}`; // DD-MM-YYYY
    }
    return dateStr;
}

// --- Initialization ---
document.addEventListener("DOMContentLoaded", () => {
    loadInvoices();
    initAppEvents();
    renderDashboard();
});

// --- Load / Save from LocalStorage ---
function loadInvoices() {
    const saved = localStorage.getItem("facturagen_invoices");
    if (saved) {
        try {
            invoices = JSON.parse(saved);
        } catch (e) {
            console.error("Error reading from localStorage, resetting data", e);
            invoices = [...SEED_INVOICES];
        }
    } else {
        invoices = [...SEED_INVOICES];
        saveInvoicesToStorage();
    }
}

function saveInvoicesToStorage() {
    localStorage.setItem("facturagen_invoices", JSON.stringify(invoices));
}

// --- Event Handlers & Routing ---
function initAppEvents() {
    // Navigation triggers
    addListenerSafe("btn-create-new", "click", () => openEditor(null));
    addListenerSafe("btn-back-dashboard", "click", () => switchView("dashboard-view"));
    addListenerSafe("search-input", "input", renderDashboard);
    
    // Save Invoice
    addListenerSafe("btn-save-invoice", "click", (e) => {
        e.preventDefault();
        saveInvoiceForm();
    });

    // BCE Rate query
    addListenerSafe("btn-fetch-bce", "click", () => {
        const dateInput = getValueSafe("factura-fecha");
        if (!dateInput) {
            showBCEStatus("Elige fecha primero", "error");
            return;
        }
        fetchBCERate(dateInput, true);
    });

    // Live calculations trigger
    const formInputs = [
        "item1-cantidad", "item1-valor-usd", "item1-cambio",
        "item2-cantidad", "item2-valor-usd", "item2-cambio",
        "iva-tasa", "irpf-tasa"
    ];
    formInputs.forEach(id => {
        addListenerSafe(id, "input", calculateTotals);
    });

    // Instant Preview Sync Fields
    const previewSyncFields = [
        { form: "emisor-nombre", view: "view-emisor-nombre" },
        { form: "emisor-nif", view: "view-emisor-nif" },
        { form: "emisor-direccion", view: "view-emisor-direccion", type: "text" },
        { form: "factura-numero", view: "view-factura-numero" },
        { form: "receptor-nombre", view: "view-receptor-nombre" },
        { form: "receptor-taxid", view: "view-receptor-taxid" },
        { form: "receptor-direccion", view: "view-receptor-direccion", type: "text" },
        { form: "receptor-pais", view: "view-receptor-pais" },
        { form: "pago-metodo", view: "view-pago-metodo" },
        { form: "pago-banco", view: "view-pago-banco" },
        { form: "pago-swift", view: "view-pago-swift" },
        { form: "pago-iban", view: "view-pago-iban" }
    ];

    previewSyncFields.forEach(field => {
        addListenerSafe(field.form, "input", (e) => {
            const val = e.target.value;
            const viewElem = document.getElementById(field.view);
            if (viewElem) {
                if (field.type === "text") {
                    viewElem.innerText = val || "[...]";
                } else {
                    viewElem.textContent = val || "[...]";
                }
            }
        });
    });

    // Date picker sync and auto-fetch rate
    addListenerSafe("factura-fecha", "change", (e) => {
        const val = e.target.value;
        setTextSafe("view-factura-fecha", formatDateDisplay(val));
        fetchBCERate(val, false);
    });

    // Translation listener for Item 1
    const handleTranslation1 = debounce(async (val) => {
        if (!isEnglishEdited1) {
            const translation = await translateConcept(val);
            if (!isEnglishEdited1) {
                setValueSafe("item1-desc-en", translation);
                setTextSafe("view-item1-en", translation || "[Description in English]");
            }
        }
    }, 600);

    addListenerSafe("item1-desc-es", "input", (e) => {
        const val = e.target.value;
        setTextSafe("view-item1-es", val || "[Descripción en Español]");
        handleTranslation1(val);
    });

    addListenerSafe("item1-desc-en", "input", (e) => {
        isEnglishEdited1 = true;
        updateBadgeStyle("badge-auto-1", false);
        setTextSafe("view-item1-en", e.target.value || "[Description in English]");
    });

    addListenerSafe("badge-auto-1", "click", async () => {
        isEnglishEdited1 = false;
        updateBadgeStyle("badge-auto-1", true);
        const val = getValueSafe("item1-desc-es");
        if (val) {
            const translation = await translateConcept(val);
            setValueSafe("item1-desc-en", translation);
            setTextSafe("view-item1-en", translation || "[Description in English]");
        }
    });

    // Translation listener for Item 2
    const handleTranslation2 = debounce(async (val) => {
        if (!isEnglishEdited2) {
            const translation = await translateConcept(val);
            if (!isEnglishEdited2) {
                setValueSafe("item2-desc-en", translation);
                setTextSafe("view-item2-en", translation || "[Description in English]");
            }
        }
    }, 600);

    addListenerSafe("item2-desc-es", "input", (e) => {
        const val = e.target.value;
        setTextSafe("view-item2-es", val || "[Descripción en Español]");
        handleTranslation2(val);
    });

    addListenerSafe("item2-desc-en", "input", (e) => {
        isEnglishEdited2 = true;
        updateBadgeStyle("badge-auto-2", false);
        setTextSafe("view-item2-en", e.target.value || "[Description in English]");
    });

    addListenerSafe("badge-auto-2", "click", async () => {
        isEnglishEdited2 = false;
        updateBadgeStyle("badge-auto-2", true);
        const val = getValueSafe("item2-desc-es");
        if (val) {
            const translation = await translateConcept(val);
            setValueSafe("item2-desc-en", translation);
            setTextSafe("view-item2-en", translation || "[Description in English]");
        }
    });

    // Enable/Disable Item 2
    addListenerSafe("enable-item2", "change", (e) => {
        const checked = e.target.checked;
        const box = document.getElementById("service-item-2-box");
        if (box) {
            if (checked) {
                box.classList.remove("hidden");
            } else {
                box.classList.add("hidden");
                // Reset fields
                setValueSafe("item2-desc-es", "");
                setValueSafe("item2-desc-en", "");
                setValueSafe("item2-cantidad", 1);
                setValueSafe("item2-valor-usd", "");
                setTextSafe("item2-importe-eur", "0,00 €");
            }
        }
        calculateTotals();
    });

    // Modal Import / Export Events
    addListenerSafe("btn-import-trigger", "click", openImportModal);
    addListenerSafe("btn-modal-close", "click", closeImportModal);
    addListenerSafe("btn-import-cancel", "click", closeImportModal);
    addListenerSafe("tab-btn-file", "click", () => switchImportTab("file"));
    addListenerSafe("tab-btn-paste", "click", () => switchImportTab("paste"));
    
    // File inputs
    const fileInput = document.getElementById("file-input");
    if (fileInput) {
        fileInput.addEventListener("change", handleFileSelect);
    }

    // Drag and Drop files
    const dropZone = document.getElementById("drop-zone");
    if (dropZone) {
        dropZone.addEventListener("dragover", (e) => {
            e.preventDefault();
            dropZone.classList.add("dragover");
        });
        dropZone.addEventListener("dragleave", () => {
            dropZone.classList.remove("dragover");
        });
        dropZone.addEventListener("drop", (e) => {
            e.preventDefault();
            dropZone.classList.remove("dragover");
            if (e.dataTransfer.files.length && fileInput) {
                fileInput.files = e.dataTransfer.files;
                handleFileSelect();
            }
        });
    }

    addListenerSafe("btn-cancel-file", "click", () => {
        if (fileInput) fileInput.value = "";
        const fileInfo = document.getElementById("file-info-container");
        if (fileInfo) fileInfo.classList.add("hidden");
        const drop = document.getElementById("drop-zone");
        if (drop) drop.classList.remove("hidden");
        const submit = document.getElementById("btn-import-submit");
        if (submit) submit.disabled = true;
    });

    addListenerSafe("paste-textarea", "input", (e) => {
        const hasText = e.target.value.trim().length > 0;
        const submit = document.getElementById("btn-import-submit");
        if (submit) submit.disabled = !hasText;
    });

    // Modal Submit
    addListenerSafe("btn-import-submit", "click", processImport);

    // Sheets/Excel reports exports
    addListenerSafe("btn-export-all", "click", exportAllToExcel);
    addListenerSafe("btn-download-template", "click", downloadExcelTemplate);

    // Print & direct PDF
    addListenerSafe("btn-preview-pdf", "click", () => window.print());
    addListenerSafe("btn-save-pdf", "click", downloadPDFDirectly);

    // Zoom Controls for A4 Preview
    let currentZoom = 100;
    const updateZoom = (delta) => {
        currentZoom = Math.max(40, Math.min(150, currentZoom + delta));
        const outer = document.querySelector(".a4-page-outer");
        const text = document.getElementById("zoom-level-text");
        if (outer) {
            outer.style.transform = `scale(${currentZoom / 100})`;
            outer.style.transformOrigin = "top center";
            // Adjust margin to compensate for scaled height so it doesn't leave huge gaps
            outer.style.marginBottom = `${(currentZoom - 100)}%`;
        }
        if (text) text.textContent = `${currentZoom}%`;
    };
    addListenerSafe("btn-zoom-in", "click", () => updateZoom(10));
    addListenerSafe("btn-zoom-out", "click", () => updateZoom(-10));
}

// --- Switch View ---
function switchView(viewId) {
    document.querySelectorAll(".view-section").forEach(sec => sec.classList.remove("active"));
    const view = document.getElementById(viewId);
    if (view) view.classList.add("active");
    if (viewId === "dashboard-view") {
        renderDashboard();
    }
}

// --- Render Dashboard Table & Statistics ---
function renderDashboard() {
    const tbody = document.getElementById("invoices-tbody");
    if (!tbody) return;

    const searchInput = document.getElementById("search-input");
    const query = searchInput ? searchInput.value.toLowerCase() : "";
    
    // Filter
    const filtered = invoices.filter(inv => {
        const client = (inv.receptor && inv.receptor.nombre) || "";
        const num = inv.numero || "";
        const fecha = inv.fecha || "";
        return num.toLowerCase().includes(query) ||
               client.toLowerCase().includes(query) ||
               fecha.includes(query);
    });

    // Sort: Date Descending, Number Descending
    filtered.sort((a, b) => {
        const dateA = new Date(a.fecha || 0);
        const dateB = new Date(b.fecha || 0);
        if (dateA - dateB !== 0) return dateB - dateA;
        return (b.numero || "").localeCompare(a.numero || "");
    });

    // Compute Metrics
    let totalEUR = 0;
    let totalUSD = 0;
    let ratesSum = 0;
    let ratesCount = 0;

    filtered.forEach(inv => {
        let invUSD = 0;
        let invEUR = 0;
        const items = inv.items || [];
        items.forEach(item => {
            const usd = (item.valorUSD || 0) * (item.cantidad || 1);
            const rate = item.cambio !== undefined ? item.cambio : 1;
            const eur = usd * rate;
            invUSD += usd;
            invEUR += eur;
            if (rate > 0) {
                ratesSum += rate;
                ratesCount++;
            }
        });
        totalUSD += invUSD;
        
        const ivaTasa = inv.tasaIVA !== undefined ? inv.tasaIVA : 0;
        const irpfTasa = inv.tasaIRPF !== undefined ? inv.tasaIRPF : 0;
        const iva = invEUR * (ivaTasa / 100);
        const irpf = invEUR * (irpfTasa / 100);
        totalEUR += (invEUR + iva - irpf);
    });

    const avgRate = ratesCount > 0 ? (ratesSum / ratesCount) : 0;

    // Render Metrics
    setTextSafe("metric-total-eur", formatEUR(totalEUR));
    setTextSafe("metric-total-usd", formatUSD(totalUSD));
    setTextSafe("metric-count", filtered.length.toString());
    setTextSafe("metric-avg-rate", avgRate.toFixed(4));

    // Render Table Body
    if (filtered.length === 0) {
        tbody.innerHTML = `
            <tr class="empty-state-row">
                <td colspan="8">No hay facturas registradas. ¡Crea una nueva o importa un archivo Excel!</td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = "";
    filtered.forEach(inv => {
        let invUSD = 0;
        let invEUR = 0;
        const items = inv.items || [];
        items.forEach(item => {
            invUSD += (item.valorUSD || 0) * (item.cantidad || 1);
            invEUR += (item.valorUSD || 0) * (item.cantidad || 1) * (item.cambio || 1);
        });

        const ivaTasa = inv.tasaIVA !== undefined ? inv.tasaIVA : 0;
        const irpfTasa = inv.tasaIRPF !== undefined ? inv.tasaIRPF : 0;
        const iva = invEUR * (ivaTasa / 100);
        const irpf = invEUR * (irpfTasa / 100);
        const finalEUR = invEUR + iva - irpf;

        const tr = document.createElement("tr");
        tr.innerHTML = `
            <td><strong>${inv.numero || ""}</strong></td>
            <td>${formatDateDisplay(inv.fecha || "")}</td>
            <td>
                <div class="emisor-name">${(inv.receptor && inv.receptor.nombre) || ""}</div>
                <div class="helper-text">${(inv.receptor && inv.receptor.taxid) || ""}</div>
            </td>
            <td>${formatUSD(invUSD)}</td>
            <td>${items[0] ? items[0].cambio.toFixed(4) : "0.0000"}</td>
            <td><strong>${formatEUR(finalEUR)}</strong></td>
            <td>
                <span class="status-badge ${inv.estado === 'Pagada' ? 'status-paid' : 'status-pending'}">
                    ${inv.estado || "Pendiente"}
                </span>
            </td>
            <td>
                <div class="action-buttons">
                    <button class="btn-action" title="Editar" onclick="editInvoice('${inv.id}')">
                        <svg viewBox="0 0 24 24"><path d="M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04c.39-.39.39-1.02 0-1.41l-2.34-2.34c-.39-.39-1.02-.39-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z"/></svg>
                    </button>
                    <button class="btn-action" title="Descargar PDF" onclick="downloadInvoicePDFDirect('${inv.id}')">
                        <svg viewBox="0 0 24 24"><path d="M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z"/></svg>
                    </button>
                    <button class="btn-action" title="Imprimir" onclick="printInvoiceDirect('${inv.id}')">
                        <svg viewBox="0 0 24 24"><path d="M19 8H5c-1.66 0-3 1.34-3 3v6h4v4h12v-4h4v-6c0-1.66-1.34-3-3-3zm-3 11H8v-5h8v5zm3-7c-.55 0-1-.45-1-1s.45-1 1-1 1 .45 1 1-.45 1-1 1zm-1-9H6v4h12V3z"/></svg>
                    </button>
                    <button class="btn-action" title="Duplicar" onclick="duplicateInvoice('${inv.id}')">
                        <svg viewBox="0 0 24 24"><path d="M16 1H4c-1.1 0-2 .9-2 2v14h2V3h12V1zm3 4H8c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h11c1.1 0 2-.9 2-2V7c0-1.1-.9-2-2-2zm0 16H8V7h11v14z"/></svg>
                    </button>
                    <button class="btn-action btn-action-delete" title="Eliminar" onclick="deleteInvoice('${inv.id}')">
                        <svg viewBox="0 0 24 24"><path d="M6 19c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z"/></svg>
                    </button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });
}

// --- BCE Exchange Rate API (Fawaz Currency API — works from file:// protocol) ---
async function fetchBCERate(dateString, isManualClick = false) {
    if (!dateString) return;
    
    showBCEStatus("Consultando BCE...", "info");

    const applyRate = (rate, sourceDate) => {
        const rounded = parseFloat(rate.toFixed(4));
        setValueSafe("item1-cambio", rounded);
        const item2Cambio = document.getElementById("item2-cambio");
        if (item2Cambio) {
            item2Cambio.value = rounded;
        }
        calculateTotals();
        const dateLabel = sourceDate || dateString;
        showBCEStatus(`BCE ${dateLabel}: 1 USD = ${rounded} EUR`, "success");
    };
    
    // 1. Primary: Fawaz GitHub Pages (fastest, no CORS issues)
    try {
        const r1 = await fetch(`https://${dateString}.currency-api.pages.dev/v1/currencies/usd.json`);
        if (r1.ok) {
            const d1 = await r1.json();
            if (d1.usd && d1.usd.eur) {
                applyRate(d1.usd.eur, dateString);
                return;
            }
        }
    } catch (e) {
        console.warn("Fawaz Pages exact date failed:", e);
    }

    // 2. Fallback: Fawaz GitHub Pages latest
    try {
        const r2 = await fetch("https://latest.currency-api.pages.dev/v1/currencies/usd.json");
        if (r2.ok) {
            const d2 = await r2.json();
            if (d2.usd && d2.usd.eur) {
                applyRate(d2.usd.eur, d2.date || "última disponible");
                return;
            }
        }
    } catch (e) {
        console.warn("Fawaz Pages latest failed:", e);
    }

    // 3. Fallback: Fawaz CDN (jsdelivr) by date
    try {
        const r3 = await fetch(`https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@${dateString}/v1/currencies/usd.json`);
        if (r3.ok) {
            const d3 = await r3.json();
            if (d3.usd && d3.usd.eur) {
                applyRate(d3.usd.eur, dateString);
                return;
            }
        }
    } catch (e) {
        console.warn("Fawaz CDN exact date failed:", e);
    }

    // 4. Last resort: Fawaz CDN latest
    try {
        const r4 = await fetch("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json");
        if (r4.ok) {
            const d4 = await r4.json();
            if (d4.usd && d4.usd.eur) {
                applyRate(d4.usd.eur, "última disponible");
                return;
            }
        }
    } catch (e) {
        console.warn("Fawaz CDN latest failed:", e);
    }
    
    // All 4 sources failed
    if (isManualClick) {
        showBCEStatus("Error al consultar", "error");
    } else {
        showBCEStatus("BCE: error (ingresar manual)", "error");
    }
}

function showBCEStatus(msg, type) {
    const el = document.getElementById("bce-status");
    if (!el) return;
    if (type === "error") {
        el.innerHTML = `${msg} <a href="https://www.ecb.europa.eu/stats/policy_and_exchange_rates/euro_reference_exchange_rates/html/index.en.html" target="_blank" style="text-decoration:underline;color:inherit;">(Enlace BCE)</a>`;
    } else {
        el.textContent = msg;
    }
    el.className = "api-status " + (type === "success" ? "paste-green-text" : type === "error" ? "paste-red-text" : "");
}

// --- Calculations Engine ---
function calculateTotals() {
    // Service 1
    const qty1 = getIntValueSafe("item1-cantidad", 1);
    const val1 = getFloatValueSafe("item1-valor-usd", 0);
    const rate1 = getFloatValueSafe("item1-cambio", 0);
    
    const imp1USD = qty1 * val1;
    const imp1EUR = imp1USD * rate1;
    
    setTextSafe("item1-importe-eur", formatEUR(imp1EUR));

    // Service 2 (if enabled)
    let imp2EUR = 0;
    let imp2USD = 0;
    let rate2 = rate1;
    
    const enableItem2Elem = document.getElementById("enable-item2");
    const isItem2Enabled = enableItem2Elem ? enableItem2Elem.checked : false;
    
    const previewTbody = document.getElementById("view-services-tbody");
    if (previewTbody) {
        // Clear and rebuild preview table rows
        previewTbody.innerHTML = "";
        
        // Row 1
        const row1 = document.createElement("tr");
        row1.innerHTML = `
            <td class="col-concepto">
                <div class="desc-es">${getValueSafe("item1-desc-es") || "[Descripción en Español]"}</div>
                <div class="desc-en">${getValueSafe("item1-desc-en") || "[Description in English]"}</div>
            </td>
            <td class="col-cantidad">${qty1}</td>
            <td class="col-precio">${formatEUR(val1 * rate1)}</td>
            <td class="col-importe">${formatEUR(imp1EUR)}</td>
        `;
        previewTbody.appendChild(row1);

        if (isItem2Enabled) {
            const qty2 = getIntValueSafe("item2-cantidad", 1);
            const val2 = getFloatValueSafe("item2-valor-usd", 0);
            
            const item2CambioInput = document.getElementById("item2-cambio");
            if (item2CambioInput && item2CambioInput.value === "") {
                item2CambioInput.value = rate1.toFixed(4);
            }
            rate2 = getFloatValueSafe("item2-cambio", rate1);
            
            imp2USD = qty2 * val2;
            imp2EUR = imp2USD * rate2;
            
            setTextSafe("item2-importe-eur", formatEUR(imp2EUR));
            
            // Row 2
            const row2 = document.createElement("tr");
            row2.innerHTML = `
                <td class="col-concepto">
                    <div class="desc-es">${getValueSafe("item2-desc-es") || "[Descripción en Español]"}</div>
                    <div class="desc-en">${getValueSafe("item2-desc-en") || "[Description in English]"}</div>
                </td>
                <td class="col-cantidad">${qty2}</td>
                <td class="col-precio">${formatEUR(val2 * rate2)}</td>
                <td class="col-importe">${formatEUR(imp2EUR)}</td>
            `;
            previewTbody.appendChild(row2);
        }
    }

    // Totals calculations
    const baseImponible = imp1EUR + imp2EUR;
    const tasaIVA = getFloatValueSafe("iva-tasa", 0);
    const tasaIRPF = getFloatValueSafe("irpf-tasa", 0);
    
    const cuotaIVA = baseImponible * (tasaIVA / 100);
    const cuotaIRPF = baseImponible * (tasaIRPF / 100);
    const totalFactura = baseImponible + cuotaIVA - cuotaIRPF;

    // Update Totals Card Preview
    setTextSafe("view-total-base", formatEUR(baseImponible));
    setTextSafe("view-total-tasa-iva", `${tasaIVA}%`);
    setTextSafe("view-total-cuota-iva", formatEUR(cuotaIVA));
    
    const irpfRow = document.getElementById("view-row-irpf");
    if (irpfRow) {
        if (tasaIRPF > 0) {
            irpfRow.classList.remove("hidden");
            setTextSafe("view-total-irpf", formatEUR(cuotaIRPF));
        } else {
            irpfRow.classList.add("hidden");
        }
    }
    
    setTextSafe("view-total-factura", formatEUR(totalFactura));

    // Update Observations USD values
    const totalUSDValue = imp1USD + imp2USD;
    setTextSafe("view-obs-usd-val", formatUSD(totalUSDValue));
    
    // Format Exchange rate sentence
    let rateText = "";
    if (isItem2Enabled && rate1 !== rate2) {
        rateText = `Tipo de cambio según el Banco Central Europeo (BCE) a fecha de devengo: 1 USD = ${rate1.toFixed(4)} EUR (Línea 1) y 1 USD = ${rate2.toFixed(4)} EUR (Línea 2)`;
    } else {
        rateText = `Tipo de cambio según el Banco Central Europeo (BCE) a fecha de devengo: 1 USD = ${rate1.toFixed(4)} EUR`;
    }
    setTextSafe("view-obs-exchange-rate", rateText);
}

// --- Open Editor ---
function openEditor(invoiceId = null) {
    currentEditingId = invoiceId;
    isEnglishEdited1 = false;
    isEnglishEdited2 = false;
    updateBadgeStyle("badge-auto-1", true);
    updateBadgeStyle("badge-auto-2", true);
    
    const form = document.getElementById("invoice-form");
    if (form) form.reset();

    // Default Bank and Emisor
    const savedEmisor = localStorage.getItem("facturagen_pref_emisor");
    const emisor = savedEmisor ? JSON.parse(savedEmisor) : { ...DEFAULT_EMISOR };
    
    const savedPago = localStorage.getItem("facturagen_pref_pago");
    const pago = savedPago ? JSON.parse(savedPago) : { ...DEFAULT_PAGO };

    // Set Emisor inputs
    setValueSafe("emisor-nombre", emisor.nombre);
    setValueSafe("emisor-nif", emisor.nif);
    setValueSafe("emisor-direccion", emisor.direccion);
    
    // Set Payment inputs
    setValueSafe("pago-metodo", pago.metodo);
    setValueSafe("pago-banco", pago.banco);
    setValueSafe("pago-swift", pago.swift);
    setValueSafe("pago-iban", pago.iban);

    if (invoiceId === null) {
        // Create Mode
        setTextSafe("editor-title", "Nueva Factura");
        
        // Auto-increment invoice number
        let nextNum = "2026-001";
        if (invoices.length > 0) {
            const numbers = invoices.map(i => {
                const numStr = i.numero || "";
                const match = numStr.match(/(\d+)-(\d+)/);
                if (match) {
                    return parseInt(match[2]);
                }
                const matchSingle = numStr.match(/(\d+)/);
                return matchSingle ? parseInt(matchSingle[0]) : 0;
            });
            const maxVal = Math.max(...numbers);
            if (maxVal > 0) {
                const year = new Date().getFullYear();
                nextNum = `${year}-${(maxVal + 1).toString().padStart(3, '0')}`;
            }
        }
        setValueSafe("factura-numero", nextNum);
        
        // Default today's date
        const today = new Date().toISOString().split('T')[0];
        setValueSafe("factura-fecha", today);
        
        // Clear Client / Receptor
        setValueSafe("receptor-nombre", "");
        setValueSafe("receptor-taxid", "");
        setValueSafe("receptor-direccion", "");
        setValueSafe("receptor-pais", "ESTADOS UNIDOS / UNITED STATES");

        // Item 1 default
        const monthName = getMonthNameSpanish(new Date().getMonth());
        const year = new Date().getFullYear();
        const defaultES = `Servicios online de soporte administrativo y bookkeeping correspondientes al mes de ${monthName} ${year}.`;
        setValueSafe("item1-desc-es", defaultES);
        setValueSafe("item1-desc-en", translateConceptFallback(defaultES));
        
        setValueSafe("item1-cantidad", 1);
        setValueSafe("item1-valor-usd", "");
        setValueSafe("item1-cambio", "");
        
        // Reset Item 2 checkbox
        const enableItem2 = document.getElementById("enable-item2");
        if (enableItem2) enableItem2.checked = false;
        const box2 = document.getElementById("service-item-2-box");
        if (box2) box2.classList.add("hidden");
        
        setValueSafe("iva-tasa", 0);
        setValueSafe("irpf-tasa", 0);
        
        // Fetch current BCE rate for today
        fetchBCERate(today, false);
    } else {
        // Edit Mode
        setTextSafe("editor-title", "Editar Factura");
        const inv = invoices.find(i => i.id === invoiceId);
        if (!inv) return;

        setValueSafe("factura-numero", inv.numero || "");
        setValueSafe("factura-fecha", inv.fecha || "");
        setValueSafe("factura-estado", inv.estado || "Pendiente");

        // Emisor details (safeguarded)
        const em = inv.emisor || {};
        setValueSafe("emisor-nombre", em.nombre || "");
        setValueSafe("emisor-nif", em.nif || "");
        setValueSafe("emisor-direccion", em.direccion || "");

        // Receptor (safeguarded)
        const rec = inv.receptor || {};
        setValueSafe("receptor-nombre", rec.nombre || "");
        setValueSafe("receptor-taxid", rec.taxid || "");
        setValueSafe("receptor-direccion", rec.direccion || "");
        setValueSafe("receptor-pais", rec.pais || "ESTADOS UNIDOS / UNITED STATES");

        // Item 1 (safeguarded)
        const items = inv.items || [];
        const item1 = items[0] || { descES: "", descEN: "", cantidad: 1, valorUSD: 0, cambio: 1 };
        setValueSafe("item1-desc-es", item1.descES || "");
        setValueSafe("item1-desc-en", item1.descEN || "");
        setValueSafe("item1-cantidad", item1.cantidad !== undefined ? item1.cantidad : 1);
        setValueSafe("item1-valor-usd", item1.valorUSD !== undefined ? item1.valorUSD : "");
        setValueSafe("item1-cambio", item1.cambio !== undefined ? item1.cambio : "");
        
        isEnglishEdited1 = true; // prevent overwriting previously saved translation on edit
        updateBadgeStyle("badge-auto-1", false);

        // Item 2 (safeguarded)
        const enableItem2 = document.getElementById("enable-item2");
        const box2 = document.getElementById("service-item-2-box");
        
        if (items.length > 1) {
            if (enableItem2) enableItem2.checked = true;
            if (box2) box2.classList.remove("hidden");
            const item2 = items[1];
            setValueSafe("item2-desc-es", item2.descES || "");
            setValueSafe("item2-desc-en", item2.descEN || "");
            setValueSafe("item2-cantidad", item2.cantidad !== undefined ? item2.cantidad : 1);
            setValueSafe("item2-valor-usd", item2.valorUSD !== undefined ? item2.valorUSD : "");
            setValueSafe("item2-cambio", item2.cambio !== undefined ? item2.cambio : "");
            isEnglishEdited2 = true;
            updateBadgeStyle("badge-auto-2", false);
        } else {
            if (enableItem2) enableItem2.checked = false;
            if (box2) box2.classList.add("hidden");
        }

        setValueSafe("iva-tasa", inv.tasaIVA !== undefined ? inv.tasaIVA : 0);
        setValueSafe("irpf-tasa", inv.tasaIRPF !== undefined ? inv.tasaIRPF : 0);

        // Payment details (safeguarded)
        const pa = inv.pago || {};
        setValueSafe("pago-metodo", pa.metodo || "");
        setValueSafe("pago-banco", pa.banco || "");
        setValueSafe("pago-swift", pa.swift || "");
        setValueSafe("pago-iban", pa.iban || "");

        showBCEStatus("Factura cargada en editor", "info");
    }

    // Trigger preview updates
    triggerPreviewSync();
    calculateTotals();
    
    // Switch view
    switchView("editor-view");
}

function getMonthNameSpanish(monthIdx) {
    const months = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
    return months[monthIdx];
}

// Sync all form inputs to preview A4 at once
function triggerPreviewSync() {
    const fields = [
        { form: "emisor-nombre", view: "view-emisor-nombre" },
        { form: "emisor-nif", view: "view-emisor-nif" },
        { form: "emisor-direccion", view: "view-emisor-direccion" },
        { form: "factura-numero", view: "view-factura-numero" },
        { form: "receptor-nombre", view: "view-receptor-nombre" },
        { form: "receptor-taxid", view: "view-receptor-taxid" },
        { form: "receptor-direccion", view: "view-receptor-direccion" },
        { form: "receptor-pais", view: "view-receptor-pais" },
        { form: "pago-metodo", view: "view-pago-metodo" },
        { form: "pago-banco", view: "view-pago-banco" },
        { form: "pago-swift", view: "view-pago-swift" },
        { form: "pago-iban", view: "view-pago-iban" }
    ];

    fields.forEach(field => {
        const val = getValueSafe(field.form);
        const viewElem = document.getElementById(field.view);
        if (viewElem) {
            if (field.form.includes("direccion")) {
                viewElem.innerText = val || "[...]";
            } else {
                viewElem.textContent = val || "[...]";
            }
        }
    });

    const dateVal = getValueSafe("factura-fecha");
    setTextSafe("view-factura-fecha", formatDateDisplay(dateVal));
    
    // Sync concepts
    setTextSafe("view-item1-es", getValueSafe("item1-desc-es") || "[Descripción en Español]");
    setTextSafe("view-item1-en", getValueSafe("item1-desc-en") || "[Description in English]");
    
    const isItem2Enabled = document.getElementById("enable-item2") && document.getElementById("enable-item2").checked;
    if (isItem2Enabled) {
        setTextSafe("view-item2-es", getValueSafe("item2-desc-es") || "[Descripción en Español]");
        setTextSafe("view-item2-en", getValueSafe("item2-desc-en") || "[Description in English]");
    }
}

// --- Save Invoice Form Action ---
function saveInvoiceForm() {
    const form = document.getElementById("invoice-form");
    if (form && !form.checkValidity()) {
        form.reportValidity();
        return;
    }

    const emisor = {
        nombre: getValueSafe("emisor-nombre"),
        nif: getValueSafe("emisor-nif"),
        direccion: getValueSafe("emisor-direccion")
    };

    const pago = {
        metodo: getValueSafe("pago-metodo"),
        banco: getValueSafe("pago-banco"),
        swift: getValueSafe("pago-swift"),
        iban: getValueSafe("pago-iban")
    };

    // Save preferences locally
    localStorage.setItem("facturagen_pref_emisor", JSON.stringify(emisor));
    localStorage.setItem("facturagen_pref_pago", JSON.stringify(pago));

    // Construct invoice items
    const items = [
        {
            descES: getValueSafe("item1-desc-es"),
            descEN: getValueSafe("item1-desc-en"),
            cantidad: getIntValueSafe("item1-cantidad", 1),
            valorUSD: getFloatValueSafe("item1-valor-usd", 0),
            cambio: getFloatValueSafe("item1-cambio", 1)
        }
    ];

    const isItem2Enabled = document.getElementById("enable-item2") && document.getElementById("enable-item2").checked;
    if (isItem2Enabled) {
        items.push({
            descES: getValueSafe("item2-desc-es"),
            descEN: getValueSafe("item2-desc-en"),
            cantidad: getIntValueSafe("item2-cantidad", 1),
            valorUSD: getFloatValueSafe("item2-valor-usd", 0),
            cambio: getFloatValueSafe("item2-cambio", items[0].cambio)
        });
    }

    const invoiceData = {
        id: currentEditingId || `inv-${Date.now()}`,
        numero: getValueSafe("factura-numero"),
        fecha: getValueSafe("factura-fecha"),
        estado: getValueSafe("factura-estado", "Pendiente"),
        emisor: emisor,
        pago: pago,
        receptor: {
            nombre: getValueSafe("receptor-nombre"),
            taxid: getValueSafe("receptor-taxid"),
            direccion: getValueSafe("receptor-direccion"),
            pais: getValueSafe("receptor-pais")
        },
        items: items,
        tasaIVA: getFloatValueSafe("iva-tasa", 0),
        tasaIRPF: getFloatValueSafe("irpf-tasa", 0)
    };

    if (currentEditingId === null) {
        invoices.push(invoiceData);
    } else {
        const idx = invoices.findIndex(i => i.id === currentEditingId);
        if (idx !== -1) {
            invoices[idx] = invoiceData;
        }
    }

    saveInvoicesToStorage();
    switchView("dashboard-view");
}

// --- Duplicate & Delete Operations ---
function editInvoice(id) {
    openEditor(id);
}

function duplicateInvoice(id) {
    const original = invoices.find(i => i.id === id);
    if (!original) return;

    // Deep copy
    const duplicate = JSON.parse(JSON.stringify(original));
    duplicate.id = `inv-${Date.now()}`;
    
    // Auto increment invoice number serial
    const match = duplicate.numero.match(/(\d+)-(\d+)/);
    if (match) {
        const nextSerial = parseInt(match[2]) + 1;
        duplicate.numero = `${match[1]}-${nextSerial.toString().padStart(3, '0')}`;
    } else {
        duplicate.numero += " (Copia)";
    }
    
    duplicate.fecha = new Date().toISOString().split('T')[0];
    duplicate.estado = "Pendiente";

    invoices.push(duplicate);
    saveInvoicesToStorage();
    renderDashboard();
}

function deleteInvoice(id) {
    if (confirm("¿Estás seguro de que deseas eliminar esta factura?")) {
        invoices = invoices.filter(i => i.id !== id);
        saveInvoicesToStorage();
        renderDashboard();
    }
}

// --- Global Window Bindings for Table Actions ---
window.editInvoice = editInvoice;
window.duplicateInvoice = duplicateInvoice;
window.deleteInvoice = deleteInvoice;

// Imprimir desde los reportes
window.printInvoiceDirect = function(id) {
    const inv = invoices.find(i => i.id === id);
    if (!inv) return;
    
    openEditor(id);
    
    // Delay to allow DOM rendering
    setTimeout(() => {
        window.print();
    }, 500);
};

// --- Universal Print/PDF Homologation ---
// All PDF buttons now use the native browser print engine which has been
// perfectly formatted via CSS @page for A4, ensuring 100% consistency.

window.downloadInvoicePDFDirect = function(id) {
    window.printInvoiceDirect(id);
};

// --- PDF Action from Form sidebar ---
function downloadPDFDirectly() {
    window.print();
}

// --- Import / Export Modal Controls ---
function openImportModal() {
    const modal = document.getElementById("import-modal");
    if (!modal) return;
    
    modal.classList.add("active");
    setValueSafe("file-input", "");
    setValueSafe("paste-textarea", "");
    
    const info = document.getElementById("file-info-container");
    if (info) info.classList.add("hidden");
    const drop = document.getElementById("drop-zone");
    if (drop) drop.classList.remove("hidden");
    const submit = document.getElementById("btn-import-submit");
    if (submit) submit.disabled = true;
    
    switchImportTab("file");
}

function closeImportModal() {
    const modal = document.getElementById("import-modal");
    if (modal) modal.classList.remove("active");
}

function switchImportTab(mode) {
    document.querySelectorAll(".modal-tab-btn").forEach(btn => btn.classList.remove("active"));
    document.querySelectorAll(".tab-content").forEach(c => c.classList.remove("active"));
    
    if (mode === "file") {
        const tab = document.getElementById("tab-btn-file");
        if (tab) tab.classList.add("active");
        const cont = document.getElementById("tab-content-file");
        if (cont) cont.classList.add("active");
        
        const fileInput = document.getElementById("file-input");
        const submit = document.getElementById("btn-import-submit");
        if (submit && fileInput) {
            submit.disabled = !fileInput.files.length;
        }
    } else {
        const tab = document.getElementById("tab-btn-paste");
        if (tab) tab.classList.add("active");
        const cont = document.getElementById("tab-content-paste");
        if (cont) cont.classList.add("active");
        
        const text = getValueSafe("paste-textarea").trim();
        const submit = document.getElementById("btn-import-submit");
        if (submit) {
            submit.disabled = text.length === 0;
        }
    }
}

function handleFileSelect() {
    const fileInput = document.getElementById("file-input");
    if (fileInput && fileInput.files.length > 0) {
        const file = fileInput.files[0];
        setTextSafe("file-name-display", `${file.name} (${(file.size/1024).toFixed(1)} KB)`);
        
        const drop = document.getElementById("drop-zone");
        if (drop) drop.classList.add("hidden");
        const info = document.getElementById("file-info-container");
        if (info) info.classList.remove("hidden");
        const submit = document.getElementById("btn-import-submit");
        if (submit) submit.disabled = false;
    }
}

// --- Process Import Action ---
function processImport() {
    const fileTab = document.getElementById("tab-btn-file");
    const isFileMode = fileTab ? fileTab.classList.contains("active") : true;
    
    if (isFileMode) {
        const fileInput = document.getElementById("file-input");
        if (!fileInput || fileInput.files.length === 0) return;
        
        if (!checkXLSXLoaded()) return;

        const file = fileInput.files[0];
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
                parseAndImportRawRows(jsonData);
            } catch (err) {
                console.error("Error reading file:", err);
                alert("Error al abrir o procesar el archivo Excel. Verifica el formato.");
            }
        };
        reader.readAsArrayBuffer(file);
    } else {
        const text = getValueSafe("paste-textarea");
        if (!text.trim()) return;
        
        const rows = text.split("\n").map(r => r.split("\t"));
        if (rows.length < 2) {
            alert("No hay suficientes datos. Asegúrate de incluir los encabezados de la tabla al copiar.");
            return;
        }
        
        const headers = rows[0].map(h => h.trim());
        const jsonData = [];
        
        for (let i = 1; i < rows.length; i++) {
            if (rows[i].length === 0 || (rows[i].length === 1 && rows[i][0] === "")) continue;
            
            const obj = {};
            headers.forEach((header, index) => {
                obj[header] = rows[i][index] !== undefined ? rows[i][index].trim() : "";
            });
            jsonData.push(obj);
        }
        
        parseAndImportRawRows(jsonData);
    }
}

// Map spreadsheet headers to JavaScript object structures
function parseAndImportRawRows(rows) {
    if (rows.length === 0) {
        alert("No se encontraron registros en el archivo o texto.");
        return;
    }

    const newInvoicesGrouped = {};

    try {
        rows.forEach(row => {
            const num = row["NumeroFactura"] || row["numero"] || row["NUMERO"];
            if (!num) return; // skip rows without invoice number

            const fecha = formatDateISO(row["FechaEmision"] || row["fecha"] || row["FECHA"]);
            const clientName = row["ClienteNombre"] || row["cliente"] || row["CLIENTE"] || "Cliente Importado";
            const clientTax = row["ClienteTaxID"] || row["taxid"] || row["TAXID"] || "";
            const clientDir = row["ClienteDireccion"] || row["direccion"] || row["DIRECCION"] || "";
            const clientPais = row["ClientePais"] || row["pais"] || row["PAIS"] || "ESTADOS UNIDOS / UNITED STATES";

            const descES = row["ConceptoES"] || row["concepto_es"] || row["CONCEPTO"] || "Servicio Prestado";
            const descEN = row["ConceptoEN"] || row["concepto_en"] || translateConcept(descES);

            const qty = parseInt(row["Cantidad"] || row["cantidad"]) || 1;
            const valUSD = parseFloat(row["ValorUSD"] || row["valor_usd"] || row["USD"]) || 0;
            const rate = parseFloat(row["TipoCambio"] || row["tipo_cambio"] || row["CAMBIO"]) || 0.9200;

            const tasaIVA = parseFloat(row["TasaIVA"] || row["iva"]) || 0;
            const tasaIRPF = parseFloat(row["TasaIRPF"] || row["irpf"]) || 0;

            const emisorObj = {
                nombre: row["EmisorNombre"] || DEFAULT_EMISOR.nombre,
                nif: row["EmisorNIF"] || DEFAULT_EMISOR.nif,
                direccion: row["EmisorDireccion"] || DEFAULT_EMISOR.direccion
            };

            const pagoObj = {
                metodo: row["PagoMetodo"] || DEFAULT_PAGO.metodo,
                banco: row["PagoBanco"] || DEFAULT_PAGO.banco,
                swift: row["PagoSwift"] || DEFAULT_PAGO.swift,
                iban: row["PagoIban"] || DEFAULT_PAGO.iban
            };

            const estado = row["Estado"] || row["estado"] || "Pendiente";

            const item = {
                descES: descES,
                descEN: descEN,
                cantidad: qty,
                valorUSD: valUSD,
                cambio: rate
            };

            if (!newInvoicesGrouped[num]) {
                newInvoicesGrouped[num] = {
                    id: `inv-${Date.now()}-${Math.random().toString(36).substr(2, 5)}`,
                    numero: num.toString(),
                    fecha: fecha,
                    estado: estado,
                    emisor: emisorObj,
                    pago: pagoObj,
                    receptor: {
                        nombre: clientName,
                        taxid: clientTax,
                        direccion: clientDir,
                        pais: clientPais
                    },
                    items: [item],
                    tasaIVA: tasaIVA,
                    tasaIRPF: tasaIRPF
                };
            } else {
                newInvoicesGrouped[num].items.push(item);
            }
        });

        const importedArray = Object.values(newInvoicesGrouped);
        if (importedArray.length === 0) {
            alert("No se pudieron parsear los datos. Comprueba que los encabezados de columnas coincidan.");
            return;
        }

        importedArray.forEach(imp => {
            const dupIdx = invoices.findIndex(i => i.numero === imp.numero);
            if (dupIdx !== -1) {
                invoices[dupIdx] = imp;
            } else {
                invoices.push(imp);
            }
        });

        saveInvoicesToStorage();
        closeImportModal();
        renderDashboard();
        alert(`¡Importación exitosa! Se cargaron ${importedArray.length} facturas.`);

    } catch (err) {
        console.error(err);
        alert("Ocurrió un error al procesar las filas. Revisa la consola.");
    }
}

// Convert formats to ISO date
function formatDateISO(dateVal) {
    if (!dateVal) return new Date().toISOString().split('T')[0];
    
    if (typeof dateVal === 'number') {
        const utc_days  = Math.floor(dateVal - 25569);
        const utc_value = utc_days * 86400;
        const date_info = new Date(utc_value * 1000);
        return date_info.toISOString().split('T')[0];
    }

    const str = dateVal.toString().trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
        return str;
    }
    
    const parts = str.split(/[-/]/);
    if (parts.length === 3) {
        if (parts[2].length === 4) {
            return `${parts[2]}-${parts[1].padStart(2, '0')}-${parts[0].padStart(2, '0')}`;
        }
        if (parts[0].length === 4) {
            return `${parts[0]}-${parts[1].padStart(2, '0')}-${parts[2].padStart(2, '0')}`;
        }
    }
    
    return new Date().toISOString().split('T')[0];
}

// --- Excel Export & Template Generation ---
function downloadExcelTemplate() {
    if (!checkXLSXLoaded()) return;

    const headers = [
        "NumeroFactura", "FechaEmision", "ClienteNombre", "ClienteTaxID", "ClienteDireccion", "ClientePais",
        "ConceptoES", "ConceptoEN", "Cantidad", "ValorUSD", "TipoCambio", "TasaIVA", "TasaIRPF",
        "EmisorNombre", "EmisorNIF", "EmisorDireccion", "PagoMetodo", "PagoBanco", "PagoSwift", "PagoIban", "Estado"
    ];

    const demoRow = [
        "2026-001", "2026-08-31", "Nombre de la Contadora / Empresa en USA", "Tax ID de la empresa en Florida", "Dirección Completa de la Empresa en Florida, USA", "ESTADOS UNIDOS / UNITED STATES",
        "Servicios online de soporte administrativo y bookkeeping correspondientes al mes de agosto 2026.", "", "1", "800.00", "0.9200", "0", "0",
        DEFAULT_EMISOR.nombre, DEFAULT_EMISOR.nif, DEFAULT_EMISOR.direccion,
        DEFAULT_PAGO.metodo, DEFAULT_PAGO.banco, DEFAULT_PAGO.swift, DEFAULT_PAGO.iban, "Pagada"
    ];

    const data = [headers, demoRow];
    
    const worksheet = XLSX.utils.aoa_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Plantilla FacturaGen");
    
    XLSX.writeFile(workbook, "Plantilla_Facturas.xlsx");
}

function exportAllToExcel() {
    if (!checkXLSXLoaded()) return;

    if (invoices.length === 0) {
        alert("No hay facturas registradas para exportar.");
        return;
    }

    const rows = [];
    invoices.forEach(inv => {
        const items = inv.items || [];
        items.forEach(item => {
            rows.push({
                NumeroFactura: inv.numero || "",
                FechaEmision: inv.fecha || "",
                ClienteNombre: (inv.receptor && inv.receptor.nombre) || "",
                ClienteTaxID: (inv.receptor && inv.receptor.taxid) || "",
                ClienteDireccion: (inv.receptor && inv.receptor.direccion) || "",
                ClientePais: (inv.receptor && inv.receptor.pais) || "",
                ConceptoES: item.descES || "",
                ConceptoEN: item.descEN || "",
                Cantidad: item.cantidad !== undefined ? item.cantidad : 1,
                ValorUSD: item.valorUSD !== undefined ? item.valorUSD : 0,
                TipoCambio: item.cambio !== undefined ? item.cambio : 1,
                TasaIVA: inv.tasaIVA !== undefined ? inv.tasaIVA : 0,
                TasaIRPF: inv.tasaIRPF !== undefined ? inv.tasaIRPF : 0,
                EmisorNombre: (inv.emisor && inv.emisor.nombre) || "",
                EmisorNIF: (inv.emisor && inv.emisor.nif) || "",
                EmisorDireccion: (inv.emisor && inv.emisor.direccion) || "",
                PagoMetodo: (inv.pago && inv.pago.metodo) || "",
                PagoBanco: (inv.pago && inv.pago.banco) || "",
                PagoSwift: (inv.pago && inv.pago.swift) || "",
                PagoIban: (inv.pago && inv.pago.iban) || "",
                Estado: inv.estado || "Pendiente"
            });
        });
    });

    const worksheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Registro Facturas");
    
    XLSX.writeFile(workbook, "Reporte_Facturas_FacturaGen.xlsx");
}
