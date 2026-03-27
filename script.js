/* --- DOM references --- */
const $ = id => document.getElementById(id);
const excelInput = $('excelInput');
const extractBtn = $('extractBtn');
const assetContainer = $('assetContainer');
const assetModal = $('assetModal');
const modalTitle = $('modalTitle');
const assetIdInput = $('assetId');
const assetFullDesc = $('assetFullDesc');
const engineerReport = $('engineerReport');
const attachmentsDiv = $('attachments');
const attachFromFilesBtn = $('attachFromFilesBtn');
const closeAssetBtn = $('closeAssetBtn');
const saveAssetBtn = $('saveAssetBtn');
const clearAttachmentsBtn = $('clearAttachments');
const savedInfo = $('savedInfo');
const filePickerModal = $('filePickerModal');
const filePickerInput = $('filePickerInput');
const filePickerGrid = $('filePickerGrid');
const attachSelected = $('attachSelected');
const closeFilePicker = $('closeFilePicker');
const cancelFilePicker = $('cancelFilePicker');
const exportAllBtn = $('exportAllBtn');
const importDafBtn = $('importDafBtn');
const importDafInput = $('importDafInput');
const sendEmailBtn = $('sendEmailBtn');
const clearAllBtn = $('clearAllBtn');
const scanOcrBtn = $('scanOcrBtn');
const exportImageBtn = $('exportImageBtn');
const ocrModal = $('ocrModal');
const ocrVideo = $('ocrVideo');
const ocrStatus = $('ocrStatus');
const closeOcrBtn = $('closeOcrBtn');
const openCamera = $('openCamera');
const takePhoto = $('takePhoto');
const stopCamera = $('stopCamera');
const cameraView = $('cameraView');

/* App state */
let assetsMap = {};
let currentAsset = null;
let cameraStream = null;
let ocrStream = null;
let isScanning = false;

/* regex */
const assetRegex = /[A-Z]{0,4}\d{2,6}/gi;

/* safe event hookup */
function bindIf(el, ev, fn) { if (el) el.addEventListener(ev, fn); }

/* enable extract button */
bindIf(excelInput, 'change', () => { extractBtn.disabled = !excelInput.files.length; });

/* Extract handler */
bindIf(extractBtn, 'click', () => {
    const file = excelInput.files && excelInput.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
            assetsMap = {};
            if (!rows.length) { assetContainer.innerHTML = '<div class="muted">Sheet empty.</div>'; return; }

            function findAssetColumnIndex(rows) {
                const header = rows[0].map(c => String(c).trim());
                for (let i=0;i<header.length;i++){
                    const h = header[i].toLowerCase();
                    if (/asset\s*no|asset\s*id|asset\s*number|assetno|assetid|asset/i.test(h)) return i;
                }
                const counts = new Array(rows[0].length).fill(0);
                for (let r=0;r<rows.length;r++){
                    for (let c=0;c<rows[r].length;c++){
                        const cell = String(rows[r][c]).trim();
                        if (!cell) continue;
                        const m = cell.match(assetRegex);
                        if (m) counts[c] += m.length;
                    }
                }
                let max=0, idx=-1;
                for (let i=0;i<counts.length;i++){ if (counts[i]>max){ max=counts[i]; idx=i; } }
                if (idx>=0 && max>0) return idx;
                return -1;
            }

            const assetColIndex = findAssetColumnIndex(rows);
            rows.forEach((row, rIdx) => {
                if (rIdx === 0 && assetColIndex >= 0) {
                    const headerCell = String(row[assetColIndex] || '').trim();
                    if (/asset\s*no|asset\s*id|asset\s*number|assetno|assetid|asset/i.test(headerCell.toLowerCase())) return;
                }
                if (assetColIndex >= 0) {
                    const cell = String(row[assetColIndex] || '').trim();
                    if (!cell) return;
                    const matches = cell.match(assetRegex);
                    if (!matches) return;
                    matches.forEach(m => {
                        const key = m.toUpperCase();
                        const descParts = [];
                        for (let j=0;j<row.length;j++){ if (j===assetColIndex) continue; const rcell=String(row[j]).trim(); if (rcell) descParts.push(rcell); }
                        const description = descParts.join(' | ') || row.map(c=>String(c).trim()).filter(Boolean).join(' | ');
                        if (!assetsMap[key]) assetsMap[key] = { description, report:'', attachments:[] };
                        else if (!assetsMap[key].description) assetsMap[key].description = description;
                    });
                } else {
                    for (let i=0;i<row.length;i++){
                        const cell = String(row[i]).trim();
                        if (!cell) continue;
                        const matches = cell.match(assetRegex);
                        if (!matches) continue;
                        matches.forEach(m => {
                            const key = m.toUpperCase();
                            let descParts = [];
                            for (let j=0;j<row.length;j++){ if (j===i) continue; const rcell=String(row[j]).trim(); if (rcell) descParts.push(rcell); }
                            const description = descParts.join(' | ') || row.map(c=>String(c).trim()).filter(Boolean).join(' | ');
                            if (!assetsMap[key]) assetsMap[key] = { description, report:'', attachments:[] };
                            else if (!assetsMap[key].description) assetsMap[key].description = description;
                        });
                    }
                }
            });
            renderAssetButtons();
        } catch (err) {
            alert('Error parsing Excel file: ' + err.message);
        }
    };
    reader.readAsArrayBuffer(file);
});

/* Categorised render + Color Logic + 3 per row */
function renderAssetButtons(){
    const keys = Object.keys(assetsMap);
    if (!keys.length) { assetContainer.innerHTML = '<div class="muted">No assets found in sheet.</div>'; return; }
    keys.sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));

    const categories = {
        "15xx": k => /^\D*15\d{2}$/.test(k),
        "20xx": k => /^\D*20\d{2}$/.test(k),
        "25xx": k => /^\D*25\d{2}$/.test(k),
        "30xx": k => /^\D*30\d{2}$/.test(k),
        "34xx": k => /^\D*34\d{2}$/.test(k),
        "LT": k => /^LT/i.test(k),
        "Other": k => true
    };

    const grouped = {};
    for (const [label, fn] of Object.entries(categories)) grouped[label] = keys.filter(fn);

    assetContainer.innerHTML = '';
    for (const [cat, ids] of Object.entries(grouped)){
        if (!ids.length) continue;
        const block = document.createElement('div'); block.className='categoryBlock'; block.style.marginBottom='16px';
        const title = document.createElement('div'); title.className='categoryTitle'; title.textContent = cat; block.appendChild(title);
        const grid = document.createElement('div'); grid.className='assetGrid';

        ids.forEach(assetId => {
            const btn = document.createElement('button'); 
            btn.className = 'assetBtn'; 
            btn.textContent = assetId;

            // --- COLOR LOGIC ---
            const letterPart = assetId.replace(/\d.*/, '').toUpperCase();
            if(letterPart.length >= 2 && letterPart !== '') {
                btn.classList.add('custom'); // Metroline / Custom Color
            } else {
                btn.classList.add('std');    // Standard Green
            }

            btn.addEventListener('click', () => openAssetModal(assetId));
            grid.appendChild(btn);
        });

        block.appendChild(grid);
        assetContainer.appendChild(block);
    }
}

/* Open asset modal and populate */
function openAssetModal(assetId){
    currentAsset = assetId;
    const data = assetsMap[assetId] || { description:'', report:'', attachments:[] };
    if (modalTitle) modalTitle.textContent = `Asset: ${assetId}`;
    if (assetIdInput) assetIdInput.value = assetId;
    if (assetFullDesc) assetFullDesc.value = data.description || '';
    if (engineerReport) engineerReport.value = data.report || '';
    if (attachmentsDiv) {
        attachmentsDiv.innerHTML = '';
        (data.attachments || []).forEach((att, idx) => addAttachmentThumbnail(att.url, att.name, idx));
    }
    if (savedInfo) savedInfo.textContent = `Attachments: ${(data.attachments||[]).length}`;
    if (assetModal) showModal(assetModal);
}

/* modal show/hide */
function showModal(el){ if (!el) return; el.classList.add('show'); el.setAttribute('aria-hidden','false'); document.body.style.overflow='hidden'; }
function hideModal(el){ if (!el) return; el.classList.remove('show'); el.setAttribute('aria-hidden','true'); document.body.style.overflow=''; }

/* attachments UI */
function addAttachmentThumbnail(url, name, idxOverride){
    if (!attachmentsDiv) return;
    const wrap = document.createElement('div'); wrap.className='thumbBox';
    const img = document.createElement('img'); img.className='thumb'; img.src = url; img.alt = name || 'attachment';
    const rem = document.createElement('button'); rem.className='thumbRemove'; rem.textContent='✕'; rem.title='Remove this image';
    rem.addEventListener('click', ()=>{
        const list = assetsMap[currentAsset] && assetsMap[currentAsset].attachments ? assetsMap[currentAsset].attachments : [];
        const idx = list.findIndex(a=>a.url===url && a.name===name);
        if (idx>=0) list.splice(idx,1);
        if (attachmentsDiv.contains(wrap)) attachmentsDiv.removeChild(wrap);
        if (savedInfo) savedInfo.textContent = `Attachments: ${list.length}`;
    });
    wrap.appendChild(img); wrap.appendChild(rem); attachmentsDiv.appendChild(wrap);
}

/* Save asset button */
bindIf(saveAssetBtn,'click', ()=>{
    if (!currentAsset) return alert('No asset open.');
    if (!assetsMap[currentAsset]) assetsMap[currentAsset] = { description:'', report:'', attachments:[] };
    assetsMap[currentAsset].description = assetFullDesc ? assetFullDesc.value : assetsMap[currentAsset].description;
    assetsMap[currentAsset].report = engineerReport ? engineerReport.value : assetsMap[currentAsset].report;
    if (savedInfo) savedInfo.textContent = `Attachments: ${assetsMap[currentAsset].attachments.length}`;
    alert(`Saved ${currentAsset} (attachments: ${assetsMap[currentAsset].attachments.length}) — ready for upload/rename.`);
    saveToLocal();
});

/* Clear attachments */
bindIf(clearAttachmentsBtn,'click', ()=>{
    if (!currentAsset) return;
    if (!assetsMap[currentAsset]) assetsMap[currentAsset] = { description:'', report:'', attachments:[] };
    assetsMap[currentAsset].attachments = [];
    if (attachmentsDiv) attachmentsDiv.innerHTML = '';
    if (savedInfo) savedInfo.textContent = 'Attachments cleared';
    saveToLocal();
});

/* Close modal */
bindIf(closeAssetBtn,'click', ()=>{ hideModal(assetModal); stopCamera(); });

/* File picker open/close */
bindIf(attachFromFilesBtn,'click', ()=>{ if (filePickerGrid) filePickerGrid.innerHTML=''; if (filePickerInput) filePickerInput.value=''; showModal(filePickerModal); });
bindIf(closeFilePicker,'click', ()=> hideModal(filePickerModal));
bindIf(cancelFilePicker,'click', ()=> hideModal(filePickerModal));

/* File picker change: show cards */
bindIf(filePickerInput,'change', (ev)=>{
    const files = Array.from(ev.target.files || []);
    if (filePickerGrid) filePickerGrid.innerHTML = '';
    files.forEach((file, idx)=>{
        const reader = new FileReader();
        reader.onload = (e)=>{
            const card = document.createElement('div'); card.className='fileCard';
            card.innerHTML = `<img src="${e.target.result}" alt="preview"><div class="fileCheckbox"><input type="checkbox" data-idx="${idx}" /> Select</div>`;
            if (filePickerGrid) filePickerGrid.appendChild(card);
        };
        reader.readAsDataURL(file);
    });
});

/* Attach selected */
bindIf(attachSelected,'click', ()=>{
    if (!currentAsset) return;
    const checks = Array.from(filePickerGrid.querySelectorAll('input[type="checkbox"]:checked'));
    checks.forEach(ch => {
        const idx = parseInt(ch.getAttribute('data-idx'));
        const file = filePickerInput.files[idx];
        const reader = new FileReader();
        reader.onload = (e)=>{
            if (!assetsMap[currentAsset].attachments) assetsMap[currentAsset].attachments = [];
            assetsMap[currentAsset].attachments.push({ name:file.name, url:e.target.result });
            addAttachmentThumbnail(e.target.result, file.name);
            if (savedInfo) savedInfo.textContent = `Attachments: ${assetsMap[currentAsset].attachments.length}`;
        };
        reader.readAsDataURL(file);
    });
    hideModal(filePickerModal);
    saveToLocal();
});

/* Camera functions */
bindIf(openCamera,'click', async ()=>{
    try {
        cameraStream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } });
        cameraView.srcObject = cameraStream;
        cameraView.style.display = 'block';
        takePhoto.style.display = 'inline-block';
        stopCamera.style.display = 'inline-block';
    } catch(err){
        alert('Cannot access camera: '+err.message);
    }
});
bindIf(takePhoto,'click', ()=>{
    const canvas = document.createElement('canvas');
    canvas.width = cameraView.videoWidth; canvas.height = cameraView.videoHeight;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(cameraView, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/png');
    if (!assetsMap[currentAsset].attachments) assetsMap[currentAsset].attachments = [];
    assetsMap[currentAsset].attachments.push({ name:'photo_'+Date.now()+'.png', url:dataUrl });
    addAttachmentThumbnail(dataUrl, 'photo');
    if (savedInfo) savedInfo.textContent = `Attachments: ${assetsMap[currentAsset].attachments.length}`;
    saveToLocal();
});
function stopCamera(){
    if (cameraStream) cameraStream.getTracks().forEach(t => t.stop());
    cameraView.style.display = 'none';
    takePhoto.style.display = 'none';
    stopCamera.style.display = 'none';
}
bindIf(stopCamera,'click', stopCamera);

/* Export / Import */
bindIf(exportAllBtn,'click', ()=>{
    const blob = new Blob([JSON.stringify(assetsMap)], {type:'application/json'});
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href=url; a.download='assets.daf'; a.click();
    URL.revokeObjectURL(url);
});
bindIf(importDafBtn,'click', ()=> importDafInput.click());
bindIf(importDafInput,'change', (e)=>{
    const file = e.target.files[0]; if(!file) return;
    const reader = new FileReader();
    reader.onload = ()=>{ assetsMap = JSON.parse(reader.result); renderAssetButtons(); alert('Imported OK'); };
    reader.readAsText(file);
});

/* Send Email (mailto draft) */
bindIf(sendEmailBtn,'click', ()=>{
    const dataStr = encodeURIComponent(JSON.stringify(assetsMap));
    window.location.href = `mailto:support@example.com?subject=Asset Data&body=${dataStr}`;
});

/* Clear All Button */
bindIf(clearAllBtn,'click', ()=>{
    if(confirm('Clear ALL data?')){
        assetsMap = {};
        assetContainer.innerHTML = '<div class="muted">After extraction, asset buttons will appear here.</div>';
        localStorage.removeItem('assetData');
    }
});

/* Local

/* Local Storage */
function saveToLocal(){
    try { localStorage.setItem('assetData', JSON.stringify(assetsMap)); } catch(e){}
}
function loadLocal(){
    const raw = localStorage.getItem('assetData');
    if (raw) assetsMap = JSON.parse(raw);
}
loadLocal();

/* --- EXPORT AS IMAGE --- */
bindIf(exportImageBtn, 'click', () => {
    if (!currentAsset) return;
    
    // Create a temporary container to render the content
    const tempDiv = document.createElement('div');
    tempDiv.style.cssText = 'position:absolute; left:-9999px; top:0; width:800px; background:#fff; padding:20px; font-family:Arial,sans-serif;';
    
    const data = assetsMap[currentAsset];
    let content = `
        <h2>Asset Report: ${currentAsset}</h2>
        <p><strong>Description:</strong><br>${data.description || ''}</p>
        <p><strong>Report:</strong><br>${data.report || ''}</p>
        <hr>
        <h3>Attachments:</h3>
        <div style="display:flex; gap:10px; flex-wrap:wrap;">
    `;
    
    if (data.attachments && data.attachments.length > 0) {
        data.attachments.forEach(att => {
            content += `<div><img src="${att.url}" style="width:150px; height:auto; border:1px solid #ccc;"></div>`;
        });
    } else {
        content += '<p>No attachments</p>';
    }
    
    content += `</div>`;
    tempDiv.innerHTML = content;
    document.body.appendChild(tempDiv);

    // Use html2canvas logic (built-in method)
    html2canvas(tempDiv).then(canvas => {
        const link = document.createElement('a');
        link.download = `Asset_${currentAsset}.png`;
        link.href = canvas.toDataURL('image/png');
        link.click();
        document.body.removeChild(tempDiv);
    });
});

/* --- OCR SCANNER FUNCTIONS --- */
bindIf(scanOcrBtn, 'click', startOcrScan);
bindIf(closeOcrBtn, 'click', stopOcrScan);

async function startOcrScan(){
    if (!assetsMap || Object.keys(assetsMap).length === 0) {
        alert('Please extract assets from Excel first!');
        return;
    }
    showModal(ocrModal);
    try {
        ocrStream = await navigator.mediaDevices.getUserMedia({ 
            video: { facingMode: "environment" } 
        });
        ocrVideo.srcObject = ocrStream;
        isScanning = true;
        processOcrFrame();
    } catch (err) {
        alert('Cannot start camera: ' + err.message);
        stopOcrScan();
    }
}

function stopOcrScan(){
    isScanning = false;
    if (ocrStream) ocrStream.getTracks().forEach(t => t.stop());
    hideModal(ocrModal);
}

async function processOcrFrame(){
    if (!isScanning) return;

    const video = ocrVideo;
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    canvas.width = video.videoWidth;
    canvas.height = video.videoHeight;
    ctx.drawImage(video, 0, 0, canvas.width, canvas.height);

    try {
        const { data: { text } } = await Tesseract.recognize(canvas, 'eng');
        const found = text.match(assetRegex);
        
        if (found) {
            for (const match of found) {
                const id = match.toUpperCase();
                if (assetsMap[id]) {
                    ocrStatus.textContent = `MATCHED: ${id}`;
                    // AUTO CLICK THE BUTTON
                    stopOcrScan();
                    openAssetModal(id);
                    return;
                }
            }
            ocrStatus.textContent = 'Scanning... No match yet';
        }
    } catch (e) {}

    // Scan again in 1 second
    setTimeout(processOcrFrame, 500);
}
// Updated file input change handler to enable Extract button
const fileInput = document.getElementById('fileInput');
const extractButton = document.getElementById('extractButton');

fileInput.addEventListener('change', function() {
    if (fileInput.files.length > 0) {
        extractButton.disabled = false; // Enable Extract button
    } else {
        extractButton.disabled = true; // Disable Extract button
    }
});

// Initial state
extractButton.disabled = true; // Ensure button is disabled on load
