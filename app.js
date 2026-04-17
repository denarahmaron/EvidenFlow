// ── STATE ────────────────────────────────────────────────────────────────────
let docxBuf   = null;
let docxName  = '';
let fileType  = null;  // 'docx' atau 'xlsx'
let SECS      = [];   // parsed from docx: [{name, slots, ti, si, cx, cy, emptyCells[]}]
let store     = [];   // store[i] = array of null|{dataUrl,type}
let activeSec = null;

// ── DOCX UPLOAD ──────────────────────────────────────────────────────────────
document.getElementById('docxFile').addEventListener('change', async e => {
  const f = e.target.files[0];
  if (!f) return;
  e.target.value = '';
  await loadDocx(f);
});

// Drag & drop on drop zone
const dz = document.getElementById('dropZone');
dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag'); });
dz.addEventListener('dragleave', () => dz.classList.remove('drag'));
dz.addEventListener('drop', async e => {
  e.preventDefault(); dz.classList.remove('drag');
  const f = e.dataTransfer.files[0];
  if (!f || (!f.name.endsWith('.docx') && !f.name.endsWith('.xlsx'))) { 
    showToast('Harus file .docx atau .xlsx!', 'err'); return; 
  }
  await loadDocx(f);
});

async function loadDocx(file) {
  // Show parsing screen
  document.getElementById('uploadScreen').style.display   = 'none';
  document.getElementById('parsingScreen').style.display  = 'flex';
  document.getElementById('appLayout').style.display      = 'none';

  try {
    docxBuf  = await file.arrayBuffer();
    docxName = file.name;
    fileType = file.name.endsWith('.xlsx') ? 'xlsx' : 'docx';

    // Parse sections based on file type
    if (fileType === 'xlsx') {
      SECS = await parseExcelSections(docxBuf);
    } else {
      SECS = await parseDocxSections(docxBuf);
    }
    store = SECS.map(s => new Array(s.slots).fill(null));
    activeSec = null;

    // Switch UI
    document.getElementById('parsingScreen').style.display = 'none';
    document.getElementById('appLayout').style.display     = 'flex';
    document.getElementById('beforeUpload').style.display  = 'none';
    document.getElementById('afterUpload').style.display   = 'flex';
    document.getElementById('docxNameSpan').textContent    = file.name;

    buildSidebar();
    const label = fileType === 'xlsx' ? 'LOP' : 'seksi';
    showToast(`✅ ${SECS.length} ${label} terdeteksi dari dokumen`, 'ok');

  } catch(err) {
    console.error(err);
    document.getElementById('uploadScreen').style.display  = 'flex';
    document.getElementById('parsingScreen').style.display = 'none';
    showToast('❌ Gagal membaca file: ' + err.message, 'err');
  }
}

function resetAll() {
  docxBuf = null; docxName = ''; fileType = null; SECS = []; store = []; activeSec = null;
  document.getElementById('uploadScreen').style.display   = 'flex';
  document.getElementById('parsingScreen').style.display  = 'none';
  document.getElementById('appLayout').style.display      = 'none';
  document.getElementById('beforeUpload').style.display   = 'flex';
  document.getElementById('afterUpload').style.display    = 'none';
  document.getElementById('dlBtn').disabled = true;
  document.getElementById('dlBtn').className = 'dl-btn';
}

// ── PARSE DOCX SECTIONS ───────────────────────────────────────────────────────
async function parseDocxSections(buf) {
  const zip    = await JSZip.loadAsync(buf);
  const docXml = await zip.file('word/document.xml').async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(docXml, 'application/xml');
  const W      = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  const tables = Array.from(xmlDoc.getElementsByTagNameNS(W, 'tbl'));
  const sections = [];

  tables.forEach((tbl, ti) => {
    const rows      = Array.from(tbl.getElementsByTagNameNS(W, 'tr'));
    const gridEl    = tbl.getElementsByTagNameNS(W, 'gridCol');
    const colWidths = Array.from(gridEl).map(c => parseInt(c.getAttributeNS(W, 'w') || c.getAttribute('w:w') || 0));
    const numCols   = colWidths.length || 1;
    // cx = col_avg_dxa * 635, cy = cx * (4/3) for portrait
    const avgW      = colWidths.reduce((a,b)=>a+b,0) / numCols;
    const cx        = Math.round(avgW * 635);
    const cy        = Math.round(cx * (4/3));

    // Walk rows: identify sub-headers and photo rows
    let curName      = null;
    let photoRowBuf  = [];
    let subIdx       = 0;

    const flushSection = () => {
      if (curName && photoRowBuf.length > 0) {
        // collect empty cell paragraphs from photo rows
        const emptyCells = [];
        photoRowBuf.forEach(row => {
          Array.from(row.getElementsByTagNameNS(W,'tc')).forEach(cell => {
            const hasText = Array.from(cell.getElementsByTagNameNS(W,'t')).some(t=>t.textContent.trim());
            if (!hasText) {
              const paras = cell.getElementsByTagNameNS(W,'p');
              if (paras.length) emptyCells.push(paras[0]);
            }
          });
        });
        if (emptyCells.length > 0) {
          sections.push({ name: curName, slots: emptyCells.length, ti, si: subIdx, cx, cy, emptyCells });
          subIdx++;
        }
      }
      photoRowBuf = [];
    };

    rows.forEach(row => {
      const cells   = Array.from(row.getElementsByTagNameNS(W,'tc'));
      const rowText = cells.map(c =>
        Array.from(c.getElementsByTagNameNS(W,'t')).map(t=>t.textContent).join('')
      );
      const nonEmpty = rowText.filter(t=>t.trim());
      const allEmpty = rowText.every(t=>!t.trim());

      // Detect header: single cell spanning all columns (gridSpan = numCols) or only 1 cell
      const firstCell  = cells[0];
      const tcPr       = firstCell ? firstCell.getElementsByTagNameNS(W,'tcPr')[0] : null;
      const gsEl       = tcPr ? tcPr.getElementsByTagNameNS(W,'gridSpan')[0] : null;
      const span       = gsEl ? parseInt(gsEl.getAttributeNS(W,'val') || gsEl.getAttribute('w:val') || 1) : 1;
      const isHeader   = nonEmpty.length > 0 && (span >= numCols || cells.length === 1);

      if (isHeader) {
        flushSection();
        curName = nonEmpty[0].trim();
      } else if (allEmpty) {
        photoRowBuf.push(row);
      }
      // rows with text but not a spanning header = sub-label rows, skip
    });
    flushSection();
  });

  return sections;
}

// ── PARSE EXCEL SECTIONS (LOP) ─────────────────────────────────────────────────
async function parseExcelSections(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
  
  if (data.length < 2) return [];
  
  // Find header row - look for columns: No, Nama LOP, Eviden 1, Eviden 2, Eviden 3
  let headerRow = -1;
  let colIndices = { no: -1, namaLop: -1, eviden1: -1, eviden2: -1, eviden3: -1 };
  
  for (let i = 0; i < Math.min(10, data.length); i++) {
    const row = data[i];
    if (!row) continue;
    
    for (let j = 0; j < row.length; j++) {
      const val = String(row[j] || '').toLowerCase().trim();
      if (val === 'no' || val === 'no.') colIndices.no = j;
      else if (val.includes('nama lop') || val === 'lop') colIndices.namaLop = j;
      else if (val === 'eviden 1' || val === 'eviden1') colIndices.eviden1 = j;
      else if (val === 'eviden 2' || val === 'eviden2') colIndices.eviden2 = j;
      else if (val === 'eviden 3' || val === 'eviden3') colIndices.eviden3 = j;
    }
    
    // Check if we found enough columns
    if (colIndices.namaLop >= 0 && colIndices.eviden1 >= 0) {
      headerRow = i;
      break;
    }
  }
  
  if (headerRow < 0) {
    // Default: assume first row is header with columns: A=No, B=Nama LOP, C=Eviden1, D=Eviden2, E=Eviden3
    colIndices = { no: 0, namaLop: 1, eviden1: 2, eviden2: 3, eviden3: 4 };
    headerRow = 0;
  }
  
  const sections = [];
  const slots = 3; // Eviden 1, 2, 3
  
  // Parse data rows (skip header)
  for (let i = headerRow + 1; i < data.length; i++) {
    const row = data[i];
    if (!row) continue;
    
    const namaLop = row[colIndices.namaLop];
    if (!namaLop || String(namaLop).trim() === '') continue;
    
    sections.push({
      name: String(namaLop).trim(),
      no: row[colIndices.no] || '',
      slots: slots,
      rowIndex: i,
      colIndices: { ...colIndices }
    });
  }
  
  return sections;
}

// ── SIDEBAR ──────────────────────────────────────────────────────────────────
function buildSidebar() {
  const list = document.getElementById('sidebarList');
  list.innerHTML = '';
  SECS.forEach((sec, i) => {
    const n  = store[i].filter(Boolean).length;
    const el = document.createElement('div');
    el.className = 'sec-item' + (i===activeSec?' active':'') + (n===sec.slots&&n>0?' done':'');
    el.onclick = () => openSec(i);
    const dots = store[i].map(v=>`<div class="dot${v?' on':''}"></div>`).join('');
    const displayName = fileType === 'xlsx' ? (sec.no ? `${sec.no}. ${sec.name}` : sec.name) : sec.name;
    el.innerHTML = `<div class="sec-num">${String(i+1).padStart(2,'0')}</div>
      <div class="sec-name">${displayName}</div>
      <div class="sec-dots">${dots}</div>`;
    list.appendChild(el);
  });
  const tot = SECS.reduce((a,s)=>a+s.slots,0);
  const fil = store.reduce((a,arr)=>a+arr.filter(Boolean).length,0);
  
  // Update sidebar header based on file type
  const sidebarHd = document.querySelector('.sidebar-hd');
  if (sidebarHd) {
    const label = fileType === 'xlsx' ? 'Daftar LOP' : 'Seksi Foto';
    sidebarHd.innerHTML = `${label}<div class="badge" id="totalBadge">${fil} / ${tot}</div>`;
  }
  
  const dlBtn = document.getElementById('dlBtn');
  dlBtn.disabled = fil === 0;
  dlBtn.className = fil > 0 ? 'dl-btn ready' : 'dl-btn';
}

// ── OPEN SECTION ─────────────────────────────────────────────────────────────
function openSec(idx) {
  activeSec = idx;
  document.getElementById('welcomeSec').style.display = 'none';
  const area = document.getElementById('photoArea');
  area.style.display = 'block';
  renderPhotoArea(idx);
  buildSidebar();
}

function renderPhotoArea(idx) {
  const sec  = SECS[idx];
  const imgs = store[idx];
  const area = document.getElementById('photoArea');
  area.innerHTML = '';

  const wrapper = document.createElement('div');
  wrapper.className = 'photo-wrapper';
  area.appendChild(wrapper);

  const hd = document.createElement('div');
  hd.className = 'sec-hd';
  const hdLeft = document.createElement('div');
  const n = imgs.filter(Boolean).length;
  const title = fileType === 'xlsx' ? `${sec.no ? sec.no + '. ' : ''}${sec.name}` : sec.name;
  hdLeft.innerHTML = `<h2>${title}</h2><div class="sub" id="secSub">${n} / ${sec.slots} evidens terisi</div>`;
  const bulkBtn = document.createElement('button');
  bulkBtn.className = 'bulk-btn';
  bulkBtn.innerHTML = '📁 Upload Semua';
  bulkBtn.onclick = () => doBulk(idx);
  hd.appendChild(hdLeft);
  hd.appendChild(bulkBtn);
  wrapper.appendChild(hd);

  const numCols = sec.slots === 1 ? 1 : sec.slots === 2 ? 2 : sec.slots === 4 ? 2 : 3;
  const cols = `cols-${numCols}`;
  const grid = document.createElement('div');
  grid.className = `photo-grid ${cols}`;
  grid.id = 'photoGrid';
  wrapper.appendChild(grid);
  imgs.forEach((_, si) => grid.appendChild(makeSlot(idx, si)));
}

function makeSlot(secIdx, slotIdx) {
  const img  = store[secIdx][slotIdx];
  const slot = document.createElement('div');
  slot.className = 'photo-slot' + (img ? ' filled' : '');
  slot.id = `s_${secIdx}_${slotIdx}`;

  if (img) {
    const imgEl = document.createElement('img');
    imgEl.src = img.dataUrl;
    const ov = document.createElement('div');
    ov.className = 'photo-ov';
    ov.innerHTML = '<span style="font-size:1.2rem">🔄</span><span>Ganti foto</span>';
    const del = document.createElement('button');
    del.className = 'del-btn'; del.textContent = '✕';
    del.onclick = e => { e.stopPropagation(); delSlot(secIdx, slotIdx); };
    slot.appendChild(imgEl); slot.appendChild(ov); slot.appendChild(del);
  } else {
    const label = fileType === 'xlsx' ? `Eviden ${slotIdx + 1}` : `FOTO ${slotIdx + 1}`;
    slot.innerHTML = `<div class="slot-num">${label}</div>
      <div class="slot-icon">📷</div>
      <div class="slot-cta">Klik untuk upload</div>`;
  }
  slot.onclick = e => { if(e.target.classList.contains('del-btn')) return; pickOne(secIdx, slotIdx); };
  return slot;
}

function refreshSlot(secIdx, slotIdx) {
  const old = document.getElementById(`s_${secIdx}_${slotIdx}`);
  if (old) old.replaceWith(makeSlot(secIdx, slotIdx));
  const n = store[secIdx].filter(Boolean).length;
  const sub = document.getElementById('secSub');
  if (sub) {
    const unit = fileType === 'xlsx' ? 'evidens' : 'foto';
    sub.textContent = `${n} / ${SECS[secIdx].slots} ${unit} terisi`;
  }
  buildSidebar();
}

function delSlot(secIdx, slotIdx) {
  store[secIdx][slotIdx] = null;
  refreshSlot(secIdx, slotIdx);
}

// ── FILE PICKERS ─────────────────────────────────────────────────────────────
function pickOne(secIdx, slotIdx) {
  const inp = mkFileInput(false);
  inp.addEventListener('change', async () => {
    const f = inp.files[0];
    document.body.removeChild(inp);
    if (!f) return;
    store[secIdx][slotIdx] = { dataUrl: await toDataUrl(f), type: f.type||'image/jpeg' };
    refreshSlot(secIdx, slotIdx);
    showToast(`✅ Foto ${slotIdx+1} berhasil diupload`, 'ok');
  });
  inp.click();
}

function doBulk(secIdx) {
  const inp = mkFileInput(true);
  inp.addEventListener('change', async () => {
    const files = Array.from(inp.files);
    document.body.removeChild(inp);
    if (!files.length) return;
    let slot = 0, count = 0;
    for (const f of files) {
      while (slot < SECS[secIdx].slots && store[secIdx][slot]) slot++;
      if (slot >= SECS[secIdx].slots) break;
      store[secIdx][slot] = { dataUrl: await toDataUrl(f), type: f.type||'image/jpeg' };
      refreshSlot(secIdx, slot);
      slot++; count++;
    }
    showToast(`✅ ${count} foto berhasil diupload`, 'ok');
  });
  inp.click();
}

function mkFileInput(multi) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = 'image/*'; if (multi) inp.multiple = true;
  inp.style.cssText = 'position:fixed;top:-999px;left:-999px;width:1px;height:1px;';
  document.body.appendChild(inp);
  return inp;
}

function toDataUrl(file) {
  return new Promise(res => { const r=new FileReader(); r.onload=e=>res(e.target.result); r.readAsDataURL(file); });
}

// ── GENERATE FILE (DOCX/EXCEL) ───────────────────────────────────────────────
async function generateDocx() {
  const totalFilled = store.reduce((a,arr)=>a+arr.filter(Boolean).length,0);
  if (!totalFilled) { showToast('Belum ada foto yang diupload!','err'); return; }

  const btn = document.getElementById('dlBtn');
  btn.disabled = true;
  btn.innerHTML = '<div class="spinner"></div> Memproses...';

  try {
    if (fileType === 'xlsx') {
      await generateExcel();
    } else {
      await generateDocxOld();
    }
  } catch(err) {
    console.error(err);
    showToast('❌ Error: '+err.message,'err');
  }
  const btn2 = document.getElementById('dlBtn');
  btn2.disabled = false;
  const ext = fileType === 'xlsx' ? '.xlsx' : '.docx';
  btn2.innerHTML = `⬇ Download ${ext}`;
}

async function generateExcel() {
  const workbook = new ExcelJS.Workbook();
  const buffer = docxBuf;
  
  await workbook.xlsx.load(buffer);
  const worksheet = workbook.getWorksheet(1);
  
  let ins = 0;
  
  SECS.forEach((sec, si) => {
    const imgs = store[si] || [];
    const rowIdx = sec.rowIndex + 1;
    const colIndices = sec.colIndices;
    
    imgs.forEach((img, slotIdx) => {
      if (!img) return;
      
      const colMap = [colIndices.eviden1, colIndices.eviden2, colIndices.eviden3];
      const colIdx = colMap[slotIdx];
      
      if (colIdx < 0) return;
      
      const colLetter = XLSX.utils.encode_col(colIdx);
      const cellRef = `${colLetter}${rowIdx}`;
      
      const base64Data = img.dataUrl.split(',')[1];
      const imageType = img.type === 'image/png' ? 'png' : 'jpeg';
      
      const imageId = workbook.addImage({
        base64: img.dataUrl,
        extension: imageType
      });
      
      worksheet.addImage(imageId, {
        tl: { col: colIdx, row: rowIdx - 1 },
        br: { col: colIdx + 1, row: rowIdx }
      });
      
      ins++;
    });
  });
  
  const wbout = await workbook.xlsx.writeBuffer();
  const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = docxName.replace('.xlsx', '') + '_FOTO.xlsx';
  a.click();
  URL.revokeObjectURL(url);
  
  showToast(`✅ ${ins} eviden berhasil disisipkan`, 'ok');
}

async function generateDocxOld() {
  const totalFilled = store.reduce((a,arr)=>a+arr.filter(Boolean).length,0);
  if (!totalFilled) { showToast('Belum ada foto yang diupload!','err'); return; }

  const btn = document.getElementById('dlBtn');
  btn.disabled = true;
  btn.innerHTML = '<div class="spinner"></div> Memproses...';

  try {
    // Re-parse to get fresh emptyCells (DOM nodes from fresh parse)
    const freshSecs = await parseDocxSections(docxBuf);

    const zip    = await JSZip.loadAsync(docxBuf);
    let relsXml  = await zip.file('word/_rels/document.xml.rels').async('string');
    let ctXml    = await zip.file('[Content_Types].xml').async('string');

    // We need to work on the same xmlDoc that freshSecs parsed from
    const docXml2 = await zip.file('word/document.xml').async('string');
    const parser  = new DOMParser();
    const serial  = new XMLSerializer();
    const xmlDoc  = parser.parseFromString(docXml2,'application/xml');
    const W       = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

    // Re-collect empty cells from the fresh xmlDoc
    const tables   = Array.from(xmlDoc.getElementsByTagNameNS(W,'tbl'));
    // For each freshSec, find its empty cells in the live xmlDoc using same logic
    const liveEmptyCells = buildEmptyCellsMap(xmlDoc, W, tables);

    let rN = maxRId(relsXml)+1;
    let ins = 0;
    const exts = new Set();

    // Match store images to live empty cells section by section
    // liveEmptyCells is indexed the same as freshSecs
    freshSecs.forEach((sec, si) => {
      const imgs = store[si] || [];
      const cells = liveEmptyCells[si] || [];
      let cellIdx = 0;
      imgs.forEach(img => {
        if (!img || cellIdx >= cells.length) return;
        const para = cells[cellIdx++];
        const ext  = img.type==='image/png'?'png':'jpg';
        const med  = `img_a${rN}.${ext}`;
        const rId  = `rId${rN++}`;
        const b64  = img.dataUrl.split(',')[1];
        const bin  = atob(b64);
        const bytes= new Uint8Array(bin.length);
        for(let b=0;b<bin.length;b++) bytes[b]=bin.charCodeAt(b);
        zip.file(`word/media/${med}`,bytes);
        exts.add(ext);
        relsXml = relsXml.replace('</Relationships>',
          `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${med}"/></Relationships>`);
        const {cx,cy} = sec;
        const uid = rId+'x';
        const dxml=`<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="1" name="${uid}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${uid}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
        const dnode = parser.parseFromString(dxml,'application/xml').documentElement;
        while(para.firstChild) para.removeChild(para.firstChild);
        const run = xmlDoc.createElementNS(W,'w:r');
        run.appendChild(xmlDoc.importNode(dnode,true));
        para.appendChild(run);
        ins++;
      });
    });

    exts.forEach(ext=>{
      const mime=ext==='png'?'image/png':'image/jpeg';
      if(!ctXml.includes(`Extension="${ext}"`))
        ctXml=ctXml.replace('</Types>',`<Default Extension="${ext}" ContentType="${mime}"/></Types>`);
    });

    zip.file('word/document.xml', serial.serializeToString(xmlDoc));
    zip.file('word/_rels/document.xml.rels', relsXml);
    zip.file('[Content_Types].xml', ctXml);

    const blob = await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a');
    a.href=url; a.download=docxName.replace('.docx','')+'_FOTO.docx'; a.click();
    URL.revokeObjectURL(url);
    showToast(`✅ ${ins} foto berhasil disisipkan`, 'ok');

  } catch(err) {
    console.error(err);
    showToast('❌ Error: '+err.message,'err');
  }
  const btn2 = document.getElementById('dlBtn');
  btn2.disabled = false;
  btn2.innerHTML = '⬇ Download .docx';
}

function buildEmptyCellsMap(xmlDoc, W, tables) {
  // Returns array aligned with SECS order
  // Uses same parsing logic as parseDocxSections but returns live DOM nodes
  const result = [];
  tables.forEach((tbl) => {
    const rows    = Array.from(tbl.getElementsByTagNameNS(W,'tr'));
    const numCols = tbl.getElementsByTagNameNS(W,'gridCol').length || 1;
    let curHasHeader = false;
    let photoRowBuf  = [];

    const flush = () => {
      if (curHasHeader && photoRowBuf.length > 0) {
        const cells = [];
        photoRowBuf.forEach(row => {
          Array.from(row.getElementsByTagNameNS(W,'tc')).forEach(cell => {
            const hasText = Array.from(cell.getElementsByTagNameNS(W,'t')).some(t=>t.textContent.trim());
            if (!hasText) {
              const paras = cell.getElementsByTagNameNS(W,'p');
              if (paras.length) cells.push(paras[0]);
            }
          });
        });
        if (cells.length > 0) result.push(cells);
      }
      photoRowBuf = [];
    };

    rows.forEach(row => {
      const cells   = Array.from(row.getElementsByTagNameNS(W,'tc'));
      const rowText = cells.map(c=>Array.from(c.getElementsByTagNameNS(W,'t')).map(t=>t.textContent).join(''));
      const nonEmpty = rowText.filter(t=>t.trim());
      const allEmpty = rowText.every(t=>!t.trim());
      const firstCell = cells[0];
      const tcPr   = firstCell ? firstCell.getElementsByTagNameNS(W,'tcPr')[0] : null;
      const gsEl   = tcPr ? tcPr.getElementsByTagNameNS(W,'gridSpan')[0] : null;
      const span   = gsEl ? parseInt(gsEl.getAttributeNS(W,'val') || gsEl.getAttribute('w:val') || 1) : 1;
      const isHdr  = nonEmpty.length>0 && (span>=numCols || cells.length===1);

      if (isHdr) { flush(); curHasHeader=true; }
      else if (allEmpty) photoRowBuf.push(row);
    });
    flush();
  });
  return result;
}

function maxRId(xml) {
  let m=10;
  (xml.match(/Id="rId(\d+)"/g)||[]).forEach(x=>{const n=parseInt(x.match(/\d+/)[0]);if(n>m)m=n;});
  return m;
}

function showToast(msg,type='') {
  const t=document.getElementById('toastEl');
  t.textContent=msg; t.className='toast show '+type;
  clearTimeout(t._t); t._t=setTimeout(()=>t.classList.remove('show'),3200);
}
