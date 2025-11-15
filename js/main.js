/* js/main.js */
var cs = new CSInterface();
var excelRows = []; // {rowIndex, photo, size, article, psHeightMm}

// чтение файла XLSX
document.getElementById('fileInput').addEventListener('change', function (e) {
  var file = e.target.files[0];
  if (!file) return;

  var reader = new FileReader();
  reader.onload = function (evt) {
    var data = evt.target.result;
    var wb = XLSX.read(data, { type: 'binary' });

    var firstSheet = wb.SheetNames[0];
    var sheet = wb.Sheets[firstSheet];
    var json = XLSX.utils.sheet_to_json(sheet, { defval: null });

    excelRows = [];
    json.forEach(function (row, idx) {
      var photo   = row['Фото'] || '';
      var sizeStr = row['Размер'] || '';
      var art     = row['Артикул продавца'] || '';
      if (!art && !sizeStr) return;
      excelRows.push({
        rowIndex: idx,
        photo: photo,
        size: sizeStr,
        article: art,
        psHeightMm: null
      });
    });

    renderTable();
  };
  reader.readAsBinaryString(file);
});

function renderTable(selectedIdx) {
  var tbody = document.querySelector('#dataTable tbody');
  tbody.innerHTML = '';

  excelRows.forEach(function (r, i) {
    var tr = document.createElement('tr');
    tr.dataset.rowIndex = r.rowIndex;
    if (selectedIdx === r.rowIndex) tr.classList.add('selected');

    var tdPhoto = document.createElement('td');
    if (r.photo && /(png|jpg|jpeg)$/i.test(r.photo)) {
      var img = document.createElement('img');
      img.className = 'preview';
      img.src = r.photo;
      tdPhoto.appendChild(img);
    } else {
      tdPhoto.textContent = r.photo || '';
    }

    var tdSize = document.createElement('td');
    tdSize.textContent = r.size;

    var tdArt = document.createElement('td');
    tdArt.textContent = r.article;

    var tdH = document.createElement('td');
    var inp = document.createElement('input');
    inp.type = 'number';
    inp.className = 'size-mm';
    inp.value = r.psHeightMm != null ? r.psHeightMm.toFixed(1) : '';
    inp.addEventListener('change', function () {
      var val = parseFloat(this.value.replace(',', '.'));
      if (isNaN(val) || val <= 0) return;
      r.psHeightMm = val;
      setPrintHeightInPs(r.rowIndex, val);
    });
    tdH.appendChild(inp);

    tr.appendChild(tdPhoto);
    tr.appendChild(tdSize);
    tr.appendChild(tdArt);
    tr.appendChild(tdH);

    tr.addEventListener('click', function () {
      var idx = r.rowIndex;
      selectPrintInPs(idx);
      renderTable(idx);
    });

    tbody.appendChild(tr);
  });
}

document.getElementById('btnSendToPs').addEventListener('click', function () {
  if (!excelRows.length) return;
  var payload = JSON.stringify(excelRows);
  cs.evalScript('AutoLayoutExcel_loadExcelData(' + JSON.stringify(payload) + ')');
});

document.getElementById('btnRunLayout').addEventListener('click', function () {
  cs.evalScript('AutoLayoutExcel_runInitialLayout()', function () {
    refreshFromPs();
  });
});

document.getElementById('btnRefreshFromPs').addEventListener('click', function () {
  refreshFromPs();
});

function refreshFromPs() {
  cs.evalScript('AutoLayoutExcel_getPrintStates()', function (res) {
    try {
      var arr = JSON.parse(res || '[]');
      arr.forEach(function (st) {
        var row = excelRows.find(function (r) { return r.rowIndex === st.rowIndex; });
        if (row) row.psHeightMm = st.psHeightMm;
      });
      renderTable();
    } catch (e) {}
  });
}

function selectPrintInPs(rowIndex) {
  cs.evalScript('AutoLayoutExcel_selectPrintByRow(' + rowIndex + ')');
}

document.getElementById('btnSyncFromPs').addEventListener('click', function () {
  cs.evalScript('AutoLayoutExcel_getSelectedPrintRow()', function (res) {
    if (!res) return;
    try {
      var obj = JSON.parse(res);
      renderTable(obj.rowIndex);
    } catch (e) {}
  });
});

function setPrintHeightInPs(rowIndex, newMm) {
  cs.evalScript('AutoLayoutExcel_setPrintHeight(' + rowIndex + ',' + newMm + ')');
}
