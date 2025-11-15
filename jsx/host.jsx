#target photoshop
app.bringToFront();

// подключаем твой Sborshchik
(function(){
    var dir = new File($.fileName).parent;
    var sb = File(dir + "/Sborshchik-v.3.5.jsx");
    if (sb.exists) $.evalFile(sb);
})();

var AutoLayoutExcel_rows = []; // [{rowIndex, photo, size, article, psHeightMm}]
var AutoLayoutExcel_mapByKey = {};

function AutoLayoutExcel_buildMap() {
    AutoLayoutExcel_mapByKey = {};
    for (var i = 0; i < AutoLayoutExcel_rows.length; i++) {
        var r = AutoLayoutExcel_rows[i];
        var key = (r.article + '|' + r.size).toLowerCase();
        AutoLayoutExcel_mapByKey[key] = r;
    }
}

function AutoLayoutExcel_loadExcelData(jsonStr) {
    try {
        AutoLayoutExcel_rows = JSON.parse(jsonStr);
        AutoLayoutExcel_buildMap();
    } catch (e) {}
}

function AutoLayoutExcel_findRow(article, size) {
    if (!article && !size) return null;
    var key = (String(article) + '|' + String(size)).toLowerCase();
    if (AutoLayoutExcel_mapByKey.hasOwnProperty(key))
        return AutoLayoutExcel_mapByKey[key];
    for (var k in AutoLayoutExcel_mapByKey) {
        if (AutoLayoutExcel_mapByKey[k].article.toLowerCase() === String(article).toLowerCase())
            return AutoLayoutExcel_mapByKey[k];
    }
    return null;
}

function AutoLayoutExcel_getLayerHeightMm(lyr) {
    var b = lyr.bounds;
    var h = b[3].as("mm") - b[1].as("mm");
    return h;
}

function AutoLayoutExcel_makeLayerLinkName(rowIndex, article, size) {
    return "XLINK#" + rowIndex + "#" + article + "#" + size;
}

function AutoLayoutExcel_findLayerByRow(doc, rowIndex) {
    var layers = doc.artLayers;
    for (var i = 0; i < layers.length; i++) {
        var nm = layers[i].name;
        if (nm.indexOf("XLINK#") === 0) {
            var parts = nm.split("#");
            if (parts.length >= 3) {
                var rIdx = parseInt(parts[1], 10);
                if (rIdx === rowIndex) return layers[i];
            }
        }
    }
    return null;
}

function AutoLayoutExcel_runInitialLayout() {
    if (typeof showModeDialog === 'function') {
        showModeDialog();
    }
}

function AutoLayoutExcel_getPrintStates() {
    var res = [];
    if (!app.documents.length) return "[]";
    var doc = app.activeDocument;
    for (var i = 0; i < AutoLayoutExcel_rows.length; i++) {
        var r = AutoLayoutExcel_rows[i];
        var lyr = AutoLayoutExcel_findLayerByRow(doc, r.rowIndex);
        if (!lyr) continue;
        var h = AutoLayoutExcel_getLayerHeightMm(lyr);
        r.psHeightMm = h;
        res.push({ rowIndex: r.rowIndex, psHeightMm: h });
    }
    return JSON.stringify(res);
}

function AutoLayoutExcel_selectPrintByRow(rowIndex) {
    if (!app.documents.length) return;
    var doc = app.activeDocument;
    var lyr = AutoLayoutExcel_findLayerByRow(doc, rowIndex);
    if (!lyr) return;
    doc.activeLayer = lyr;
}

function AutoLayoutExcel_getSelectedPrintRow() {
    if (!app.documents.length) return "";
    var doc = app.activeDocument;
    var lyr = doc.activeLayer;
    if (!lyr) return "";
    var nm = lyr.name;
    if (nm.indexOf("XLINK#") !== 0) return "";
    var parts = nm.split("#");
    if (parts.length < 2) return "";
    var rIdx = parseInt(parts[1], 10);
    var obj = { rowIndex: rIdx };
    return JSON.stringify(obj);
}

function AutoLayoutExcel_setPrintHeight(rowIndex, newHeightMm) {
    if (!app.documents.length) return;
    var doc = app.activeDocument;
    var lyr = AutoLayoutExcel_findLayerByRow(doc, rowIndex);
    if (!lyr) return;
    app.activeDocument.activeLayer = lyr;
    var curH = AutoLayoutExcel_getLayerHeightMm(lyr);
    if (curH <= 0) return;
    var scale = (newHeightMm / curH) * 100.0;
    lyr.resize(scale, scale, AnchorPosition.MIDDLECENTER);
}
