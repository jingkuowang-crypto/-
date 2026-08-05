#target photoshop

app.displayDialogs = DialogModes.NO;

var psdPath = "D:/LA022903-IT/亚马逊A+卖点（7店合集）/A+APP高级版含7店.psd";
var outRoot = new Folder("D:/LA022903-IT/自动导出测试/A_APP");

function ensureFolder(folder) {
    if (!folder.exists) {
        folder.create();
    }
}

function cleanName(name) {
    return String(name).replace(/[\\\/:\*\?"<>\|]/g, "_");
}

function setAllTopVisible(doc, visible) {
    for (var i = 0; i < doc.layers.length; i++) {
        doc.layers[i].visible = visible;
    }
}

function setDirectChildrenVisible(group, visible) {
    for (var i = 0; i < group.layers.length; i++) {
        group.layers[i].visible = visible;
    }
}

function exportJpeg(doc, filePath) {
    var opts = new JPEGSaveOptions();
    opts.quality = 10;
    opts.embedColorProfile = true;
    opts.formatOptions = FormatOptions.STANDARDBASELINE;
    doc.saveAs(new File(filePath), opts, true, Extension.LOWERCASE);
}

ensureFolder(outRoot);

var logFile = new File(outRoot.fsName + "/export_log.txt");
logFile.encoding = "UTF-8";
logFile.open("w");

try {
    var doc = app.open(new File(psdPath));
    logFile.writeln("PSD: " + psdPath);

    for (var t = 0; t < doc.layers.length; t++) {
        var top = doc.layers[t];
        if (top.typename !== "LayerSet") {
            continue;
        }

        var storeFolder = new Folder(outRoot.fsName + "/" + cleanName(top.name));
        ensureFolder(storeFolder);

        setAllTopVisible(doc, false);
        top.visible = true;
        setDirectChildrenVisible(top, false);

        for (var p = 0; p < top.layers.length; p++) {
            var page = top.layers[p];
            if (page.typename !== "LayerSet") {
                continue;
            }

            setDirectChildrenVisible(top, false);
            page.visible = true;

            var outPath = storeFolder.fsName + "/" + cleanName(page.name) + ".jpg";
            exportJpeg(doc, outPath);
            logFile.writeln(top.name + "\t" + page.name + "\t" + outPath);
        }
    }

    doc.close(SaveOptions.DONOTSAVECHANGES);
    logFile.writeln("OK");
} catch (e) {
    logFile.writeln("ERROR: " + e);
}

logFile.close();
