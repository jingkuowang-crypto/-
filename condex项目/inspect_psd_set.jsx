#target photoshop

app.displayDialogs = DialogModes.NO;

var jobs = [
    {
        psd: "D:/LA022903-IT/亚马逊A+卖点（空白文件）/A+APP高级版含7店.psd",
        out: "D:/LA022903-IT/psd_report_blank_A_APP.txt"
    },
    {
        psd: "D:/LA022903-IT/亚马逊A+卖点（7店合集）/A+APP高级版含7店.psd",
        out: "D:/LA022903-IT/psd_report_done_A_APP.txt"
    },
    {
        psd: "D:/LA022903-IT/亚马逊A+卖点（空白文件）/A+PC高级高级版含7店.psd",
        out: "D:/LA022903-IT/psd_report_blank_A_PC.txt"
    },
    {
        psd: "D:/LA022903-IT/亚马逊A+卖点（7店合集）/A+PC高级高级版含7店.psd",
        out: "D:/LA022903-IT/psd_report_done_A_PC.txt"
    }
];

function cleanUnit(value) {
    return String(value).replace(" px", "");
}

function boundsText(layer) {
    try {
        var b = layer.bounds;
        return "[" + cleanUnit(b[0]) + "," + cleanUnit(b[1]) + "," + cleanUnit(b[2]) + "," + cleanUnit(b[3]) + "]";
    } catch (e) {
        return "";
    }
}

function kindName(layer) {
    try {
        if (layer.typename === "LayerSet") {
            return "GROUP";
        }
        return String(layer.kind);
    } catch (e) {
        return "UNKNOWN";
    }
}

function walk(layers, file, depth, path) {
    for (var i = 0; i < layers.length; i++) {
        var layer = layers[i];
        var current = path ? path + "/" + layer.name : layer.name;
        var indent = "";
        for (var j = 0; j < depth; j++) {
            indent += "  ";
        }
        file.writeln(indent + layer.typename + "\t" + kindName(layer) + "\t" + boundsText(layer) + "\t" + current);
        if (layer.typename === "LayerSet") {
            walk(layer.layers, file, depth + 1, current);
        }
    }
}

for (var k = 0; k < jobs.length; k++) {
    var outFile = new File(jobs[k].out);
    outFile.encoding = "UTF-8";
    outFile.open("w");
    outFile.writeln("PSD\t" + jobs[k].psd);
    try {
        var doc = app.open(new File(jobs[k].psd));
        outFile.writeln("DOC\t" + doc.name + "\t" + cleanUnit(doc.width) + "x" + cleanUnit(doc.height) + "\t" + doc.resolution);
        walk(doc.layers, outFile, 0, "");
        doc.close(SaveOptions.DONOTSAVECHANGES);
        outFile.writeln("OK");
    } catch (e) {
        outFile.writeln("ERROR\t" + e);
    }
    outFile.close();
}
