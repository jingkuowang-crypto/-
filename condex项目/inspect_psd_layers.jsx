#target photoshop

app.displayDialogs = DialogModes.NO;

var psdPath = "D:/LA022903-IT/亚马逊A+卖点（空白文件）/A+APP高级版含7店.psd";
var outPath = "D:/LA022903-IT/psd_layer_report_A_APP.txt";

function writeLine(file, depth, text) {
    var indent = "";
    for (var i = 0; i < depth; i++) {
        indent += "  ";
    }
    file.writeln(indent + text);
}

function layerKindName(layer) {
    try {
        if (layer.typename === "LayerSet") {
            return "GROUP";
        }
        return String(layer.kind);
    } catch (e) {
        return "UNKNOWN";
    }
}

function walkLayers(layers, file, depth) {
    for (var i = 0; i < layers.length; i++) {
        var layer = layers[i];
        var boundsText = "";
        try {
            var b = layer.bounds;
            boundsText = " bounds=[" + b[0] + "," + b[1] + "," + b[2] + "," + b[3] + "]";
        } catch (e) {}
        writeLine(file, depth, layer.typename + " | " + layerKindName(layer) + " | " + layer.name + boundsText);
        if (layer.typename === "LayerSet") {
            walkLayers(layer.layers, file, depth + 1);
        }
    }
}

var psdFile = new File(psdPath);
var outFile = new File(outPath);
outFile.encoding = "UTF-8";
outFile.open("w");
outFile.writeln("PSD: " + psdPath);

try {
    var doc = app.open(psdFile);
    outFile.writeln("Document: " + doc.name + " width=" + doc.width + " height=" + doc.height + " resolution=" + doc.resolution);
    walkLayers(doc.layers, outFile, 0);
    doc.close(SaveOptions.DONOTSAVECHANGES);
    outFile.writeln("OK");
} catch (e) {
    outFile.writeln("ERROR: " + e);
}

outFile.close();
