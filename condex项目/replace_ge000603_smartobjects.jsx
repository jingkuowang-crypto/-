#target photoshop

app.displayDialogs = DialogModes.NO;

var outDir = new Folder("D:/GE000603/输出PSD");
if (!outDir.exists) {
    outDir.create();
}

var jobs = [
    {
        source: "D:/LA022903-IT/亚马逊A+卖点（7店合集）/A+APP高级版含7店.psd",
        output: "D:/GE000603/输出PSD/GE000603_A+APP高级版含7店.psd"
    },
    {
        source: "D:/LA022903-IT/亚马逊A+卖点（7店合集）/A+PC高级高级版含7店.psd",
        output: "D:/GE000603/输出PSD/GE000603_A+PC高级高级版含7店.psd"
    },
    {
        source: "D:/LA022903-IT/亚马逊A+卖点（7店合集）/卖点合集.psd",
        output: "D:/GE000603/输出PSD/GE000603_卖点合集.psd"
    }
];

var assets = {
    front: "D:/GE000603/抠图/1_DSC7301.png",
    frontAlt: "D:/GE000603/抠图/8_DSC7295.png",
    side: "D:/GE000603/抠图/7_DSC7287.png",
    angle: "D:/GE000603/抠图/6_DSC7280.png",
    angleAlt: "D:/GE000603/抠图/2_DSC7269.png",
    angleAlt2: "D:/GE000603/抠图/3_DSC7268.png",
    back: "D:/GE000603/抠图/4_DSC7303.png",
    detail: "D:/GE000603/抠图/5_DSC7273.png",
    size: "D:/GE000603/抠图/尺寸.png",
    accessory: "D:/GE000603/抠图/配件.png",
    before: "D:/GE000603/装车图/1安装前.jpg",
    after: "D:/GE000603/装车图/1安装后.jpg",
    scene2: "D:/GE000603/装车图/2.jpg",
    scene3: "D:/GE000603/装车图/3.jpg",
    scene4: "D:/GE000603/装车图/4.jpg"
};

function lc(text) {
    return String(text).toLowerCase();
}

function has(text, needle) {
    return lc(text).indexOf(lc(needle)) >= 0;
}

function isSmartObject(layer) {
    try {
        return layer.typename === "ArtLayer" && layer.kind === LayerKind.SMARTOBJECT;
    } catch (e) {
        return false;
    }
}

function chooseAsset(path, name) {
    var text = path + "/" + name;

    if (has(text, "尺寸") || has(text, "size") || has(text, "cr034701尺寸")) {
        return assets.size;
    }
    if (has(text, "配件") || has(text, "清单") || has(text, "cr034701配件")) {
        return assets.accessory;
    }

    if (has(text, "安装前") || has(text, "257安装前") || has(text, "before") || name === "安装前1") {
        return assets.before;
    }
    if (has(text, "安装后") || has(text, "257安装后") || has(text, "装车后") || has(text, "去除白色车牌文字") || has(text, "after")) {
        return assets.after;
    }
    if (has(text, "买家秀") || has(text, "装车展示") || has(text, "装车图") || has(text, "车型展示") || has(text, "产品安装场景")) {
        return assets.scene2;
    }

    if (has(text, "121正面") || has(text, "正面") || has(name, "_dsc773221") || has(name, "1_dsc942512")) {
        return assets.front;
    }
    if (has(text, "2侧面") || has(text, "侧面") || has(name, "2_dsc943122")) {
        return assets.side;
    }
    if (has(text, "3斜侧") || has(text, "斜侧") || has(name, "改1") || has(name, "211")) {
        return assets.angle;
    }
    if (has(text, "4背面") || has(text, "背面") || has(name, "821") || has(name, "8_dsc925011")) {
        return assets.back;
    }

    if (has(text, "材质细节") || has(text, "产品细节") || has(text, "细节展示") || has(text, "细节")) {
        return assets.detail;
    }
    if (has(text, "方位") || has(text, "全方位") || has(text, "产品展示")) {
        return assets.angleAlt;
    }

    if (has(name, "1_dsc9425112")) {
        return assets.frontAlt;
    }
    if (has(name, "259")) {
        return assets.scene3;
    }
    if (has(name, "轮胎") || has(name, "车胎")) {
        return assets.scene4;
    }

    return null;
}

function selectLayerById(id) {
    var desc = new ActionDescriptor();
    var ref = new ActionReference();
    ref.putIdentifier(charIDToTypeID("Lyr "), id);
    desc.putReference(charIDToTypeID("null"), ref);
    desc.putBoolean(charIDToTypeID("MkVs"), false);
    executeAction(charIDToTypeID("slct"), desc, DialogModes.NO);
}

function replaceSmartObject(layer, assetPath) {
    selectLayerById(layer.id);
    var desc = new ActionDescriptor();
    desc.putPath(charIDToTypeID("null"), new File(assetPath));
    executeAction(stringIDToTypeID("placedLayerReplaceContents"), desc, DialogModes.NO);
}

function walkLayers(layers, path, stats, log) {
    for (var i = 0; i < layers.length; i++) {
        var layer = layers[i];
        var currentPath = path ? path + "/" + layer.name : layer.name;
        if (layer.typename === "LayerSet") {
            walkLayers(layer.layers, currentPath, stats, log);
        } else if (isSmartObject(layer)) {
            var assetPath = chooseAsset(currentPath, layer.name);
            if (assetPath) {
                try {
                    replaceSmartObject(layer, assetPath);
                    stats.replaced++;
                    log.writeln("REPLACED\t" + currentPath + "\t" + assetPath);
                } catch (e) {
                    stats.failed++;
                    log.writeln("FAILED\t" + currentPath + "\t" + assetPath + "\t" + e);
                }
            } else {
                stats.skipped++;
                log.writeln("SKIPPED\t" + currentPath);
            }
        }
    }
}

function saveAsPsd(doc, outputPath) {
    var opts = new PhotoshopSaveOptions();
    opts.alphaChannels = true;
    opts.annotations = true;
    opts.embedColorProfile = true;
    opts.layers = true;
    opts.spotColors = true;
    doc.saveAs(new File(outputPath), opts, true, Extension.LOWERCASE);
}

var logFile = new File("D:/GE000603/输出PSD/replace_log.txt");
logFile.encoding = "UTF-8";
logFile.open("w");

for (var j = 0; j < jobs.length; j++) {
    var stats = { replaced: 0, skipped: 0, failed: 0 };
    logFile.writeln("JOB\t" + jobs[j].source);
    try {
        var doc = app.open(new File(jobs[j].source));
        walkLayers(doc.layers, "", stats, logFile);
        saveAsPsd(doc, jobs[j].output);
        doc.close(SaveOptions.DONOTSAVECHANGES);
        logFile.writeln("DONE\t" + jobs[j].output + "\treplaced=" + stats.replaced + "\tskipped=" + stats.skipped + "\tfailed=" + stats.failed);
    } catch (e) {
        logFile.writeln("JOB_FAILED\t" + jobs[j].source + "\t" + e);
    }
}

logFile.close();
