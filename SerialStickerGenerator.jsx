var doc = app.activeDocument;
var originalArtboard = doc.artboards[0];
var serialTextFrame = null;

// Find the first text frame that contains a number
for (var i = 0; i < doc.textFrames.length; i++) {
    if (doc.textFrames[i].contents.match(/\d+/)) {
        serialTextFrame = doc.textFrames[i];
        break;
    }
}

if (!serialTextFrame) {
    alert("No text frame containing a number found. Please include a placeholder like '0000' in your design.");
    exit();
}

var start = 0;
var end = 1000;

for (var i = start; i <= end; i++) {
    var serial = ("0000" + i).slice(-4);

    // Duplicate artboard
    var newArtboard = doc.artboards.add(originalArtboard.artboardRect);
    doc.artboards.setActiveArtboardIndex(doc.artboards.length - 1);

    // Duplicate all page items
    for (var j = 0; j < doc.pageItems.length; j++) {
        var item = doc.pageItems[j];
        if (!item.locked && !item.hidden) {
            item.duplicate();
        }
    }

    // Update serial number
    for (var k = 0; k < doc.textFrames.length; k++) {
        if (doc.textFrames[k].contents.match(/\d+/)) {
            doc.textFrames[k].contents = serial;
        }
    }
}

alert("Done! Created " + (end - start + 1) + " artboards with serial numbers.");