var appArrays = [];
var myDGraphics = {};
var myNoCpyDGraphics = {};
var pageImages = {};
var abbreviations =  {
    "left": "l",
    "right": "r",
    "bottom": "b",
    "top": "t",
    "middle": "m",
    "left_bottom": "lb",
    "right_bottom": "rb",
    "right_middle_bottom": "rmb",
    "right_middle_outside": "rmo",
    "right_outside": "ro",
    "left_middle": "lm",
    "outside": "o"
}

try{
    var myDoc = app.activeDocument;
    appArrays.push(myDoc)
    var myParentFolder = myDoc.filePath;
}catch(e){
    var myParentFolder = Folder.selectDialog("Select the folder containing the indesign files", "");
    var myApps = myParentFolder.getFiles('*.indd')
    if (myApps.length < 1) { alert('ALERT: Document is not available! \rProcess Cancelled.'); exit(0) }
    i = myApps.length;
    if (myParentFolder == null) {
        alert('Process Cancelled.');
        exit(0);
    }
    while (i--) { appArrays.push(myApps[i]); }
}

//[y1, x1, y2, x2]
if (appArrays.length > 0) {
    for (var a = 0; a < appArrays.length; a++) {
        app.scriptPreferences.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;
        if (appArrays.length > 1) {
            try { myDoc = app.open(appArrays[a]); } catch (e) {
                alert("File can't open: " + appArrays[a].name);
                continue
            }
        }
        var myDoc = app.activeDocument;
        var myPgs = myDoc.pages;
        var alGrs = myDoc.allGraphics;

        with (myDoc.viewPreferences) {
            rulerOrigin = RulerOrigin.pageOrigin;
            horizontalMeasurementUnits = MeasurementUnits.points;
            verticalMeasurementUnits = MeasurementUnits.points;
        }
        myDoc.zeroPoint = [0, 0];
        var pgW = myDoc.documentPreferences.pageWidth;
        var pgH = myDoc.documentPreferences.pageHeight;

        var divsW = pgW / 3;
        var divsH = pgH / 3;

        var pgTop = divsH;
        var pgVMid = divsH * 2;
        var pgBot = divsH * 3;

        var pgLeft = divsW;
        var pgHMid = divsW * 2;
        var pgRight = divsW * 3;

        CollectGenericImages()
        CollectMasterImages()

        myDoc.close(SaveOptions.NO);
    }
}

var SpnDoc = app.documents.add();

with (SpnDoc.viewPreferences) {
        rulerOrigin = RulerOrigin.pageOrigin;
        horizontalMeasurementUnits = MeasurementUnits.points;
        verticalMeasurementUnits = MeasurementUnits.points;
    }
SpnDoc.zeroPoint = [0, 0];

var IndXFrm = SpnDoc.pages[0].textFrames.add({
    geometricBounds: [SpnDoc.pages[0].marginPreferences.top, SpnDoc.pages[0].marginPreferences.left, SpnDoc.documentPreferences.pageHeight - SpnDoc.pages[0].marginPreferences.bottom, SpnDoc.documentPreferences.pageWidth - SpnDoc.pages[0].marginPreferences.right],
});

for (var key in myDGraphics) {
    var pageCount = {};
    var pages = myDGraphics[key].sort(sortnum);

    // Count occurrences per page
    for (var i = 0; i < pages.length; i++) {
        var pg = pages[i];

        if (pageCount[pg] == undefined) {
            pageCount[pg] = 1;
        } else {
            pageCount[pg]++;
        }
    }

    // Build output string, only include pages with more than one occurrence
    var details = [];

    for (var pg in pageCount) {
        if (pageCount[pg] > 1) {
            details.push(pg + ' (' + pageCount[pg] + 'x)');
        } else {
            details.push(pg);
        }
    }

    IndXFrm.insertionPoints[-1].contents = key + ': p. ' + details.join(', ')+ '\r';
}

var isEmpty = true;

var myNoCpyDGraphicsEmpty = isEmptyObject(myNoCpyDGraphics);

if (isEmpty == false) {
    IndXFrm.insertionPoints[-1].contents = '\r\rImages without Copyright Notice:\r';

    for (var key in myNoCpyDGraphics) {
        var pageCount = {};
        var pages = myNoCpyDGraphics[key].sort(sortnum);

        // Count occurrences per page
        for (var i = 0; i < pages.length; i++) {
            var pg = pages[i];

            if (pageCount[pg] == undefined) {
                pageCount[pg] = 1;
            } else {
                pageCount[pg]++;
            }
        }
        var details = [];

        for (var pg in pageCount) {
            if (pageCount[pg] > 1) {
                details.push(pg + ' (' + pageCount[pg] + 'x)');
            } else {
                details.push(pg);
            }
        }

        IndXFrm.insertionPoints[-1].contents = key + ': p. ' + details.join(', ') + '\r';
    }
}
var myNewStory = IndXFrm.parentStory;
myExtension = ".rtf"

myNewStory.exportFile(ExportFormat.RTF, File(myParentFolder+'/ImageCopyright_Index'+ myExtension));
alert('Image Copyright Index Generated Successfully!\rReport saved at:\r'+myParentFolder);

//Collect generic images
function CollectGenericImages() {
    for (var g = 0; g < alGrs.length; g++) {
        var alGr = alGrs[g];
        var graphNm = alGr.itemLink.name;
        var graphLoc = alGr.itemLink.filePath;

        if (alGr.parent.parent instanceof MasterSpread || graphLoc.match(/\/Images\/Common/i)) { continue }

        var cpyrt = alGr.itemLink.linkXmp.copyrightNotice;
        try {
            var graPage = alGr.itemLink.parent.parentPage.name;
        } catch (error) {
            var graPage = 'PB/Overset'
        }
        var grphcPgBnds = alGr.itemLink.parent.parentPage.bounds
        var grphcGBnds = alGr.itemLink.parent.geometricBounds

        if (cpyrt == '') {
            if (myNoCpyDGraphics[graphNm] == undefined) {
                myNoCpyDGraphics[graphNm] = []
            }
            myNoCpyDGraphics[graphNm].push(graPage)
            continue;
        }

        if (myDGraphics[cpyrt] == undefined) {
            myDGraphics[cpyrt] = [];
        }
        myDGraphics[cpyrt].push(graPage);
        myDGraphics[cpyrt].mybnds = grphcGBnds;
    }
}


//Collect master page images
function CollectMasterImages() {
    for (var i = 0; i < myPgs.length; i++) {
        var myPg = myPgs[i];
        var msPgItms = myPg.masterPageItems;

        for (var j = 0; j < msPgItms.length; j++) {
            var msPgItm = msPgItms[j];

            if (msPgItm.hasOwnProperty('contentType')) {
                if (String(msPgItm.contentType) == 'GRAPHIC_TYPE' && msPgItm.allGraphics.length > 0) {
                    var mstrImage = msPgItm.graphics[0];

                    var graphNm = mstrImage.itemLink.name;
                    var graphLoc = mstrImage.itemLink.filePath;

                    if (graphLoc.match(/\/Images\/Common/i)) { continue }

                    var cpyrt = mstrImage.itemLink.linkXmp.copyrightNotice;
                    var graPage = myPg.name;

                    if (cpyrt == '') {
                        if (myNoCpyDGraphics[graphNm] == undefined) {
                            myNoCpyDGraphics[graphNm] = []
                        }
                        myNoCpyDGraphics[graphNm].push(graPage)
                        continue;
                    }
                    if (myDGraphics[cpyrt] == undefined) {
                        myDGraphics[cpyrt] = [];
                    }
                    myDGraphics[cpyrt].push(graPage);
                }
            }

        }
    }
}
//Numeric sort function
function sortnum(x, y) { return x - y; }

function isEmptyObject(myObj) {
    for (var prop in myObj) {
        if (myObj.hasOwnProperty(prop)) {
            isEmpty = false;
            break;
        }
    }
}