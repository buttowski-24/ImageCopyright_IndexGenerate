//========//
//v1 - Image Copyright info index generate tool
//Captures image position on the page based on other images & No. of occurences present in the page
//========//

var appArrays = [];
var myDGraphics = {};
var myNoCpyDGraphics = {};
var pageImages = {};


var abbreviations = {
    "left": "l",
    "right": "r",
    "bottom": "b",
    "top": "t",
    "middle": "m",
    "left_bottom": "lb",
    "right_bottom": "rb",
    "right_middle": "rm",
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
        pgPos()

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
            details.push(pg + ' ' + myDGraphics[key].pos +' (' + pageCount[pg] + 'x)');
        } else {
            if(myDGraphics[key].pos != ''){
                details.push(pg + ' ' + myDGraphics[key].pos);
            }else{
                details.push(pg)
            }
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
alert('Image Copyright Index Generated Successfully!\rReport saved at:\r'+myParentFolder+'/ImageCopyright_Index'+myExtension);

//Collect generic images
function CollectGenericImages() {
    for (var g = 0; g < alGrs.length; g++) {
        var alGr = alGrs[g];
        var graphNm = alGr.itemLink.name;
        var graphLoc = alGr.itemLink.filePath;

        if (alGr.parent.parent instanceof MasterSpread || graphLoc.match(/\/Common|\:common/i)) { continue }

        var cpyrt = alGr.itemLink.linkXmp.copyrightNotice;
        try {
            var graPage = alGr.itemLink.parent.parentPage.name;
        } catch (error) {
            var graPage = 'PB/Overset'
        }
        try {
            var grphcGBnds = alGr.itemLink.parent.geometricBounds
        } catch (error) {
            alert('Overset available in the document. Please check');
            exit(0)
        }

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
        myDGraphics[cpyrt].pos = ''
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

                    if (graphLoc.match(/\/Common|\:common/i)) { continue }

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
                    myDGraphics[cpyrt].pos = ''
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

function pgPos() {
    for (var p = 0; p < myPgs.length; p++) {
        var myPg = myPgs[p];
        var PrGrphs = {};
        var PrGrphsAr = [];
        var grphs = myPg.allGraphics;
        var label = "";
        
        if (grphs.length < 2) { continue }
        var fig = 0;
        for (var g = 0; g < grphs.length; g++) {
            var grph = grphs[g];
            var graphLoc = grph.itemLink.filePath;
            if (graphLoc.match(/\/Common|\:common/i)) { continue }
            fig++;

            if (grph.parent.geometricBounds[0] < (pgTop - 18)) {
                if (PrGrphs['top'] == undefined) {
                    PrGrphs['top'] = []
                }
                PrGrphs['top'].push(grph)
                PrGrphsAr.push(grph)
            }
            else if (grph.parent.geometricBounds[0] < (pgBot - 18) && grph.parent.geometricBounds[0] <= (pgVMid - 18)) {
                if (PrGrphs['middle'] == undefined) {
                    PrGrphs['middle'] = []
                }
                PrGrphs['middle'].push(grph)
                PrGrphsAr.push(grph)
            }
            else if (grph.parent.geometricBounds[0] > (pgTop - 18) && grph.parent.geometricBounds[0] > (pgVMid - 18)) {
                if (PrGrphs['bottom'] == undefined) {
                    PrGrphs['bottom'] = []
                }
                PrGrphs['bottom'].push(grph)
                PrGrphsAr.push(grph)
            }
        }
        if (PrGrphsAr.length < 2) { continue }

        var count = 0;
        for (var key in PrGrphs) {
            if (PrGrphs.hasOwnProperty(key)) {
                count++;
            }
        }

        for (var key in PrGrphs) {

            var graphs = PrGrphs[key];

            if (graphs.length == 1) { 
                myDGraphics[graphs[0].itemLink.linkXmp.copyrightNotice].pos = abbreviations[key]
                // $.writeln(abbreviations[key] + ' (.) ' + graphs[0].itemLink.name); 
                continue 
            }

            graphs.sort(function (a, b) {
                return a.geometricBounds[1] - b.geometricBounds[1]; // sort by x1
            });

            // if(count > 1){abbreviations[key]}

            for (var i = 0; i < graphs.length; i++) {
                var label = "";
                var graph = graphs[i];

                if (graphs.length == 2) {
                    if (i == 0) {
                        if (count > 1) { label = abbreviations[key] + abbreviations["left"]; } else { label = abbreviations["left"] }
                    } else {
                        if (count > 1) { label = abbreviations[key] + abbreviations["right"]; } else { label = abbreviations["right"] }
                    }
                }
                else if (graphs.length == 3) {
                    if (i == 0) {
                        if (count > 1) { label = abbreviations[key] + abbreviations["left"]; } else { label = abbreviations["left"] }
                    } else if (i == 1) {
                        label = "middle";
                    } else {
                        if (count > 1) { label = abbreviations[key] + abbreviations["right"]; } else { label = abbreviations["right"] }
                    }
                }
                else if (graphs.length == 4) {
                    if (i == 0) {
                        if (count > 1) { label = abbreviations[key] + abbreviations["left"]; } else { label = abbreviations["left"] }
                    } else if (i == 1) {
                        if (count > 1) { label = abbreviations[key] + abbreviations["left_middle"]; } else { label = abbreviations["left_middle"] }
                    } else if (i == 2) {
                        if (count > 1) { label = abbreviations[key] + abbreviations["right_middle"]; } else { label = abbreviations["right_middle"] }
                    } else {
                        if (count > 1) { label = abbreviations[key] + abbreviations["right"]; } else { label = abbreviations["right"] }
                    }
                }
                else label = "pos_" + (i + 1);

                // $.writeln(label + ' (.) ' + graph.itemLink.name)
                myDGraphics[graph.itemLink.linkXmp.copyrightNotice].pos = label
            }
        }

    }
}