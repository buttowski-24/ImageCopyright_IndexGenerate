var myDoc = app.activeDocument;
var myPgs = myDoc.pages;
var alGrs = myDoc.allGraphics;
var myDGraphics = {};
var myNoCpyDGraphics = {};
with (myDoc.viewPreferences) {
        rulerOrigin = RulerOrigin.pageOrigin;
        horizontalMeasurementUnits = MeasurementUnits.points;
        verticalMeasurementUnits = MeasurementUnits.points;
    }
myDoc.zeroPoint = [0, 0];
var pgW = myDoc.documentPreferences.pageWidth;
var pgH = myDoc.documentPreferences.pageHeight;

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

//Collect generic images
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


//Collect master page images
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
    // break
}


// for(key in myDGraphics){
    //     element = myDGraphics[key]
    //     var element = element.sort(sortnum)
    //     $.writeln(key + '--'+element)
    // }
    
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
        }else{
            details.push(pg);
        }
    }
    
    $.writeln(key + ': p.' + details.join(', '));
    
}

function sortnum(x, y) { return x - y; }