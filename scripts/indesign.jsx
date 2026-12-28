/* Executed through run-indesign.ps1, which supplies mangaJob. */
(function (job) {
    if (app.documents.length === 0) throw Error("Open the intended INDD first.");
    var doc = app.activeDocument;
    var expected = File(job.document).fsName.toLowerCase();
    if (!doc.saved || doc.fullName.fsName.toLowerCase() !== expected) {
        throw Error("Active INDD differs from the job document: " + doc.name);
    }

    var folder = Folder(job.outputDir);
    if (!folder.exists && !folder.create()) throw Error("Cannot create output folder.");
    var oldUnit = app.scriptPreferences.measurementUnit;
    var oldUI = app.scriptPreferences.userInteractionLevel;

    function field(value) {
        return String(value).replace(/\t/g, "\\t").replace(/\r\n|\r|\n/g, "\\n");
    }

    function openReport(name) {
        var file = File(folder.fsName + "/" + name);
        file.encoding = "UTF-8";
        if (!file.open("w")) throw Error("Cannot write " + file.fsName);
        return file;
    }

    function writeRow(file, values) {
        var cells = [];
        for (var i = 0; i < values.length; i++) cells.push(field(values[i]));
        file.writeln(cells.join("\t"));
    }

    function prop(obj, key) {
        try { return obj[key]; } catch (e) { return ""; }
    }

    function getPages() {
        if (!job.pages || !job.pages.length) {
            if (job.mode === "apply" || job.mode === "proof" || job.mode === "save") {
                throw Error("Specify the exact INDD page labels in job.pages.");
            }
            return doc.pages.everyItem().getElements();
        }
        var pages = [];
        var seen = {};
        for (var i = 0; i < job.pages.length; i++) {
            var label = String(job.pages[i]);
            var match = null;
            if (seen["@" + label]) throw Error("Duplicate page label in job: " + label);
            seen["@" + label] = true;
            for (var j = 0; j < doc.pages.length; j++) {
                if (doc.pages[j].name === label) {
                    if (match !== null) throw Error("Ambiguous INDD page label: " + label);
                    match = doc.pages[j];
                }
            }
            if (match === null) throw Error("Unknown INDD page label: " + label);
            pages.push(match);
        }
        return pages;
    }

    function inventory(pages) {
        var report = openReport("inventory.tsv");
        try {
            writeRow(report, ["DOC", doc.fullName.fsName, doc.pages.length, doc.modified]);
            writeRow(report, ["PAGE", "label", "index0", "textFrames", "graphics", "widthPt", "heightPt"]);
            writeRow(report, ["FRAME", "page", "id", "layer", "contents", "xPt", "yPt", "wPt", "hPt", "font", "fontStyle", "sizePt", "leading", "autoLeading", "paragraphStyle", "characterStyle", "orientation", "tracking", "hScale", "vScale", "strokeWeight", "rotation", "shear", "fill", "stroke", "overflow", "label"]);
            writeRow(report, ["LINK", "page", "name", "path", "status"]);
            writeRow(report, ["FONT", "name", "status"]);
            writeRow(report, ["STYLE", "kind", "name"]);
            for (var i = 0; i < pages.length; i++) {
                var p = pages[i], pb = p.bounds;
                writeRow(report, ["PAGE", p.name, p.documentOffset, p.textFrames.length, p.allGraphics.length, pb[3]-pb[1], pb[2]-pb[0]]);
                for (var j = 0; j < p.textFrames.length; j++) {
                    var t = p.textFrames[j], b = t.geometricBounds, x = t.parentStory.texts[0];
                    writeRow(report, ["FRAME", p.name, t.id, t.itemLayer.name, t.contents,
                        b[1]-pb[1], b[0]-pb[0], b[3]-b[1], b[2]-b[0],
                        prop(x.appliedFont, "name"), prop(x, "fontStyle"), prop(x, "pointSize"),
                        prop(x, "leading"), prop(x, "autoLeading"), prop(x.appliedParagraphStyle, "name"),
                        prop(x.appliedCharacterStyle, "name"), t.parentStory.storyPreferences.storyOrientation,
                        prop(x, "tracking"), prop(x, "horizontalScale"), prop(x, "verticalScale"),
                        prop(x, "strokeWeight"), t.rotationAngle, t.shearAngle,
                        prop(x.fillColor, "name"), prop(x.strokeColor, "name"), t.overflows, t.label]);
                }
                for (var k = 0; k < p.allGraphics.length; k++) {
                    var link = prop(p.allGraphics[k], "itemLink");
                    if (link && link.isValid) writeRow(report, ["LINK", p.name, link.name, link.filePath, link.status]);
                }
            }
            for (var a = 0; a < doc.fonts.length; a++) writeRow(report, ["FONT", doc.fonts[a].name, doc.fonts[a].status]);
            var styles = doc.allParagraphStyles;
            for (var b = 0; b < styles.length; b++) writeRow(report, ["STYLE", "paragraph", styles[b].name]);
            styles = doc.allCharacterStyles;
            for (var c = 0; c < styles.length; c++) writeRow(report, ["STYLE", "character", styles[c].name]);
        } finally {
            report.close();
        }
        return "Inventory: " + report.fsName;
    }

    function proof(pages) {
        var pref = app.jpegExportPreferences;
        var old = [pref.exportResolution, pref.jpegQuality, pref.jpegExportRange, pref.exportingSpread, pref.pageString];
        var report = openReport("proof-index.tsv");
        try {
            writeRow(report, ["page", "index0", "file"]);
            pref.exportResolution = job.dpi || 100;
            pref.jpegQuality = JPEGOptionsQuality.HIGH;
            pref.jpegExportRange = ExportRangeOrAllPages.EXPORT_RANGE;
            pref.exportingSpread = false;
            for (var i = 0; i < pages.length; i++) {
                var p = pages[i], name = "proof-" + ("0000" + (p.documentOffset+1)).slice(-4) + ".jpg";
                var file = File(folder.fsName + "/" + name);
                pref.pageString = p.name;
                doc.exportFile(ExportFormat.JPG, file, false);
                writeRow(report, [p.name, p.documentOffset, file.fsName]);
            }
        } finally {
            pref.exportResolution = old[0];
            pref.jpegQuality = old[1];
            pref.jpegExportRange = old[2];
            pref.exportingSpread = old[3];
            pref.pageString = old[4];
            report.close();
        }
        return "Proofs: " + pages.length;
    }

    function frameById(id) {
        var t = doc.textFrames.itemByID(Number(id));
        if (!t.isValid || t.parentStory.textContainers.length !== 1) {
            throw Error("Frame is missing or its text story is threaded: " + id);
        }
        return t;
    }

    function isCoordinate(x) {
        return typeof x === "number" && isFinite(x) && x >= 0 && x <= 1;
    }

    function copyTextStyle(text, source) {
        text.appliedParagraphStyle = source.appliedParagraphStyle;
        text.appliedCharacterStyle = source.appliedCharacterStyle;
        text.appliedFont = source.appliedFont;
        text.fontStyle = source.fontStyle;
        text.pointSize = source.pointSize;
        text.autoLeading = source.autoLeading;
        text.leading = source.leading;
        text.tracking = source.tracking;
        text.horizontalScale = source.horizontalScale;
        text.verticalScale = source.verticalScale;
        text.fillColor = source.fillColor;
        text.strokeColor = source.strokeColor;
        text.strokeWeight = source.strokeWeight;
    }

    function verticalText(value) {
        return value.replace(/“/g,"﹃").replace(/”/g,"﹄")
            .replace(/！？/g,"?!").replace(/？/g,"?").replace(/！/g,"!").replace(/——/g,"—");
    }

    function uprightPunctuation(text, source) {
        // Index the composed story after collapsing each pair of em dashes.
        var pairs = /——/g, match, removed = 0;
        while ((match = pairs.exec(source)) !== null) {
            text.characters[match.index - removed].verticalScale = 200;
            removed++;
        }
        var chars = text.characters;
        for (var i = 0; i < chars.length; i++) {
            if (!/^[!?]$/.test(chars[i].contents)) continue;
            var start = i;
            while (i+1 < chars.length && /^[!?]$/.test(chars[i+1].contents)) i++;
            chars.itemByRange(start, i).tatechuyoko = true;
        }
    }

    // FRAME_TO_CONTENT can keep the initial height of a left-aligned vertical frame.
    // Only resize plain, uniform CJK frames. Verify composition after each change.
    function fitColumns(t, row, page) {
        var lines = row.text.split(/\r\n|\r|\n/), longest = 0;
        for (var i = 0; i < lines.length; i++) longest = Math.max(longest, lines[i].replace(/—/g,"——").length);
        var b = t.geometricBounds, pb = page.bounds;
        var h = longest * row.size + 1;
        var w = lines.length * (row.leading || row.size * 1.2) + 1;
        for (var n = 0; n < 5 && h <= pb[2]-pb[0] && w <= pb[3]-pb[1]; n++, h += 2) {
            t.geometricBounds = [pb[0]+1, pb[1]+1, pb[0]+1+h, pb[1]+1+w];
            t.parentStory.recompose();
            if (!t.overflows && t.lines.length === lines.length) return;
        }
        t.geometricBounds = b;
        t.parentStory.recompose();
        throw Error("Check column breaks or provide a custom frame on page " + row.page + ", ID " + t.id);
    }

    function validateBubble(row, page) {
        var q = row.bubble, b = page.bounds;
        function positive(v) { return typeof v === "number" && isFinite(v) && v > 0; }
        if (!positive(q.width) || !positive(q.height) || !positive(q.minSize) ||
            !positive(row.size) || row.size < q.minSize || row.size - q.minSize > 20 ||
            !(q.options instanceof Array) || !q.options.length || q.options.length > 8 ||
            row.horizontal || row.rotation || row.shear || row.leading !== undefined ||
            q.width > 2*Math.min(row.xFraction,1-row.xFraction)*(b[3]-b[1]) ||
            q.height > 2*Math.min(row.yFraction,1-row.yFraction)*(b[2]-b[0]))
            throw Error("Invalid bubble limits on page " + row.page);
        for (var i=0; i<q.options.length; i++) {
            var v = q.options[i];
            if (typeof v !== "string" || /\r|^\n|\n$|\n\n/.test(v) ||
                v.replace(/\n/g,"") !== row.text.replace(/[\r\n]/g,"") ||
                /\n[，。、！？：；」』﹄”）!?]|[“﹃]\n|…\n…|—\n—/.test(v))
                throw Error("Check bubble option " + (i+1) + " on page " + row.page);
        }
    }

    function splitsWord(v, words) {
        var plain=v.replace(/\n/g,"");
        for (var j=0; words && j<words.length; j++) {
            var word=words[j];
            if (typeof word !== "string" || !word.length) throw Error("Invalid protected word");
            for (var at=plain.indexOf(word); at>=0; at=plain.indexOf(word,at+1)) {
                var parts=v.split("\n"), end=0;
                for (var k=0; k<parts.length-1; k++) {
                    end+=parts[k].length;
                    if (at<end && end<at+word.length) return true;
                }
            }
        }
        return false;
    }

    function fitBubble(t, row, page) {
        var q = row.bubble, pb = page.bounds, story = t.parentStory;
        var x = pb[1]+row.xFraction*(pb[3]-pb[1]), y = pb[0]+row.yFraction*(pb[2]-pb[0]);
        for (var size=row.size; size>=q.minSize; size-=0.5) {
            for (var i=0; i<q.options.length; i++) {
                var v=q.options[i], count=v.split("\n").length;
                if (splitsWord(v,q.keep)) continue;
                if ((1+1.2*(count-1))*size > q.width+0.01) continue;
                t.geometricBounds=[y-q.height/2,x-q.width/2,y+q.height/2,x+q.width/2];
                var source=v; v=verticalText(source);
                story.contents=v.replace(/\n/g,"\r");
                var tx=story.texts[0];
                tx.pointSize=size;
                tx.leading=Leading.AUTO;
                tx.autoLeading=120;
                story.paragraphs.everyItem().justification=Justification.LEFT_ALIGN;
                uprightPunctuation(tx, source);
                story.recompose();
                if (t.overflows || t.lines.length !== count) continue;
                t.fit(FitOptions.FRAME_TO_CONTENT);
                story.recompose();
                var b=t.geometricBounds;
                if (!t.overflows && t.lines.length === count &&
                    b[3]-b[1]<=q.width+0.01 && b[2]-b[0]<=q.height+0.01) {
                    // Left-aligned vertical frames can retain the entire trial height.
                    var low=0, high=b[2]-b[0];
                    for (var n=0; n<10 && high-low>0.2; n++) {
                        var mid=(low+high)/2;
                        t.geometricBounds=[b[0],b[1],b[0]+mid,b[3]];
                        story.recompose();
                        if (t.overflows || t.lines.length!==count) low=mid;
                        else high=mid;
                    }
                    t.geometricBounds=[b[0],b[1],b[0]+high,b[3]];
                    story.recompose();
                    if (t.overflows || t.lines.length!==count) continue;
                    row.text=v;
                    return;
                }
            }
        }
        throw Error("No bubble fit on page " + row.page + ", ID " + t.id);
    }

    function formatRow(row, page) {
        var template = row.templateId !== undefined ? frameById(row.templateId) : null;
        var fresh = row.action === "add" && !template;
        var t;
        if (fresh) {
            var bounds = page.bounds;
            t = page.textFrames.add({itemLayer: doc.layers.itemByName(row.layer)});
            t.geometricBounds = [bounds[0]+1, bounds[1]+1, bounds[2]-1, bounds[3]-1];
            t.parentStory.storyPreferences.storyOrientation = row.horizontal ?
                StoryHorizontalOrVertical.HORIZONTAL : StoryHorizontalOrVertical.VERTICAL;
        } else {
            t = row.action === "add" ? template.duplicate(page) : frameById(row.frameId);
        }
        var rotation = row.rotation !== undefined ? row.rotation : t.rotationAngle;
        var shear = row.shear !== undefined ? row.shear : t.shearAngle;
        t.rotationAngle = 0;
        t.shearAngle = 0;
        var source = row.text.replace(/\r\n/g, "\n");
        if (t.parentStory.storyPreferences.storyOrientation === StoryHorizontalOrVertical.VERTICAL)
            row.text = verticalText(row.text);
        t.contents = row.text.replace(/\r\n|\n/g, "\r");

        var text = t.parentStory.texts[0];
        if (template) copyTextStyle(text, template.parentStory.texts[0]);
        if (row.font) text.appliedFont = row.font;
        if (row.size !== undefined) text.pointSize = row.size;
        if (row.leading !== undefined) text.leading = row.leading;
        else if (fresh || row.fitColumns) text.leading = row.size * 1.2;
        if (row.glowPt !== undefined) {
            var glow = t.transparencySettings.outerGlowSettings;
            if (row.glowPt === 0) glow.applied = false;
            else glow.properties = {applied:true, blendMode:BlendMode.NORMAL,
                effectColor:doc.swatches.itemByName("Paper"), opacity:100, spread:80, size:row.glowPt};
        }
        if (row.horizontalScale !== undefined) text.horizontalScale = row.horizontalScale;
        if (row.verticalScale !== undefined) text.verticalScale = row.verticalScale;
        if (row.strokeWeight !== undefined) text.strokeWeight = row.strokeWeight;
        if (t.parentStory.storyPreferences.storyOrientation === StoryHorizontalOrVertical.VERTICAL) {
            uprightPunctuation(text, source);
        }

        t.parentStory.paragraphs.everyItem().justification = Justification.LEFT_ALIGN;
        t.parentStory.recompose();
        if (row.bubble) {
            if (rotation || shear || t.parentStory.storyPreferences.storyOrientation !== StoryHorizontalOrVertical.VERTICAL)
                throw Error("Bubble requires unrotated vertical text.");
            fitBubble(t, row, page);
        } else if (row.fitColumns || (fresh && !row.horizontal && row.fitColumns !== false)) {
            fitColumns(t, row, page);
        } else t.fit(FitOptions.FRAME_TO_CONTENT);
        t.rotationAngle = rotation;
        t.shearAngle = shear;
        var b = t.geometricBounds, pb = page.bounds;
        var x = pb[1]+row.xFraction*(pb[3]-pb[1]);
        var y = pb[0]+row.yFraction*(pb[2]-pb[0]);
        t.move(undefined, [x-(b[1]+b[3])/2, y-(b[0]+b[2])/2]);
        t.parentStory.recompose();
        return t;
    }

    function apply(pages) {
        if (!job.rows || !job.rows.length) throw Error("Provide job.rows with placement data.");
        var allowed = {}, edited = {};
        for (var i = 0; i < pages.length; i++) allowed["@" + pages[i].name] = pages[i];
        // Validate all rows before the first document mutation.
        for (var j = 0; j < job.rows.length; j++) {
            var row = job.rows[j], key = "@" + String(row.page);
            if (!allowed[key]) throw Error("Row outside job.pages: " + row.page);
            if (row.action !== "add" && row.action !== "edit") throw Error("Unknown action: " + row.action);
            if (typeof row.text !== "string" || !row.text.length ||
                !isCoordinate(row.xFraction) || !isCoordinate(row.yFraction)) {
                throw Error("Invalid text or position in row " + (j+1));
            }
            var fresh = row.action === "add" && row.templateId === undefined;
            if (row.bubble) validateBubble(row, allowed[key]);
            if (fresh) {
                var layer = row.layer && doc.layers.itemByName(row.layer);
                if (!layer || !layer.isValid || layer.locked || !layer.visible || !row.font)
                    throw Error("Provide a visible unlocked text layer and font in row " + (j+1));
            }
            if (row.font && (!app.fonts.itemByName(row.font).isValid ||
                app.fonts.itemByName(row.font).status !== FontStatus.INSTALLED))
                throw Error("Font unavailable: " + row.font);
            if ((fresh || row.fitColumns || row.size !== undefined) && !(typeof row.size === "number" && row.size > 0))
                throw Error("Positive size required in row " + (j+1));
            if (row.leading !== undefined && !(typeof row.leading === "number" && row.leading > 0))
                throw Error("Invalid leading in row " + (j+1));
            if (row.glowPt !== undefined && !(typeof row.glowPt === "number" && row.glowPt >= 0))
                throw Error("Invalid glowPt in row " + (j+1));
            if (row.fitColumns && (fresh ? row.horizontal :
                frameById(row.action === "edit" ? row.frameId : row.templateId).parentStory.storyPreferences.storyOrientation !== StoryHorizontalOrVertical.VERTICAL))
                throw Error("fitColumns requires vertical text.");
            if (row.templateId !== undefined) {
                if (row.action === "edit" && row.templateId === row.frameId) throw Error("Use a distinct exemplar, or omit templateId.");
                frameById(row.templateId);
            }
            if (row.action === "edit") {
                var t = frameById(row.frameId);
                if (!t.parentPage || t.parentPage.id !== allowed[key].id) throw Error("Frame not on the declared page: " + row.frameId);
                if (edited["@" + row.frameId]) throw Error("Frame repeated in plan: " + row.frameId);
                edited["@" + row.frameId] = true;
            }
        }
        var report = openReport("apply-result.tsv");
        try {
            writeRow(report, ["page", "frameId", "overflow", "text", "leftAligned", "lines", "expectedLines", "pageOK", "widthPt", "heightPt"]);
            app.doScript(function () {
                for (var k = 0; k < job.rows.length; k++) {
                    var row = job.rows[k];
                    var t = formatRow(row, allowed["@" + String(row.page)]);
                    var b = t.geometricBounds;
                    writeRow(report, [row.page, t.id, t.overflows, t.contents,
                        t.parentStory.texts[0].justification == Justification.LEFT_ALIGN,
                        t.lines.length, row.text.split(/\r\n|\r|\n/).length,
                        !!t.parentPage && t.parentPage.id === allowed["@" + String(row.page)].id,
                        b[3]-b[1], b[2]-b[0]]);
                }
            }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, "Manga typesetting batch");
        } catch (error) {
            writeRow(report, ["ERROR", error, error.line]);
            throw error;
        } finally {
            report.close();
        }
        return "Applied " + job.rows.length + " rows without saving; review before save.";
    }

    try {
        app.scriptPreferences.measurementUnit = MeasurementUnits.POINTS;
        app.scriptPreferences.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;
        var pages = getPages();
        if (job.mode === "inventory") return inventory(pages);
        if (job.mode === "proof") return proof(pages);
        if (job.mode === "apply") return apply(pages);
        if (job.mode === "save") {
            doc.save();
            return "Saved: " + doc.fullName.fsName;
        }
        throw Error("Unknown job mode: " + job.mode);
    } finally {
        app.scriptPreferences.measurementUnit = oldUnit;
        app.scriptPreferences.userInteractionLevel = oldUI;
    }
})(mangaJob);
