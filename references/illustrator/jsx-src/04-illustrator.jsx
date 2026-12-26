LinearMaps.illustrator = (function () {
  var core = LinearMaps.core;
  var layout = LinearMaps.layout;

  function getScriptFolder() {
    try { return File($.fileName).parent; }
    catch (error) { return null; }
  }

  function getFontOrArial(fontName) {
    var name = core.trim(fontName || "ArialMT");
    try { return app.textFonts.getByName(name); }
    catch (error) { return app.textFonts.getByName("ArialMT"); }
  }

  function getArtboardHeight(doc) {
    var rect = doc.artboards[0].artboardRect;
    return rect[1] - rect[3];
  }

  function addWhiteBackground(doc, config) {
    var height = getArtboardHeight(doc);
    var background = doc.pathItems.rectangle(height, 0, config.ARTBOARD_WIDTH, height);
    background.stroked = false;
    background.filled = true;
    background.fillColor = core.makeRGB("#FFFFFF");
    background.zOrder(ZOrderMethod.SENDTOBACK);
    background.locked = true;
    background.name = "bg-white";
    return background;
  }

  function resizeArtboardHeight(doc, height, config) {
    doc.artboards[0].artboardRect = [0, height, config.ARTBOARD_WIDTH, 0];
    for (var i = doc.pathItems.length - 1; i >= 0; i--) {
      var item = doc.pathItems[i];
      if (item.name === "bg-white") {
        try { item.locked = false; } catch (error) {}
        try { item.remove(); } catch (error2) {}
        break;
      }
    }
    addWhiteBackground(doc, config);
  }

  function getMaxTopOfTextFrames(doc) {
    var maximum = 0;
    for (var i = 0; i < doc.textFrames.length; i++) {
      var frame = doc.textFrames[i];
      if (frame.name === "footer") continue;
      try { maximum = Math.max(maximum, frame.geometricBounds[1]); }
      catch (error) {}
    }
    return maximum;
  }

  function getMaxTopOfAllItems(doc) {
    var maximum = getMaxTopOfTextFrames(doc);
    var collections = [doc.pathItems, doc.placedItems, doc.groupItems];
    for (var c = 0; c < collections.length; c++) {
      for (var i = 0; i < collections[c].length; i++) {
        var item = collections[c][i];
        if (item.name === "bg-white") continue;
        try { maximum = Math.max(maximum, item.geometricBounds[1]); }
        catch (error) {}
      }
    }
    return maximum;
  }

  function createTextFrame(doc, text, options) {
    var frame = doc.textFrames.add();
    frame.contents = text;
    frame.textRange.characterAttributes.size = options.size;
    frame.textRange.characterAttributes.textFont = options.font;
    frame.textRange.characterAttributes.fillColor = core.makeRGB(options.color);
    frame.textRange.paragraphAttributes.justification = options.justification;
    if (options.name) frame.name = options.name;
    return frame;
  }

  function drawFooter(doc, config, font) {
    if (!config.FOOTER_TEXT) return null;
    var footer = createTextFrame(doc, config.FOOTER_TEXT, {
      size: config.FOOTER_FONT_SIZE,
      font: font,
      color: config.FOOTER_COLOR,
      justification: Justification.CENTER,
      name: "footer"
    });
    var bounds = footer.geometricBounds;
    footer.left = (config.ARTBOARD_WIDTH - (bounds[2] - bounds[0])) / 2;
    footer.top = config.FOOTER_BOTTOM_MARGIN;
    return footer;
  }

  function getOutlinedLeft(frame) {
    var duplicate = null;
    var group = null;
    try {
      duplicate = frame.duplicate();
      duplicate.hidden = true;
      app.redraw();
      group = duplicate.createOutline();
      app.redraw();
      var left = group.geometricBounds[0];
      try { group.remove(); } catch (error) {}
      try { duplicate.remove(); } catch (error2) {}
      return left;
    } catch (error3) {
      try { if (group) group.remove(); } catch (error4) {}
      try { if (duplicate) duplicate.remove(); } catch (error5) {}
      try { return frame.geometricBounds[0]; }
      catch (error6) { return frame.left; }
    }
  }

  function snapTextOutlineLeft(frame, targetX) {
    var left = getOutlinedLeft(frame);
    frame.left += targetX - left;
    app.redraw();
    return getOutlinedLeft(frame);
  }

  function drawTitle(doc, line, config, font) {
    if (!config.DRAW_TITLE) return null;
    var text = core.applyTemplate(config.TITLE_TEMPLATE, line);
    if (!core.trim(text)) return null;
    var height = getArtboardHeight(doc);
    var title = createTextFrame(doc, text, {
      size: config.TITLE_FONT_SIZE,
      font: font,
      color: config.TITLE_COLOR,
      justification: Justification.LEFT,
      name: "title"
    });
    title.left = config.TITLE_LEFT;
    title.top = height - config.TITLE_TOP_FROM_TOP;
    var outlineLeft = snapTextOutlineLeft(title, config.TITLE_LEFT);
    return { frame: title, outlineLeft: outlineLeft };
  }

  function drawSubtitle(doc, line, config, font, alignTo) {
    if (!config.DRAW_SUBTITLE) return null;
    var text = core.applyTemplate(config.SUBTITLE_TEMPLATE, line);
    if (!core.trim(text)) return null;
    var height = getArtboardHeight(doc);
    var subtitle = createTextFrame(doc, text, {
      size: config.SUBTITLE_FONT_SIZE,
      font: font,
      color: config.SUBTITLE_COLOR,
      justification: Justification.LEFT,
      name: "subtitle"
    });
    subtitle.left = config.SUBTITLE_LEFT;
    subtitle.top = height - config.SUBTITLE_TOP_FROM_TOP;
    var target = alignTo !== null && alignTo !== undefined ? alignTo : config.SUBTITLE_LEFT;
    snapTextOutlineLeft(subtitle, target);
    return subtitle;
  }

  function measureLabelOverhang(doc, labels, anchorX, anchorY, rotation, font, config) {
    var frame = createTextFrame(doc, labels.join("\r"), {
      size: config.FONT_SIZE,
      font: font,
      color: "#000000",
      justification: Justification.LEFT
    });
    frame.left = anchorX;
    frame.top = anchorY;
    frame.rotate(rotation);
    var bounds = frame.geometricBounds;
    frame.left += anchorX - bounds[0];
    frame.left += config.LABEL_X_NUDGE;
    bounds = frame.geometricBounds;
    var result = {
      leftOverhang: Math.max(0, anchorX - bounds[0]),
      rightOverhang: Math.max(0, bounds[2] - anchorX)
    };
    frame.remove();
    return result;
  }

  function measureTerminalPadding(doc, stations, config, rotation, font) {
    var first = measureLabelOverhang(
      doc, stations[0].labels, config.H_PADDING, config.BASELINE_Y, rotation, font, config
    );
    var last = measureLabelOverhang(
      doc, stations[stations.length - 1].labels,
      config.ARTBOARD_WIDTH - config.H_PADDING, config.BASELINE_Y, rotation, font, config
    );
    return { first: first, last: last };
  }

  function findAsset(folder, key) {
    if (!folder || !folder.exists) return null;
    var extensions = [".svg", ".png", ".jpg", ".jpeg"];
    for (var i = 0; i < extensions.length; i++) {
      var file = File(folder.fsName + "/" + key + extensions[i]);
      if (file.exists) return file;
    }
    return null;
  }

  function placeAsset(doc, assetFile, centerX, centerY, targetSize) {
    var item = null;
    try {
      item = doc.placedItems.add();
      item.file = assetFile;
      item.embed();
      var bounds = item.geometricBounds;
      var width = bounds[2] - bounds[0];
      var height = bounds[1] - bounds[3];
      if (width <= 0 || height <= 0) {
        item.remove();
        return null;
      }
      var scale = targetSize / Math.max(width, height) * 100;
      item.resize(scale, scale);
      bounds = item.geometricBounds;
      width = bounds[2] - bounds[0];
      height = bounds[1] - bounds[3];
      item.left = centerX - width / 2;
      item.top = centerY + height / 2;
      item.name = "icon-" + assetFile.name;
      return item;
    } catch (error) {
      if (item) {
        try { item.remove(); } catch (error2) {}
      }
      return null;
    }
  }

  function measurePillWidth(doc, text, font, config, scale) {
    var frame = createTextFrame(doc, text, {
      size: config.CONNECTION_FONT_SIZE,
      font: font,
      color: "#FFFFFF",
      justification: Justification.CENTER
    });
    var bounds = frame.geometricBounds;
    var width = bounds[2] - bounds[0];
    frame.remove();
    return Math.max(config.CONNECTION_PILL_MIN_WIDTH * scale, width + 10);
  }

  function drawConnectionMarkers(doc, station, line, config, fonts, origins, x, assetFolder) {
    if (!config.DRAW_CONNECTIONS) return;
    var connections = layout.getConnections(station, line.id, line.network);
    var scale = layout.getMarkerScale(config);
    var i;
    for (i = 0; i < connections.length; i++) {
      var connection = connections[i];
      var definition = connection.definition;
      var markerTop = origins.connectionTopY - i * (config.CONNECTION_SIZE * scale + config.CONNECTION_Y_SPACING * scale);
      var asset = findAsset(assetFolder, connection.id);
      if (asset) {
        placeAsset(doc, asset, x, markerTop - config.CONNECTION_SIZE * scale / 2, config.CONNECTION_SIZE * scale);
        continue;
      }

      var shortLabel = core.trim(definition.short_label || "");
      var useCircle = shortLabel.length > 0 && shortLabel.length <= 2;
      var displayLabel = useCircle ? shortLabel : definition.label;
      var markerWidth;
      var markerHeight = config.CONNECTION_SIZE * scale;
      var cornerRadius;
      if (useCircle) {
        markerWidth = markerHeight;
        cornerRadius = markerHeight;
      } else {
        markerWidth = measurePillWidth(doc, displayLabel, fonts.connection, config, scale);
        cornerRadius = config.CONNECTION_PILL_RADIUS * scale;
      }
      var markerLeft = x - markerWidth / 2;
      var shape = doc.pathItems.roundedRectangle(
        markerTop, markerLeft, markerWidth, markerHeight, cornerRadius * 2, cornerRadius * 2
      );
      shape.filled = true;
      shape.stroked = false;
      shape.fillColor = core.makeRGB(definition.color);
      shape.name = "connection-" + connection.id;

      var label = createTextFrame(doc, displayLabel, {
        size: config.CONNECTION_FONT_SIZE,
        font: fonts.connection,
        color: "#FFFFFF",
        justification: Justification.CENTER,
        name: "connection-label-" + connection.id
      });
      var bounds = label.geometricBounds;
      var labelWidth = bounds[2] - bounds[0];
      var labelHeight = bounds[1] - bounds[3];
      label.left = x - labelWidth / 2;
      label.top = markerTop - markerHeight / 2 + labelHeight / 2;
    }
  }

  function drawIconGrid(doc, station, config, origins, x, assetFolder, warnings) {
    if (!config.DRAW_ICONS || !station.icons.length) return;
    var grid = layout.getIconGrid(station.icons, config);
    var i;
    var rowIndex;
    var row;
    var item;
    for (rowIndex = 0; rowIndex < grid.rows.length; rowIndex++) {
      row = grid.rows[rowIndex];
      for (i = 0; i < row.length; i++) {
        item = row[i];
        var asset = findAsset(assetFolder, item.key);
        if (!asset) {
          var warning = "Missing icon asset '" + item.key + "' for station '" + station.id + "'.";
          if (core.indexOf(warnings, warning) === -1) warnings.push(warning);
          continue;
        }
        var centerX = x + item.xOffset;
        var centerY = origins.iconTopY - row.yOffset - item.yOffset - item.size / 2;
        if (!placeAsset(doc, asset, centerX, centerY, item.size)) {
          var failure = "Could not place icon asset '" + item.key + "' for station '" + station.id + "'.";
          if (core.indexOf(warnings, failure) === -1) warnings.push(failure);
        }
      }
    }
  }

  function drawStationLine(doc, line, config, fonts, assetFolders, warnings) {
    var rotation = layout.getLabelRotation(config);
    var terminalMetrics = config.AUTO_PAD_TERMINALS ?
      measureTerminalPadding(doc, line.stations, config, rotation, fonts.label) : null;
    var geometry = layout.computeLineGeometry(line.stations.length, terminalMetrics, config);
    var origins = layout.getMarkerOrigins(
      line.stations, line.id, line.network, config, config.BASELINE_Y
    );
    var strokeWidth = layout.getStationStrokeWidth(config);
    var i;

    if (config.LINE_OUTLINE_ENABLED) {
      var outline = doc.pathItems.add();
      outline.stroked = true;
      outline.filled = false;
      outline.strokeWidth = config.LINE_STROKE + config.LINE_OUTLINE_WIDTH * 2;
      outline.strokeCap = StrokeCap.ROUNDENDCAP;
      outline.strokeColor = core.makeRGB(config.LINE_OUTLINE_COLOR);
      outline.setEntirePath([[geometry.left, config.BASELINE_Y], [geometry.right, config.BASELINE_Y]]);
      outline.name = "line-outline";
    }

    var lineItem = doc.pathItems.add();
    lineItem.stroked = true;
    lineItem.filled = false;
    lineItem.strokeWidth = config.LINE_STROKE;
    lineItem.strokeCap = StrokeCap.ROUNDENDCAP;
    lineItem.strokeColor = core.makeRGB(line.color);
    lineItem.setEntirePath([[geometry.left, config.BASELINE_Y], [geometry.right, config.BASELINE_Y]]);
    lineItem.name = "line";

    for (i = 0; i < line.stations.length; i++) {
      var station = line.stations[i];
      var x = geometry.positions[i];
      var dot = doc.pathItems.ellipse(
        config.BASELINE_Y + config.STATION_RADIUS,
        x - config.STATION_RADIUS,
        config.STATION_RADIUS * 2,
        config.STATION_RADIUS * 2
      );
      dot.filled = true;
      dot.stroked = true;
      dot.fillColor = core.makeRGB("#FFFFFF");
      dot.strokeColor = core.makeRGB(config.STATION_OUTLINE);
      dot.strokeWidth = strokeWidth;
      dot.name = "station-" + station.id;

      var label = createTextFrame(doc, station.labels.join("\r"), {
        size: config.FONT_SIZE,
        font: fonts.label,
        color: "#000000",
        justification: Justification.LEFT,
        name: "station-label-" + station.id
      });
      label.left = x;
      label.top = config.BASELINE_Y;
      label.rotate(rotation);
      var bounds = label.geometricBounds;
      label.left += x - bounds[0];
      label.left += config.LABEL_X_NUDGE;
      bounds = label.geometricBounds;
      var lineTopY = config.BASELINE_Y + config.LINE_STROKE / 2;
      label.top += lineTopY + config.LABEL_CLEARANCE - bounds[3];

      drawConnectionMarkers(
        doc, station, line, config, fonts, origins, x, assetFolders.connections
      );
      drawIconGrid(doc, station, config, origins, x, assetFolders.icons, warnings);
    }
    return geometry;
  }

  function outlineAllText(doc) {
    // Work backwards because remove() changes the textFrames collection. The
    // original frame must be removed as well as creating its outline group;
    // otherwise live text can be exported in addition to the outlined paths.
    for (var i = doc.textFrames.length - 1; i >= 0; i--) {
      var frame = doc.textFrames[i];
      var label = frame.contents ? frame.contents.substring(0, 40) : "(unnamed)";
      try {
        frame.createOutline();
        frame.remove();
      } catch (error) {
        throw new Error("Could not outline text '" + label + "': " + (error.message || error));
      }
    }
  }

  function exportAsSVG(doc, destination) {
    var options = new ExportOptionsSVG();
    options.embedRasterImages = true;
    options.fontSubsetting = SVGFontSubsetting.GLYPHSUSED;
    options.coordinatePrecision = 2;
    options.cssProperties = SVGCSSPropertyLocation.PRESENTATIONATTRIBUTES;
    doc.exportFile(destination, ExportType.SVG, options);
  }

  function ensureFolder(parent, name) {
    var folder = Folder(parent.fsName + "/" + name);
    if (!folder.exists && !folder.create()) {
      throw new Error("Could not create folder: " + folder.fsName);
    }
    return folder;
  }

  function resolveExportBaseFolder(baseFolder, config) {
    var destination = core.trim(config.EXPORT_DESTINATION_FOLDER || "");
    if (!destination) return baseFolder;
    var absolute = /^[A-Za-z]\:/.test(destination) || destination.charAt(0) === "/" || destination.charAt(0) === "\\";
    var folder = absolute ? Folder(destination) : Folder(baseFolder.fsName + "/" + destination);
    if (!folder.exists && !folder.create()) throw new Error("Could not create export destination: " + folder.fsName);
    return folder;
  }

  function getExportDestination(line, config, baseFolder) {
    if (!config.EXPORT_SVG || !baseFolder) return null;
    var targetFolder = baseFolder;
    if (config.EXPORT_GROUP_BY_SYSTEM) targetFolder = ensureFolder(baseFolder, core.safeFileName(line.system));
    var baseName = core.safeFileName(core.applyTemplate(config.EXPORT_FILENAME_TEMPLATE, line));
    if (!baseName) baseName = core.safeFileName(line.name || (line.system + "-" + line.id));
    if (!baseName) throw new Error("Could not determine an export filename for " + line.sourceFile.fsName);
    return File(targetFolder.fsName + "/" + baseName + ".svg");
  }

  function exportLine(doc, line, config, baseFolder) {
    if (!config.EXPORT_SVG || !baseFolder) return null;
    var destination = getExportDestination(line, config, baseFolder);
    exportAsSVG(doc, destination);
    if (!destination.exists) {
      throw new Error("Illustrator did not create the expected SVG: " + destination.fsName);
    }
    return destination;
  }

  function validateExportDestinations(lines, config, baseFolder) {
    var destinations = core.createMap();
    for (var i = 0; i < lines.length; i++) {
      var destination = getExportDestination(lines[i], config, baseFolder);
      if (!destination) continue;
      var key = destination.fsName;
      if (core.getMapValue(destinations, key)) {
        throw new Error("Export filename collision: " + key + " is used by " +
          core.getMapValue(destinations, key) + " and " + lines[i].sourceFile.fsName);
      }
      core.setMapValue(destinations, key, lines[i].sourceFile.fsName);
    }
  }

  return {
    getScriptFolder: getScriptFolder,
    getFontOrArial: getFontOrArial,
    getArtboardHeight: getArtboardHeight,
    addWhiteBackground: addWhiteBackground,
    resizeArtboardHeight: resizeArtboardHeight,
    getMaxTopOfAllItems: getMaxTopOfAllItems,
    drawFooter: drawFooter,
    drawTitle: drawTitle,
    drawSubtitle: drawSubtitle,
    drawStationLine: drawStationLine,
    outlineAllText: outlineAllText,
    exportLine: exportLine,
    getExportDestination: getExportDestination,
    validateExportDestinations: validateExportDestinations,
    resolveExportBaseFolder: resolveExportBaseFolder
  };
})();
