LinearMaps.app = (function () {
  var core = LinearMaps.core;
  var data = LinearMaps.data;
  var illustrator = LinearMaps.illustrator;
  var layout = LinearMaps.layout;

  function getRootFolder() {
    if (LinearMaps.rootFolder) return LinearMaps.rootFolder;
    var scriptFolder = illustrator.getScriptFolder();
    if (!scriptFolder) throw new Error("Could not determine the script folder.");
    return scriptFolder;
  }

  function getAssetFolders(rootFolder) {
    var assets = Folder(rootFolder.fsName + "/assets");
    return {
      connections: assets.exists ? Folder(assets.fsName + "/connections") : null,
      icons: assets.exists ? Folder(assets.fsName + "/icons") : null
    };
  }

  function selectLinesFolder(rootFolder) {
    var linesFolder = Folder(rootFolder.fsName + "/lines");
    if (!linesFolder.exists) {
      linesFolder = Folder.selectDialog("Select folder containing line JSON files");
      if (!linesFolder) throw new Error("No lines folder selected.");
    }
    return linesFolder;
  }

  function resolveFonts(config) {
    return {
      label: illustrator.getFontOrArial(config.FONT_LABEL_NAME),
      title: illustrator.getFontOrArial(config.FONT_TITLE_NAME),
      subtitle: illustrator.getFontOrArial(config.FONT_SUBTITLE_NAME),
      footer: illustrator.getFontOrArial(config.FONT_FOOTER_NAME),
      connection: illustrator.getFontOrArial(config.FONT_LABEL_NAME)
    };
  }

  function describeLine(line) {
    var source = line.sourceFile && line.sourceFile.fsName ? line.sourceFile.fsName : "unknown source";
    return line.system + " / " + line.name + " (" + source + ")";
  }

  function closeDocument(doc) {
    if (!doc) return;
    try { doc.close(SaveOptions.DONOTSAVECHANGES); }
    catch (error) { /* Preserve the original rendering error. */ }
  }

  function renderLine(line, config, fonts, assetFolders, exportBaseFolder, warnings) {
    var doc = null;
    try {
      doc = app.documents.add(DocumentColorSpace.RGB, config.ARTBOARD_WIDTH, config.ARTBOARD_HEIGHT);
      doc.rulerUnits = RulerUnits.Pixels;
      doc.artboards[0].artboardRect = [0, config.ARTBOARD_HEIGHT, config.ARTBOARD_WIDTH, 0];
      illustrator.addWhiteBackground(doc, config);

      illustrator.drawStationLine(doc, line, config, fonts, assetFolders, warnings);

      if (config.AUTO_HEIGHT) {
        var contentTop = illustrator.getMaxTopOfAllItems(doc);
        var height = layout.calculateArtboardHeight(contentTop, config);
        illustrator.resizeArtboardHeight(doc, height, config);
      }

      var title = illustrator.drawTitle(doc, line, config, fonts.title);
      illustrator.drawSubtitle(
        doc, line, config, fonts.subtitle, title ? title.outlineLeft : null
      );
      illustrator.drawFooter(doc, config, fonts.footer);

      var destination = null;
      if (config.EXPORT_SVG) {
        if (config.OUTLINE_TEXT_FOR_SVG) illustrator.outlineAllText(doc);
        destination = illustrator.exportLine(doc, line, config, exportBaseFolder);
      }
      if (config.CLOSE_AFTER_EXPORT) {
        doc.close(SaveOptions.DONOTSAVECHANGES);
        doc = null;
      }
      return destination;
    } catch (error) {
      closeDocument(doc);
      var message = error && error.message ? error.message : String(error);
      var context = describeLine(line) + ": ";
      if (message.indexOf(context) === 0) throw error;
      throw new Error(context + message);
    }
  }

  function run() {
    var result = { ok: false, exported: [], failures: [], warnings: [] };
    var rootFolder;
    var config;
    var discovered;
    var exportBaseFolder;
    var fonts;
    var assetFolders;
    var i;

    try {
      rootFolder = getRootFolder();
      config = core.buildConfig(rootFolder);
      for (i = 0; i < config.__WARNINGS__.length; i++) result.warnings.push(config.__WARNINGS__[i]);
      discovered = data.discoverLines(selectLinesFolder(rootFolder));
      for (i = 0; i < discovered.warnings.length; i++) result.warnings.push(discovered.warnings[i]);
      exportBaseFolder = config.EXPORT_SVG ?
        illustrator.resolveExportBaseFolder(rootFolder, config) : null;
      fonts = resolveFonts(config);
      assetFolders = getAssetFolders(rootFolder);
      if (config.EXPORT_SVG) {
        illustrator.validateExportDestinations(discovered.lines, config, exportBaseFolder);
      }
    } catch (error) {
      result.error = error && error.message ? error.message : String(error);
      alert("Linear maps setup failed:\n\n" + result.error);
      return result;
    }

    for (i = 0; i < discovered.lines.length; i++) {
      try {
        var destination = renderLine(
          discovered.lines[i], config, fonts, assetFolders, exportBaseFolder, result.warnings
        );
        if (destination) result.exported.push(destination.fsName);
      } catch (error) {
        result.failures.push(error && error.message ? error.message : String(error));
        result.error = result.failures[result.failures.length - 1];
        alert(
          "Linear maps batch failed at " + describeLine(discovered.lines[i]) + ".\n\n" +
          result.error + "\n\nExported " + result.exported.length + " of " +
          discovered.lines.length + " map(s) before the failure. No success is claimed for the remaining maps."
        );
        return result;
      }
    }

    result.ok = true;
    var message = "Generated " + discovered.lines.length + " diagram(s) from JSON.";
    if (config.EXPORT_SVG) {
      message += "\n\nExported " + result.exported.length + " SVG(s) to:\n" + exportBaseFolder.fsName;
      if (result.exported.length !== discovered.lines.length) {
        result.ok = false;
        result.error = "Not every map produced an SVG export.";
        alert(message + "\n\n" + result.error);
        return result;
      }
    }
    if (result.warnings.length) message += "\n\nWarnings:\n\n" + result.warnings.join("\n");
    alert(message);
    return result;
  }

  return { run: run, renderLine: renderLine, describeLine: describeLine };
})();
