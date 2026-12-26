LinearMaps.layout = (function () {
  var core = LinearMaps.core;

  function getLabelRotation(config) {
    if (config.LABEL_MODE === "vertical") return 90;
    return 90 + config.LABEL_TILT;
  }

  function getStationStrokeWidth(config) {
    if (config.STATION_STROKE_WIDTH !== null && config.STATION_STROKE_WIDTH !== undefined) {
      return config.STATION_STROKE_WIDTH;
    }
    return Math.max(2, Math.round(config.LINE_STROKE * 0.35));
  }

  function getMarkerScale(config) {
    return typeof config.MARKER_SCALE === "number" && config.MARKER_SCALE > 0 ? config.MARKER_SCALE : 1;
  }

  function clamp(value, minimum, maximum) {
    return Math.max(minimum, Math.min(maximum, value));
  }

  function getConnections(station, lineId, network) {
    var connections = [];
    var i;
    var id;
    if (!station || !core.isArray(station.connections) || !network) return connections;
    for (i = 0; i < station.connections.length; i++) {
      id = station.connections[i];
      if (id === lineId || !core.getMapValue(network, id)) continue;
      connections.push({ id: id, definition: core.getMapValue(network, id) });
    }
    return connections;
  }

  function getConnectionBlockHeight(station, lineId, network, config) {
    var connections = getConnections(station, lineId, network);
    var scale = getMarkerScale(config);
    if (!connections.length || !config.DRAW_CONNECTIONS) return 0;
    return connections.length * config.CONNECTION_SIZE * scale +
      (connections.length - 1) * config.CONNECTION_Y_SPACING * scale;
  }

  function getIconScale(icon, config) {
    var scale = icon && typeof icon.scale === "number" ? icon.scale : 1;
    return clamp(scale, config.ICON_MIN_SCALE, config.ICON_MAX_SCALE);
  }

  // Build a row-major icon grid. Each row is centered independently and each
  // icon can have its own scale without changing the grid's row count.
  function getIconGrid(icons, config) {
    var rows = [];
    var scale = getMarkerScale(config);
    var i;
    var rowIndex;
    var row;
    var item;
    var iconScale;
    var size;
    var rowWidth;
    var rowHeight;
    var x;
    var y;

    if (!config.DRAW_ICONS || !core.isArray(icons) || !icons.length) {
      return { rows: [], width: 0, height: 0 };
    }

    for (i = 0; i < icons.length; i++) {
      rowIndex = Math.floor(i / config.ICON_MAX_PER_ROW);
      if (!rows[rowIndex]) rows[rowIndex] = [];
      iconScale = getIconScale(icons[i], config);
      size = config.ICON_SIZE * scale * iconScale;
      rows[rowIndex].push({
        key: icons[i].key,
        scale: iconScale,
        size: size,
        xOffset: 0,
        yOffset: 0
      });
    }

    y = 0;
    for (rowIndex = 0; rowIndex < rows.length; rowIndex++) {
      row = rows[rowIndex];
      rowWidth = 0;
      rowHeight = 0;
      for (i = 0; i < row.length; i++) {
        item = row[i];
        rowWidth += item.size;
        if (i > 0) rowWidth += config.ICON_X_GAP * scale;
        rowHeight = Math.max(rowHeight, item.size);
      }
      x = -rowWidth / 2;
      for (i = 0; i < row.length; i++) {
        item = row[i];
        item.xOffset = x + item.size / 2;
        item.yOffset = (rowHeight - item.size) / 2;
        x += item.size + config.ICON_X_GAP * scale;
      }
      rows[rowIndex].width = rowWidth;
      rows[rowIndex].height = rowHeight;
      rows[rowIndex].yOffset = y;
      y += rowHeight + config.ICON_Y_SPACING * scale;
    }

    var totalHeight = rows.length ? y - config.ICON_Y_SPACING * scale : 0;
    var totalWidth = 0;
    for (rowIndex = 0; rowIndex < rows.length; rowIndex++) {
      totalWidth = Math.max(totalWidth, rows[rowIndex].width);
    }
    return { rows: rows, width: totalWidth, height: totalHeight };
  }

  function getMaxConnectionBlockHeight(stations, lineId, network, config) {
    var maximum = 0;
    var i;
    var height;
    for (i = 0; i < stations.length; i++) {
      height = getConnectionBlockHeight(stations[i], lineId, network, config);
      maximum = Math.max(maximum, height);
    }
    return maximum;
  }

  function getMarkerOrigins(stations, lineId, network, config, baselineY) {
    var scale = getMarkerScale(config);
    var dotBottomY = baselineY - config.STATION_RADIUS;
    var connectionHeight = getMaxConnectionBlockHeight(stations, lineId, network, config);
    var connectionTopY = dotBottomY - config.CONNECTION_Y_GAP * scale;
    var iconTopY;
    if (connectionHeight > 0) {
      iconTopY = connectionTopY - connectionHeight - config.ICON_Y_GAP * scale;
    } else {
      iconTopY = dotBottomY - config.CONNECTION_Y_GAP * scale;
    }
    return {
      dotBottomY: dotBottomY,
      connectionTopY: connectionTopY,
      connectionHeight: connectionHeight,
      iconTopY: iconTopY
    };
  }

  function computeLineGeometry(stationCount, terminalMetrics, config) {
    var padLeft = config.H_PADDING;
    var padRight = config.H_PADDING;
    var leftOverhang = terminalMetrics && terminalMetrics.first ? terminalMetrics.first.leftOverhang : 0;
    var rightOverhang = terminalMetrics && terminalMetrics.last ? terminalMetrics.last.rightOverhang : 0;

    if (config.AUTO_PAD_TERMINALS) {
      padRight += Math.min(
        config.PAD_MAX_EXTRA,
        Math.max(0, rightOverhang + config.PAD_RIGHT_MARGIN - config.H_PADDING)
      );
      if (config.PAD_CHECK_LEFT) {
        padLeft += Math.min(
          config.PAD_MAX_EXTRA,
          Math.max(0, leftOverhang + config.PAD_LEFT_MARGIN - config.H_PADDING)
        );
      }
    }

    var lineLeft = padLeft;
    var lineRight = config.ARTBOARD_WIDTH - padRight;
    if (lineRight - lineLeft < 200) {
      lineLeft = config.H_PADDING;
      lineRight = config.ARTBOARD_WIDTH - config.H_PADDING;
    }

    var spacing = stationCount > 1 ? (lineRight - lineLeft) / (stationCount - 1) : 0;
    var positions = [];
    var i;
    for (i = 0; i < stationCount; i++) positions.push(lineLeft + i * spacing);
    return {
      left: lineLeft,
      right: lineRight,
      spacing: spacing,
      positions: positions,
      padLeft: padLeft,
      padRight: padRight
    };
  }

  // Illustrator geometricBounds/visibleBounds are [left, top, right, bottom]
  // with Y increasing upwards. Keep that convention explicit at the geometry
  // boundary so drawing code does not accidentally mix SVG and Illustrator Y.
  function boundsOf(item) {
    if (!item) return null;
    var b = item.visibleBounds || item.geometricBounds;
    if (!b || b.length !== 4) return null;
    return { left: b[0], top: b[1], right: b[2], bottom: b[3] };
  }

  function unionBounds(a, b) {
    if (!a) return b ? { left: b.left, top: b.top, right: b.right, bottom: b.bottom } : null;
    if (!b) return a;
    return {
      left: Math.min(a.left, b.left), top: Math.max(a.top, b.top),
      right: Math.max(a.right, b.right), bottom: Math.min(a.bottom, b.bottom)
    };
  }

  function expandBounds(bounds, amount) {
    if (!bounds) return null;
    return {
      left: bounds.left - amount, top: bounds.top + amount,
      right: bounds.right + amount, bottom: bounds.bottom - amount
    };
  }

  function offsetBounds(bounds, dx, dy) {
    if (!bounds) return null;
    return {
      left: bounds.left + dx, top: bounds.top + dy,
      right: bounds.right + dx, bottom: bounds.bottom + dy
    };
  }

  function getTitleReserve(config) {
    if (!config.DRAW_TITLE || !config.RESERVE_TITLE_BAND) return 0;
    return config.TITLE_FONT_SIZE * 1.35 + config.TITLE_BAND_PADDING +
      config.TITLE_TOP_FROM_TOP + config.TITLE_BAND_LINE_GAP;
  }

  function getFooterHeight(config) {
    return config.FOOTER_TEXT ? config.FOOTER_FONT_SIZE * 1.2 : 0;
  }

  // Legacy estimate retained for callers that only have a top coordinate.
  // New rendering uses calculateArtboardLayout with measured bounds instead.
  function calculateArtboardHeight(contentTop, config) {
    if (!config.AUTO_HEIGHT) return config.ARTBOARD_HEIGHT;
    return Math.ceil(Math.max(
      config.MIN_HEIGHT,
      contentTop + getTitleReserve(config) + config.MARKER_FOOTER_GAP +
        getFooterHeight(config) + config.FOOTER_BOTTOM_MARGIN
    ));
  }

  /*
   * Calculate vertical placement from measured Illustrator bounds.
   *
   * content/header/footer are bounds in the provisional document coordinate
   * system. The header moves with the artboard's top edge; the footer is
   * aligned so its measured bottom is FOOTER_BOTTOM_MARGIN above the bottom
   * edge. Station content is lifted only when needed to clear the footer.
   * The returned offsets are applied by the Illustrator adapter.
   */
  function calculateArtboardLayout(content, header, footer, config, provisionalHeight) {
    var footerHeight = footer ? footer.top - footer.bottom : 0;
    var footerOffsetY = footer ? config.FOOTER_BOTTOM_MARGIN - footer.bottom : 0;
    var finalFooterTop = footer ? footer.top + footerOffsetY : null;
    var contentOffsetY = 0;

    if (content) {
      // The footer's final bottom is FOOTER_BOTTOM_MARGIN. Lift station
      // content only as much as needed to clear the final footer top.
      var requiredContentBottom = footer ?
        finalFooterTop + config.MARKER_FOOTER_GAP : 0;
      contentOffsetY = Math.max(0, requiredContentBottom - content.bottom);
    }

    var finalContentTop = content ? content.top + contentOffsetY : null;
    var height = Math.max(provisionalHeight, config.MIN_HEIGHT);

    if (header) {
      if (content) {
        // headerOffsetY is height - provisionalHeight. Require at least
        // TITLE_BAND_LINE_GAP between the header and station content.
        height = Math.max(height, provisionalHeight + finalContentTop +
          config.TITLE_BAND_LINE_GAP - header.bottom);
      }
      if (footer) {
        height = Math.max(height, provisionalHeight + finalFooterTop +
          config.MARKER_FOOTER_GAP - header.bottom);
      }
      // Keep the header inside the final artboard as well.
      height = Math.max(height, provisionalHeight - header.bottom);
    }
    if (content) height = Math.max(height, finalContentTop);
    if (footer) height = Math.max(height, finalFooterTop);

    height = Math.ceil(height);
    var headerOffsetY = height - provisionalHeight;
    return {
      height: height,
      provisionalHeight: provisionalHeight,
      contentOffsetY: contentOffsetY,
      headerOffsetY: headerOffsetY,
      footerOffsetY: footerOffsetY,
      footerHeight: footerHeight,
      contentBounds: content ? offsetBounds(content, 0, contentOffsetY) : null,
      headerBounds: header ? offsetBounds(header, 0, headerOffsetY) : null,
      footerBounds: footer ? offsetBounds(footer, 0, footerOffsetY) : null
    };
  }

  return {
    getLabelRotation: getLabelRotation,
    getStationStrokeWidth: getStationStrokeWidth,
    getMarkerScale: getMarkerScale,
    getConnections: getConnections,
    getConnectionBlockHeight: getConnectionBlockHeight,
    getIconGrid: getIconGrid,
    getMaxConnectionBlockHeight: getMaxConnectionBlockHeight,
    getMarkerOrigins: getMarkerOrigins,
    computeLineGeometry: computeLineGeometry,
    boundsOf: boundsOf,
    unionBounds: unionBounds,
    expandBounds: expandBounds,
    offsetBounds: offsetBounds,
    getTitleReserve: getTitleReserve,
    getFooterHeight: getFooterHeight,
    calculateArtboardHeight: calculateArtboardHeight,
    calculateArtboardLayout: calculateArtboardLayout
  };
})();
