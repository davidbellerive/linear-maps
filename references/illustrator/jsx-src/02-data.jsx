LinearMaps.data = (function () {
  var core = LinearMaps.core;

  function withSource(error, file) {
    if (!file || !file.fsName) return error;
    var message = error.message || String(error);
    if (message.indexOf(file.fsName) !== -1) return error;
    return new Error(file.fsName + ": " + message);
  }

  function requireObject(value, description) {
    if (!core.isPlainObject(value)) throw new Error(description + " must be a JSON object.");
    return value;
  }

  function requireString(value, description, allowEmpty) {
    if (typeof value !== "string") throw new Error(description + " must be a string.");
    var result = core.trim(value);
    if (!allowEmpty && !result) throw new Error(description + " cannot be empty.");
    return result;
  }

  function optionalString(value, description) {
    if (value === null || value === undefined) return "";
    return requireString(value, description, true);
  }

  function normalizeIcons(value, file, stationId) {
    if (value === null || value === undefined) return [];
    if (!core.isArray(value)) {
      throw new Error("Station '" + stationId + "' icons must be an array (" + file.name + ").");
    }
    var icons = [];
    var i;
    var entry;
    var key;
    var scale;
    var parts;
    for (i = 0; i < value.length; i++) {
      entry = value[i];
      if (typeof entry === "string") {
        parts = entry.split(":");
        key = core.trim(parts[0]);
        scale = parts.length > 1 ? Number(core.trim(parts[1])) : 1;
        if (parts.length > 2 || !key) {
          throw new Error("Invalid icon entry '" + entry + "' for station '" + stationId + "' (" + file.name + ").");
        }
      } else if (core.isPlainObject(entry)) {
        key = core.trim(entry.key || entry.id || "");
        scale = entry.scale === undefined ? 1 : Number(entry.scale);
        if (!key) throw new Error("Icon object is missing key for station '" + stationId + "' (" + file.name + ").");
      } else {
        throw new Error("Icons must be strings or objects for station '" + stationId + "' (" + file.name + ").");
      }
      if (!isFinite(scale) || scale <= 0) {
        throw new Error("Icon scale must be a positive number for station '" + stationId + "' (" + file.name + ").");
      }
      icons.push({ key: key, scale: scale });
    }
    return icons;
  }

  function normalizeConnections(value, file, stationId) {
    if (value === null || value === undefined) return [];
    if (!core.isArray(value)) {
      throw new Error("Station '" + stationId + "' connections must be an array (" + file.name + ").");
    }
    var connections = [];
    var i;
    var connection;
    for (i = 0; i < value.length; i++) {
      connection = requireString(value[i], "Connection ID", false);
      if (core.indexOf(connections, connection) === -1) connections.push(connection);
    }
    return connections;
  }

  function normalizeLabels(definition, stationId, file) {
    var primary = requireString(definition.label, "Station '" + stationId + "' label", false);
    var labels = [];
    var secondary;
    var i;
    if (definition.labels !== undefined) {
      if (!core.isArray(definition.labels) || definition.labels.length === 0) {
        throw new Error("Station '" + stationId + "' labels must be a non-empty array (" + file.name + ").");
      }
      for (i = 0; i < definition.labels.length; i++) {
        labels.push(requireString(definition.labels[i], "Station '" + stationId + "' label line", false));
      }
      if (labels[0] !== primary) {
        throw new Error("Station '" + stationId + "' label must match the first labels entry (" + file.name + ").");
      }
    } else {
      labels.push(primary);
      secondary = optionalString(definition.label2, "Station '" + stationId + "' label2");
      if (secondary) labels.push(secondary);
    }
    // A tilde remains a convenient manual line-break marker in JSON labels.
    var expanded = [];
    for (i = 0; i < labels.length; i++) {
      var pieces = labels[i].split("~");
      for (var p = 0; p < pieces.length; p++) {
        var piece = core.trim(pieces[p]);
        if (piece) expanded.push(piece);
      }
    }
    return expanded;
  }

  function loadStationRegistry(folder) {
    var file = File(folder.fsName + "/stations.json");
    if (!file.exists) return null;
    var parsed;
    try {
      parsed = core.readJSONFile(file);
    } catch (error) {
      throw withSource(error, file);
    }
    requireObject(parsed, "Station registry");
    var system = requireString(parsed.system, "Registry system");
    var region = requireString(parsed.region, "Registry region");
    var rawStations = requireObject(parsed.stations, "Registry stations");
    var rawNetwork = parsed.network === undefined ? {} : requireObject(parsed.network, "Registry network");
    var network = core.createMap();
    var stations = core.createMap();
    var key;
    var definition;
    var networkDefinition;

    for (key in rawNetwork) {
      if (!core.hasOwn(rawNetwork, key)) continue;
      networkDefinition = requireObject(rawNetwork[key], "Network entry '" + key + "'");
      if (!core.trim(key)) throw new Error("Network IDs cannot be empty (" + file.name + ").");
      core.setMapValue(network, key, {
        label: requireString(networkDefinition.label || key, "Network '" + key + "' label"),
        short_label: optionalString(networkDefinition.short_label, "Network '" + key + "' short_label"),
        color: core.normalizeHex(networkDefinition.color || "#888888")
      });
    }

    for (key in rawStations) {
      if (!core.hasOwn(rawStations, key)) continue;
      if (!core.trim(key)) throw new Error("Station IDs cannot be empty (" + file.name + ").");
      definition = requireObject(rawStations[key], "Station '" + key + "'");
      core.setMapValue(stations, key, {
        id: key,
        labels: normalizeLabels(definition, key, file),
        connections: normalizeConnections(definition.connections, file, key),
        icons: normalizeIcons(definition.icons, file, key)
      });
    }

    return {
      system: system,
      region: region,
      network: network,
      stations: stations,
      file: file
    };
  }

  function resolveStations(rawStations, registry, file) {
    var entries;
    var i;
    var entry;
    var id;
    var definition;
    var labels;
    var resolved = [];

    if (core.isArray(rawStations)) entries = rawStations;
    else if (typeof rawStations === "string") entries = rawStations.split("|");
    else throw new Error("stations must be an array or pipe-delimited string (" + file.name + ")");

    for (i = 0; i < entries.length; i++) {
      entry = entries[i];
      if (typeof entry !== "string") {
        throw new Error("Each station entry must be a string (" + file.name + ")");
      }
      id = core.trim(entry);
      if (!id) continue;
      if (registry) {
        definition = core.getMapValue(registry.stations, id);
        if (!definition) {
          throw new Error("Station ID '" + id + "' not found in " + registry.file.fsName + " (referenced by " + file.name + ")");
        }
        labels = definition.labels;
      } else {
        // Legacy JSON line files may use display labels directly. The generated
        // migration always uses a registry, so these labels are stable IDs too.
        definition = { labels: [id], connections: [], icons: [] };
        labels = definition.labels;
      }
      resolved.push({
        id: id,
        labels: labels.slice(0),
        connections: definition.connections.slice(0),
        icons: definition.icons.slice(0)
      });
    }

    if (resolved.length < 2) throw new Error("stations must contain at least 2 entries (" + file.name + ")");
    return resolved;
  }

  function parseLineFile(file, registry, warnings) {
    var parsed = core.readJSONFile(file);
    requireObject(parsed, "Line file");
    var lineName = requireString(parsed.line_name, "line_name", false);
    var lineId = optionalString(parsed.id, "id") || core.slugify(lineName);
    if (lineId === "__proto__") {
      throw new Error("Line ID '__proto__' is not supported (" + file.name + ").");
    }
    var years = optionalString(parsed.years, "years");
    var color = core.normalizeHex(requireString(parsed.color, "color", false));
    var system = registry ? registry.system : requireString(parsed.system, "system", false);
    var region = registry ? registry.region : requireString(parsed.region, "region", false);
    var network = registry ? registry.network : core.createMap();
    var stations = resolveStations(parsed.stations, registry, file);
    var line = {
      id: lineId,
      system: system,
      region: region,
      name: lineName,
      years: years,
      color: color,
      network: network,
      stations: stations,
      sourceFile: file,
      sourceFolder: file.parent
    };

    for (var s = 0; s < stations.length; s++) {
      for (var c = 0; c < stations[s].connections.length; c++) {
        var connectionId = stations[s].connections[c];
        if (connectionId === line.id) continue;
        if (!core.getMapValue(network, connectionId)) {
          throw new Error("Unknown connection '" + connectionId + "' at station '" + stations[s].id + "' in " + file.fsName + ". Define it in the system network registry.");
        }
      }
    }
    return line;
  }

  function listFiles(folder, predicate) {
    var files = folder.getFiles(function (file) {
      return file instanceof File && predicate(file);
    });
    files.sort(function (a, b) {
      var left = a.name.toLowerCase();
      var right = b.name.toLowerCase();
      return left < right ? -1 : (left > right ? 1 : 0);
    });
    return files;
  }

  function listSystemFolders(linesFolder) {
    var folders = linesFolder.getFiles(function (file) { return file instanceof Folder; });
    folders.sort(function (a, b) {
      var left = a.name.toLowerCase();
      var right = b.name.toLowerCase();
      return left < right ? -1 : (left > right ? 1 : 0);
    });
    return folders.length ? folders : [linesFolder];
  }

  function discoverLines(linesFolder) {
    var systemFolders = listSystemFolders(linesFolder);
    var lineIDs = core.createMap();
    var lines = [];
    var warnings = [];
    var s;
    var f;
    var registry;
    var files;
    for (s = 0; s < systemFolders.length; s++) {
      registry = loadStationRegistry(systemFolders[s]);
      files = listFiles(systemFolders[s], function (file) {
        return /\.json$/i.test(file.name) && file.name !== "stations.json" && file.name !== "geometry.json";
      });
      for (f = 0; f < files.length; f++) {
        var line = parseLineFile(files[f], registry, warnings);
        var qualifiedID = systemFolders[s].name + "/" + line.id;
        if (core.getMapValue(lineIDs, qualifiedID)) {
          throw new Error("Duplicate line ID '" + line.id + "' in system folder " + systemFolders[s].name);
        }
        core.setMapValue(lineIDs, qualifiedID, true);
        lines.push(line);
      }
    }
    if (!lines.length) throw new Error("No line JSON files found in " + linesFolder.fsName);
    return { lines: lines, warnings: warnings, systemFolders: systemFolders };
  }

  return {
    loadStationRegistry: loadStationRegistry,
    parseLineFile: parseLineFile,
    discoverLines: discoverLines,
    normalizeIcons: normalizeIcons,
    normalizeConnections: normalizeConnections
  };
})();
