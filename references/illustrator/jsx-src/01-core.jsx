LinearMaps.core = (function () {
  var defaults = {
    ARTBOARD_WIDTH: 1500,
    ARTBOARD_HEIGHT: 300,
    BASELINE_Y: 48,
    H_PADDING: 90,

    AUTO_PAD_TERMINALS: true,
    PAD_RIGHT_MARGIN: 8,
    PAD_LEFT_MARGIN: 8,
    PAD_MAX_EXTRA: 260,
    PAD_CHECK_LEFT: false,

    LINE_STROKE: 16,
    LINE_OUTLINE_ENABLED: false,
    LINE_OUTLINE_WIDTH: 3,
    LINE_OUTLINE_COLOR: "#000000",

    STATION_RADIUS: 10,
    STATION_STROKE_WIDTH: null,
    STATION_OUTLINE: "#000000",

    LABEL_MODE: "angled",
    LABEL_TILT: -20,
    LABEL_CLEARANCE: 10,
    LABEL_X_NUDGE: -6,

    FONT_LABEL_NAME: "ArialMT",
    FONT_TITLE_NAME: "ArialMT",
    FONT_SUBTITLE_NAME: "ArialMT",
    FONT_FOOTER_NAME: "ArialMT",
    FONT_SIZE: 18,

    FOOTER_TEXT: "Rail Fans Canada \u2014 2026",
    FOOTER_FONT_SIZE: 11,
    FOOTER_COLOR: "#9B9B9B",
    FOOTER_BOTTOM_MARGIN: 15,

    DRAW_TITLE: true,
    TITLE_TEMPLATE: "{name}{years_paren}",
    TITLE_FONT_SIZE: 44,
    TITLE_COLOR: "#000000",
    TITLE_LEFT: 14,
    TITLE_TOP_FROM_TOP: 18,

    DRAW_SUBTITLE: false,
    SUBTITLE_TEMPLATE: "{system} \u2022 {region} \u2022 {years}",
    SUBTITLE_FONT_SIZE: 18,
    SUBTITLE_COLOR: "#5A5A5A",
    SUBTITLE_LEFT: 14,
    SUBTITLE_TOP_FROM_TOP: 70,

    AUTO_HEIGHT: true,
    MIN_HEIGHT: 220,
    RESERVE_TITLE_BAND: true,
    TITLE_BAND_PADDING: 10,
    TITLE_BAND_LINE_GAP: 10,

    MARKER_SCALE: 1.0,
    MARKER_FOOTER_GAP: 20,

    DRAW_CONNECTIONS: true,
    CONNECTION_SIZE: 18,
    CONNECTION_PILL_MIN_WIDTH: 26,
    CONNECTION_PILL_RADIUS: 4,
    CONNECTION_FONT_SIZE: 9,
    CONNECTION_Y_GAP: 6,
    CONNECTION_Y_SPACING: 3,

    DRAW_ICONS: true,
    ICON_SIZE: 18,
    ICON_X_GAP: 4,
    ICON_Y_GAP: 6,
    ICON_Y_SPACING: 4,
    ICON_MAX_PER_ROW: 3,
    ICON_MIN_SCALE: 0.5,
    ICON_MAX_SCALE: 3.0,

    EXPORT_SVG: true,
    EXPORT_DESTINATION_FOLDER: "",
    EXPORT_GROUP_BY_SYSTEM: false,
    EXPORT_FILENAME_TEMPLATE: "{name}",

    OUTLINE_TEXT_FOR_SVG: true,
    CLOSE_AFTER_EXPORT: false
  };

  function trim(value) {
    if (value === null || value === undefined) return "";
    return String(value).replace(/^\s+|\s+$/g, "");
  }

  function isArray(value) {
    return value instanceof Array || Object.prototype.toString.call(value) === "[object Array]";
  }

  function isPlainObject(value) {
    return !!value && typeof value === "object" && !isArray(value);
  }

  function hasOwn(object, key) {
    return Object.prototype.hasOwnProperty.call(object, key);
  }

  // JSON objects can contain keys such as "constructor" or "__proto__".
  // Never use inherited properties as evidence that a map entry exists.
  function createMap() {
    return {};
  }

  function setMapValue(map, key, value) {
    if (key === "__proto__") {
      // ExtendScript does not consistently support defineProperty. Reject this
      // key rather than allowing prototype mutation or silent data loss.
      throw new Error("JSON key '__proto__' is not supported.");
    }
    map[key] = value;
  }

  function getMapValue(map, key) {
    return hasOwn(map, key) ? map[key] : undefined;
  }

  function indexOf(array, value) {
    for (var i = 0; i < array.length; i++) {
      if (array[i] === value) return i;
    }
    return -1;
  }

  function clone(value) {
    var result;
    var key;
    var i;
    if (isArray(value)) {
      result = [];
      for (i = 0; i < value.length; i++) result.push(clone(value[i]));
      return result;
    }
    if (isPlainObject(value)) {
      result = {};
      for (key in value) {
        if (hasOwn(value, key)) result[key] = clone(value[key]);
      }
      return result;
    }
    return value;
  }

  function mergeDeep(base, overrides) {
    var key;
    var value;
    for (key in overrides) {
      if (!hasOwn(overrides, key)) continue;
      value = overrides[key];
      if (isPlainObject(value) && isPlainObject(base[key])) {
        mergeDeep(base[key], value);
      } else {
        base[key] = clone(value);
      }
    }
    return base;
  }

  // ExtendScript versions shipped with different Illustrator releases do not
  // all provide JSON.parse. This small strict parser avoids eval and also
  // rejects comments, trailing commas, and other non-JSON syntax.
  function parseJSON(text) {
    var source = String(text);
    var index = 0;

    function fail(message) {
      throw new Error(message + " at character " + index);
    }

    function skipWhitespace() {
      while (index < source.length) {
        var ch = source.charAt(index);
        if (ch !== " " && ch !== "\t" && ch !== "\r" && ch !== "\n") break;
        index++;
      }
    }

    function parseString() {
      var result = "";
      var ch;
      var escape;
      var hex;
      index++; // opening quote
      while (index < source.length) {
        ch = source.charAt(index++);
        if (ch === '"') return result;
        if (ch === "\\") {
          if (index >= source.length) fail("Unterminated escape sequence");
          escape = source.charAt(index++);
          if (escape === '"' || escape === "\\" || escape === "/") result += escape;
          else if (escape === "b") result += "\b";
          else if (escape === "f") result += "\f";
          else if (escape === "n") result += "\n";
          else if (escape === "r") result += "\r";
          else if (escape === "t") result += "\t";
          else if (escape === "u") {
            hex = source.substr(index, 4);
            if (!/^[0-9a-fA-F]{4}$/.test(hex)) fail("Invalid Unicode escape");
            result += String.fromCharCode(parseInt(hex, 16));
            index += 4;
          } else fail("Invalid escape sequence");
        } else {
          if (ch.charCodeAt(0) < 0x20) fail("Unescaped control character in string");
          result += ch;
        }
      }
      fail("Unterminated string");
    }

    function parseNumber() {
      var start = index;
      var ch = source.charAt(index);
      if (ch === "-") index++;
      ch = source.charAt(index);
      if (ch === "0") {
        index++;
        if (/^[0-9]$/.test(source.charAt(index))) fail("Leading zero in number");
      } else {
        if (!/^[1-9]$/.test(ch)) fail("Invalid number");
        while (/^[0-9]$/.test(source.charAt(index))) index++;
      }
      if (source.charAt(index) === ".") {
        index++;
        if (!/^[0-9]$/.test(source.charAt(index))) fail("Invalid fraction");
        while (/^[0-9]$/.test(source.charAt(index))) index++;
      }
      ch = source.charAt(index);
      if (ch === "e" || ch === "E") {
        index++;
        ch = source.charAt(index);
        if (ch === "+" || ch === "-") index++;
        if (!/^[0-9]$/.test(source.charAt(index))) fail("Invalid exponent");
        while (/^[0-9]$/.test(source.charAt(index))) index++;
      }
      var value = Number(source.substring(start, index));
      if (!isFinite(value)) fail("Number is not finite");
      return value;
    }

    function parseArray() {
      var result = [];
      var ch;
      index++; // opening bracket
      skipWhitespace();
      if (source.charAt(index) === "]") {
        index++;
        return result;
      }
      while (index < source.length) {
        result.push(parseValue());
        skipWhitespace();
        ch = source.charAt(index);
        if (ch === "]") {
          index++;
          return result;
        }
        if (ch !== ",") fail("Expected comma or closing bracket");
        index++;
        skipWhitespace();
      }
      fail("Unterminated array");
    }

    function parseObject() {
      var result = {};
      var ch;
      var key;
      index++; // opening brace
      skipWhitespace();
      if (source.charAt(index) === "}") {
        index++;
        return result;
      }
      while (index < source.length) {
        skipWhitespace();
        if (source.charAt(index) !== '"') fail("Expected object key");
        key = parseString();
        skipWhitespace();
        if (source.charAt(index) !== ":") fail("Expected colon");
        index++;
        if (hasOwn(result, key)) fail("Duplicate object key: " + key);
        setMapValue(result, key, parseValue());
        skipWhitespace();
        ch = source.charAt(index);
        if (ch === "}") {
          index++;
          return result;
        }
        if (ch !== ",") fail("Expected comma or closing brace");
        index++;
      }
      fail("Unterminated object");
    }

    function parseLiteral(literal, value) {
      if (source.substr(index, literal.length) !== literal) fail("Invalid literal");
      index += literal.length;
      return value;
    }

    function parseValue() {
      var ch;
      skipWhitespace();
      ch = source.charAt(index);
      if (ch === '"') return parseString();
      if (ch === "{") return parseObject();
      if (ch === "[") return parseArray();
      if (ch === "t") return parseLiteral("true", true);
      if (ch === "f") return parseLiteral("false", false);
      if (ch === "n") return parseLiteral("null", null);
      if (ch === "-" || /^[0-9]$/.test(ch)) return parseNumber();
      fail("Unexpected token");
    }

    var ch;
    var result = parseValue();
    skipWhitespace();
    if (index !== source.length) fail("Unexpected trailing content");
    return result;
  }

  function readTextFile(file) {
    file.encoding = "UTF-8";
    if (!file.open("r")) throw new Error("Unable to open file: " + file.fsName);
    try {
      return file.read();
    } finally {
      file.close();
    }
  }

  function stripBOM(text) {
    var value = String(text || "");
    if (value.charCodeAt(0) === 0xFEFF) value = value.substring(1);
    return value;
  }

  function readJSONFile(file) {
    var raw = stripBOM(readTextFile(file));
    try {
      return parseJSON(raw);
    } catch (error) {
      throw new Error("Invalid JSON in " + file.fsName + ": " + error.message);
    }
  }

  function normalizeHex(hex) {
    var value = trim(hex);
    if (!value) throw new Error("Missing HEX color.");
    if (value.charAt(0) !== "#") value = "#" + value;
    if (!/^#[0-9a-fA-F]{6}$/.test(value)) throw new Error("Invalid HEX color: " + hex);
    return value.toUpperCase();
  }

  function hexToRgb255(hex) {
    var value = normalizeHex(hex).substring(1);
    return {
      r: parseInt(value.substring(0, 2), 16),
      g: parseInt(value.substring(2, 4), 16),
      b: parseInt(value.substring(4, 6), 16)
    };
  }

  function makeRGB(hex) {
    var values = hexToRgb255(hex);
    var color = new RGBColor();
    color.red = values.r;
    color.green = values.g;
    color.blue = values.b;
    return color;
  }

  function safeFileName(value) {
    return trim(String(value || "")
      .replace(/[\\\/\:\*\?\"\<\>\|]/g, "_")
      .replace(/[\u0000-\u001F]/g, "")
      .replace(/\s+/g, " ")
      .replace(/[. ]+$/g, ""));
  }

  function applyTemplate(template, line) {
    var years = trim(line.years || "");
    var yearsParen = years ? " (" + years + ")" : "";
    var result = template || "";
    result = result.split("{system}").join(line.system || "");
    result = result.split("{region}").join(line.region || "");
    result = result.split("{id}").join(line.id || "");
    result = result.split("{name}").join(line.name || "");
    result = result.split("{years}").join(years);
    result = result.split("{years_paren}").join(yearsParen);
    return result;
  }

  function slugify(value) {
    var text = String(value || "");
    var replacements = {
      "æ": "ae", "Æ": "AE", "œ": "oe", "Œ": "OE",
      "ø": "o", "Ø": "O", "å": "a", "Å": "A",
      "ð": "d", "Ð": "D", "þ": "th", "Þ": "TH",
      "ß": "ss", "ł": "l", "Ł": "L"
    };
    var key;
    for (key in replacements) {
      if (hasOwn(replacements, key)) text = text.split(key).join(replacements[key]);
    }
    if (typeof String.prototype.normalize === "function") text = text.normalize("NFKD");
    text = text.replace(/[\u0300-\u036f]/g, "");
    text = text.replace(/[’'`]/g, "");
    text = text.toLowerCase().replace(/&/g, " ");
    text = text.replace(/[^a-z0-9]+/g, "-");
    text = text.replace(/^-+|-+$/g, "");
    return text || "item";
  }

  function validateConfig(config) {
    var positiveNumbers = [
      "ARTBOARD_WIDTH", "ARTBOARD_HEIGHT", "BASELINE_Y", "H_PADDING",
      "LINE_STROKE", "STATION_RADIUS", "FONT_SIZE", "FOOTER_FONT_SIZE",
      "TITLE_FONT_SIZE", "SUBTITLE_FONT_SIZE", "MIN_HEIGHT", "MARKER_SCALE",
      "CONNECTION_SIZE", "CONNECTION_PILL_MIN_WIDTH", "CONNECTION_FONT_SIZE",
      "ICON_SIZE", "ICON_MIN_SCALE", "ICON_MAX_SCALE"
    ];
    var nonNegativeNumbers = [
      "PAD_RIGHT_MARGIN", "PAD_LEFT_MARGIN", "PAD_MAX_EXTRA",
      "LINE_OUTLINE_WIDTH", "LABEL_CLEARANCE", "FOOTER_BOTTOM_MARGIN",
      "TITLE_LEFT", "TITLE_TOP_FROM_TOP", "SUBTITLE_LEFT", "SUBTITLE_TOP_FROM_TOP",
      "TITLE_BAND_PADDING", "TITLE_BAND_LINE_GAP", "MARKER_FOOTER_GAP",
      "CONNECTION_PILL_RADIUS", "CONNECTION_Y_GAP", "CONNECTION_Y_SPACING",
      "ICON_X_GAP", "ICON_Y_GAP", "ICON_Y_SPACING"
    ];
    var colorKeys = [
      "LINE_OUTLINE_COLOR", "STATION_OUTLINE", "FOOTER_COLOR",
      "TITLE_COLOR", "SUBTITLE_COLOR"
    ];
    var i;
    var key;
    for (i = 0; i < positiveNumbers.length; i++) {
      key = positiveNumbers[i];
      if (typeof config[key] !== "number" || !isFinite(config[key]) || config[key] <= 0) {
        throw new Error(key + " must be a positive number.");
      }
    }
    for (i = 0; i < nonNegativeNumbers.length; i++) {
      key = nonNegativeNumbers[i];
      if (typeof config[key] !== "number" || !isFinite(config[key]) || config[key] < 0) {
        throw new Error(key + " must be a non-negative number.");
      }
    }
    if (config.LABEL_MODE !== "angled" && config.LABEL_MODE !== "vertical") {
      throw new Error("LABEL_MODE must be 'angled' or 'vertical'.");
    }
    if (config.ICON_MAX_PER_ROW !== Math.floor(config.ICON_MAX_PER_ROW) || config.ICON_MAX_PER_ROW < 1) {
      throw new Error("ICON_MAX_PER_ROW must be a positive integer.");
    }
    if (config.ICON_MIN_SCALE > config.ICON_MAX_SCALE) {
      throw new Error("ICON_MIN_SCALE cannot exceed ICON_MAX_SCALE.");
    }
    for (i = 0; i < colorKeys.length; i++) {
      key = colorKeys[i];
      config[key] = normalizeHex(config[key]);
    }
    return config;
  }

  function buildConfig(rootFolder) {
    var configFile = File(rootFolder.fsName + "/linear-config.json");
    if (!configFile.exists) configFile = File.openDialog("Select linear-config.json", "JSON:*.json");
    if (!configFile) throw new Error("No linear-config.json selected.");

    var overrides = readJSONFile(configFile);
    if (!isPlainObject(overrides)) throw new Error("Configuration must be a JSON object.");
    if (isPlainObject(overrides.CFG)) overrides = overrides.CFG;

    var config = clone(defaults);
    mergeDeep(config, overrides);
    var unknown = [];
    var key;
    for (key in overrides) {
      if (hasOwn(overrides, key) && !hasOwn(defaults, key)) unknown.push(key);
    }
    config.__CONFIG_FILE__ = configFile;
    config.__WARNINGS__ = unknown.length ? ["Unknown configuration key(s): " + unknown.join(", ")] : [];

    if (!trim(config.FONT_LABEL_NAME)) config.FONT_LABEL_NAME = "ArialMT";
    if (!trim(config.FONT_TITLE_NAME)) config.FONT_TITLE_NAME = "ArialMT";
    if (!trim(config.FONT_SUBTITLE_NAME)) config.FONT_SUBTITLE_NAME = "ArialMT";
    if (!trim(config.FONT_FOOTER_NAME)) config.FONT_FOOTER_NAME = "ArialMT";
    return validateConfig(config);
  }

  return {
    defaults: defaults,
    trim: trim,
    createMap: createMap,
    setMapValue: setMapValue,
    getMapValue: getMapValue,
    indexOf: indexOf,
    isArray: isArray,
    isPlainObject: isPlainObject,
    hasOwn: hasOwn,
    clone: clone,
    mergeDeep: mergeDeep,
    parseJSON: parseJSON,
    readTextFile: readTextFile,
    stripBOM: stripBOM,
    readJSONFile: readJSONFile,
    normalizeHex: normalizeHex,
    hexToRgb255: hexToRgb255,
    makeRGB: makeRGB,
    safeFileName: safeFileName,
    applyTemplate: applyTemplate,
    slugify: slugify,
    validateConfig: validateConfig,
    buildConfig: buildConfig
  };
})();
