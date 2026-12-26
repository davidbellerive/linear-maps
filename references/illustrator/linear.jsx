#target illustrator

// Linear Maps for Adobe Illustrator / ExtendScript.
// Keep this file ES3-compatible: no modules, arrow functions, or modern APIs.
// The source modules are loaded in dependency order so each concern remains
// independently testable outside Illustrator.

var LinearMaps = LinearMaps || {};

#include "src/01-core.jsx"
#include "src/02-data.jsx"
#include "src/03-layout.jsx"
#include "src/04-illustrator.jsx"
#include "src/05-app.jsx"

LinearMaps.app.run();
