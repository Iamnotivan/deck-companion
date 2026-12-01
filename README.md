# Deck Companion

PowerPoint add-in by Ivan Studios: a live web panel and an AI assistant inside the presentation.

- `taskpane.html`, `taskpane.css`, `taskpane.js`: the side panel (Web, Ask AI, Settings tabs)
- `dialog.html`: forwards Office dialogs to external sites that refuse to load inside the panel
- `make-manifest.js`: writes `manifest.xml` for the hosting address (`node make-manifest.js https://host/path`)
- `manifest.xml`: install file for PowerPoint, pointing at https://iamnotivan.github.io/deck-companion
