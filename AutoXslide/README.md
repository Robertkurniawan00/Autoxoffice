# AutoXslide v1.0.0

**Desktop Presentation, Visual Analytics & Automation Studio**

AutoXslide is a portable Windows presentation suite combining a PowerPoint-style Fluent Ribbon and WYSIWYG vector slide canvas with a native OOXML (`.pptx`) engine, chart & KPI builder, automated deck quality auditing, multi-provider AI assistant, and built-in MCP server.

---

## Key Capabilities

- **Native `.pptx` Engine**: Pure-Python ISO/IEC 29500 PresentationML reader & writer supporting shapes, typography, tables, charts (bar, horizontal bar, stacked, line, area, pie, doughnut with data labels & linear OLS trendline), SHA-256 media deduplication, 16:9 / 4:3 dimensions, and speaker notes.
- **WYSIWYG Vector Stage & Presenter View**: Drag/resize with sibling edge-to-edge smart snap guides, direct canvas rotation handle (Shift for 15° snap), inline text editing, image color palette extractor, freehand ink pen, grid sorter view, fullscreen slideshow with transitions + laser pointer + live ink (`F5` / `Shift+F5`), Rehearsal Timings report, and dual-pane Presenter View Console.
- **5 UI ThemePacks & 5 Icon Packs**: PowerPoint Coral, Obsidian Studio, Slate Minimal, Midnight Nord, and Warm Paper, with multilingual UI (`id`, `en`, `zh`, `fr`).
- **Multi-Format Export**: `.pptx`, `.axslide` JSON, multi-page Vector `.pdf`, zero-CDN interactive `.html` player, high-res `.png` slide deck, and `.md` Markdown outline.
- **Built-in Slide AI & MCP Server**: Grounded offline Slide AI + configurable cloud/local providers (`Ollama`, `Gemini`, `OpenAI`, `DeepSeek`, `GitHub Copilot`, `Groq`, `OpenRouter`) with custom Persona support, plus JSON-RPC 2.0 MCP Server (`--mcp` / `--mcp --http`).

---

## Quick Start

- One-Click Launcher: double-click `Open_AutoXslide.bat` (runs `AutoXslide_Portable.exe` or falls back to `python main.py`)
- Open/create presentations directly from `File -> New` or `AI Slide Maker (Unlimited)`
- MCP CLI mode: `AutoXslide_Portable.exe --mcp --deck path\to\deck.pptx`
- MCP HTTP mode: `AutoXslide_Portable.exe --mcp --http 8766 --deck path\to\deck.pptx`

---

## Open-Source & Third-Party Licenses

See [THIRD_PARTY_NOTICES.txt](THIRD_PARTY_NOTICES.txt) in the application folder for full copyright notices and LGPLv3 dynamic linking details (`PySide6`, `shiboken6`, `Pillow`, `Python`).
