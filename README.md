# Academic Presentation Studio

Academic Presentation Studio (APS) 0.4.2 Open Beta provides seven Codex skills
for academic storytelling, direction, slide design, PowerPoint production,
personalization, scientific assets and narrated presentations. APS can build
editable PPTX files and link charts and figures to supplied evidence. It can
also render and review slides and align user-authorized narration.

## Requirements

On macOS, use Python 3.11 or later, native Codex, Node.js and npm. Install the
Liberation Sans font for the default profile. LibreOffice and Poppler support
PDF and raster review. FFmpeg and FFprobe support local media and captions.
R is optional for its reviewed plotting adapter. Windows native and Linux
acceptance are pending.

Install Python libraries in an isolated virtual environment and populate the
pinned Node lock. From the extracted release root:

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r plugins/academic-presentation-studio/tools/requirements.txt
npm ci --prefix plugins/academic-presentation-studio/tools --ignore-scripts
codex plugin marketplace add .
codex plugin add academic-presentation-studio@aps-local
```

Open a new Codex session to discover the seven skills. Choose the exact
marketplace name declared in `.agents/plugins/marketplace.json`. Use
`.venv/bin/python examples/demo.py --workspace ./output/demo --render` for a
synthetic, local demonstration with PowerPoint and PDF output.

## Update and rollback

Verify each release checksum before extracting it. Close sessions using APS,
keep the previous release and output directories, then remove the current
plugin and add the approved release's marketplace. To roll back, repeat the
process using the previous release directory. Uninstall the plugin through
Codex. Project decks, inputs and exports remain with the user.

## Verification and limits

Run `python -m pytest -q` with the same environment and tools used for building.
Presentation review requires the exact deck and rendered evidence. Use a
private workspace for unpublished results and licensed assets. Optional speech
engines and model weights must be obtained separately under their own licenses.
APS includes no model weights, fonts, research files or private profiles.
First-party source uses [MIT](LICENSE). See [third-party notices](THIRD_PARTY_NOTICES.md).
