# Project Instructions

## Project goal

Build a template-driven PowerPoint design MCP server for Windows.

The system must use Microsoft PowerPoint COM automation and existing
designer-created PowerPoint templates. It must not generate complete
slides from blank canvases using arbitrary coordinates unless explicitly
required.

## Architecture

Keep the project separated into:

1. MCP server wiring
2. MCP tool implementations
3. PowerPoint COM adapter
4. Template registry
5. Design skill and rules
6. Tests and smoke-test scripts

Do not place PowerPoint COM logic directly inside MCP tool functions.

## Technical constraints

- Python 3.11+
- Windows desktop
- Microsoft PowerPoint installed
- Use pywin32 for COM automation
- Use the official MCP Python SDK
- Use pathlib for file paths
- Use absolute paths before calling PowerPoint
- Add type hints to public functions
- Add clear error messages
- Never overwrite a source template
- Generated files must be written to output/
- Only one active PowerPoint worker may manipulate a presentation at a time

## Design constraints

- Prefer duplicating designer-created template slides.
- Address shapes by explicit stable names.
- Never rely only on shape indexes.
- Preserve source typography, colors, effects, positions and animations.
- Do not reduce text size automatically to fit excessive content.
- Return a capacity error when content is too long.
- Export a PNG preview after generating a slide.

## Workflow

For every coding task:

1. Inspect the existing repository.
2. State which files need to change.
3. Implement the smallest complete change.
4. Add or update tests.
5. Run relevant tests.
6. Report changed files and test results.

Do not implement unrelated future features.