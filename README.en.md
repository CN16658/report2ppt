# report2PPT

[中文](README.md) · English

report2PPT is a Codex skill for turning a paper or project report into a PowerPoint presentation. It is a demo under active development. Work starts with an outline that pairs each slide’s main point with a figure or other evidence from the report. You can request the outline on its own, build the full deck, or revise a single slide in an existing presentation.

## Using the skill

Invoke `$report2ppt` in Codex and attach your report or provide its local path. If you have an approved outline, speaker script, or slide template, include it. The report supplies the facts and figures. The outline or script sets the speaking order, and the template sets the visual style.

Say whether you want an outline for review or an editable PPTX. Mention the audience, slide count, required sections, or template if they matter. For a new deck, the skill calls for an independent outline review. If the environment cannot delegate that review, it records that the author checked the outline instead.

## Output and revisions

The finished deck and slide outline go into a working folder under the project root. Its `逐页创建/` subfolder holds the individual slides, assets, and build files. To revise one slide, edit its files and rebuild the deck.

Method slides use figures from the report where available. A flowchart or a labeled conceptual illustration can fill a gap. Quantitative results come from source figures or verifiable data. Units, baselines, and conditions stay with the figure. Detailed source references go in the speaker notes.

Equations use PowerPoint’s editable Office Math format (OMML) by default. If an equation cannot be converted, the skill keeps its source, inserts a rendered image, and identifies the affected slide at handoff.

## Runtime

The Python environment that builds the deck needs `python-pptx`, `lxml`, and `Pillow`. Matplotlib handles plots and equation images. For editable equations, the converter tries Pandoc first, then latex2mathml with the stylesheet from a local Office installation. A bundled converter handles common fractions, scripts, and matrices. MathType is optional.

Editing a native equation and saving the result have been tested in PowerPoint on Windows. For the workflow and defaults, see the [skill instructions](SKILL.md), [figure and equation guide](references/figures-and-layout.md), and [layout guide](references/ppt-visual-copy-style.md).

## License

This project is licensed under the [MIT License](LICENSE).
