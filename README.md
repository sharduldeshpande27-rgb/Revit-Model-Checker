# Revit Model Checker for pyRevit

A pyRevit button that checks one or more Revit models and lists what it finds, so you can review many models without opening each one yourself. It adds a **Model QA** panel with a **Model Checker** button to the pyRevit tab.

## What it checks

**Always**

- Blank or almost empty models
- Model elements, sheets and 3D views
- Purgeable elements and model groups
- Unused view templates and filters
- Revit and CAD links: loaded or unloaded, attachment or overlay, path type
- Warnings and errors

**Optional** (tick boxes)

- Project Information
- Levels and grids: not pinned, or not on the `Shared Levels and Grids` workset
- Project Base Point and Survey Point
- Unplaced and not enclosed rooms
- Model elements per phase
- Design options
- Generic model families
- Worksets and element counts
- Comparison with a URS file: levels, grids and coordinates that differ or are missing

Results show as a summary table and one collapsible box per model. **Export results** below the table saves everything on the page as Excel, CSV, HTML, text or JSON. The Excel file has four sheets: Summary, To fix, Compare models (with two or more models) and Full results. The Excel export in the startup dialog covers the "Always" checks only.

## How it opens your models

You don't have to open the models yourself, but the tool does open each one in the background. Revit has to load a model to count what is inside it, so large models take time.

- Models are opened detached, with worksets preserved and without auditing.
- They are closed without saving. Nothing in the central model or in your files is changed.
- A model that is already open in your session is checked as it is and left open.

## Requirements

- Revit 2024 or newer

## Install

With the pyRevit Extensions Manager: search for **ModelChecker**, then install and reload pyRevit.

Or from the command line:

```
pyrevit extend ui "ModelChecker" https://github.com/sharduldeshpande27-rgb/Revit-Model-Checker.git
```

## Use

1. In the pyRevit tab, click **Model Checker**.
2. Click **Browse** and pick one or more models. You can browse several times, from different folders, and the selection adds up. Use the small x to remove a model.
3. Under **Check**, untick anything you don't need.
4. Optionally switch on **Compare levels, grids and coordinates with URS file** and pick the URS model. Then choose how to line the models up: Shared Coordinates, Project Base Point, or Internal Origin (for models that were never shared).
5. **Export results to Excel** is on by default. Choose where to save the file, or switch it off.
6. Click **Run check**.

## License

MIT, see [LICENSE](LICENSE).
