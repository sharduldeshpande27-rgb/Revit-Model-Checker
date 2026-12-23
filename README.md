# Revit Model Checker for pyRevit

A pyRevit button that checks one or more Revit models and lists what it finds, so you can review many models without opening each one yourself. It adds a **Model QA** panel with a **Model Checker** button to the pyRevit tab.

## What it checks

For every selected `.rvt` file:

- Blank or almost empty model
- Model elements, sheets, 3D views
- Purgeable elements, model groups
- Unused view templates and unused filters
- Revit links and CAD links, each shown as loaded or unloaded, attachment or overlay (Revit links), and absolute or relative path
- Warnings and errors

Results open in the pyRevit output window, with a summary table and one box per model. They can also be exported to Excel.

## How it opens your models

You don't have to open the models yourself, but the tool does open each one in the background. Revit has to load a model to count what is inside it, so large models take time.

- Models are opened detached, with worksets preserved and without auditing.
- They are closed without saving. Nothing in the central model or in your files is changed.
- A model that is already open in your session is checked as it is and left open.

## Requirements

- Revit 2024 or newer (purgeable elements use `Document.GetUnusedElements`)

## Install

With the pyRevit Extensions Manager: search for **Model Checker**, then install and reload pyRevit.

Or from the command line:

```
pyrevit extend ui "Model Checker" https://github.com/sharduldeshpande27-rgb/Revit-Model-Checker.git
```

## Use

1. In the pyRevit tab, click **Model Checker**.
2. Click **Browse** and pick one or more models. You can browse several times, from different folders, and the selection adds up. Use the small x to remove a model.
3. Optionally switch on **Export results to Excel**.
4. Click **Run check**.

## License

MIT, see [LICENSE](LICENSE).
