# Transport measurements to Origin graphs and PowerPoint slides

[中文](README.md) · English

`txt2deck` turns LabVIEW text exports into Origin worksheets, plots, and PowerPoint slides for lab meetings. A single YAML file specifies which channel to plot, how to convert units, and where each graph belongs in the deck. On Windows, the tool embeds graphs as OLE objects so you can double-click a graph in PowerPoint to edit it in Origin.

![Selected rows from a synthetic current sweep alongside resistance curves for both temperatures](examples/preview.png)

The preview uses two **synthetic current sweeps**, one at 60 K and one at 80 K. Each has 101 points from −50 to +50 µA. The table shows selected rows from the 60 K sweep. The plot shows resistance calculated from the second voltage channel, with the zero-current point left undefined. The preview overlays the curves for comparison. The example slide places the two Origin graphs side by side.

## Run the examples

From the repository root, use Python 3.11–3.13:

```shell
python -m pip install -e .
python -m txt2deck check examples/transport.yaml
python -m examples.check_hall_pair
```

`check` reads the two eight-column TSV files, builds the current, voltage, and resistance columns, and prints a plan with **two worksheets, two graphs, and two slides**. The zero-current warning refers to the midpoint of each sweep. To try a different column mapping, legend, or slide layout, edit the configuration and rerun the check. [Example configuration](examples/transport.yaml)

The Hall example shows why matching angles alone cannot establish that two traces belong together. The 0° and 180° traces have the same temperature, field, current, and sample indices. The analysis accepts the pair when their repeat numbers match. Changing only the repeat number makes the check reject the pair and print the reason. [Runnable example](examples/check_hall_pair.py) · [Pairing logic](txt2deck/analysis.py)

## Export an Origin project and a PowerPoint deck

On a Windows desktop with Origin and Microsoft PowerPoint installed, close any open Origin session and run these commands from the repository root:

```powershell
python -m pip install -e ".[desktop]"
python -m txt2deck run examples/transport.yaml
python -m txt2deck verify examples/transport.yaml
```

The example uses Origin’s `line` graph template and writes its output to `out/`. Each worksheet retains the source columns and the Origin formulas. Python independently calculates the derived values for comparison. The deck selects graphs by name, and the verification step checks slide order and embedded objects.

## Validation

This repository contains the command-line core of the lab tool and synthetic examples. An earlier validation run of the lab version produced a 62-slide presentation with 236 embedded graphs. For the example in this repository, data ingestion, the numerical results, the slide plan, and the Hall pairing rules have been checked. Origin COM initialization failed in the environment used to prepare this example, so its native Origin and PowerPoint exports still need verification in a Windows desktop session.
