# Rail Capacity Decision Tool: Maximum Flow in Excel VBA

MSc Business Analytics coursework (Optimisation and Spreadsheet Modelling, University of Bath, January 2026).
Author: **Ela Zribi** · [Portfolio](https://elazribi.netlify.app)

> Student project built for a coursework case study set on the Great Western Railway network. It is not affiliated with or endorsed by Great Western Railway.

## The question

When demand spikes (a football match, a festival, a bank holiday), how many trains can a rail operator actually run between two stations in a day, given the capacity of every track segment along the way? And which segments are the limit?

This is a **maximum flow problem**. I built a decision-support tool in Excel that solves it with the **Ford–Fulkerson algorithm**, behind a simple interface a route manager can use without touching the code.

![The tool: Bristol Parkway to London Paddington](screenshots/bristol_parkway_to_paddington.png)

## How it works

- **Network:** 34 stations and 89 directed rail segments, each with a daily train capacity (the network data came with the coursework brief).
- **Algorithm:** Ford–Fulkerson. Breadth-first search finds a path from origin to destination with spare capacity, the path is filled to its tightest segment, residual capacities are updated, and the search repeats until no path is left. The total pushed is the maximum flow.
- **Interface:** a VBA UserForm with origin and destination drop-downs, **Run Algorithm**, **Reset**, **Add Data** (add a new segment to test a scenario) and **Close**. Results show the maximum number of trains and every segment that carries flow, with its flow and capacity.

## Results from five test routes

| Origin | Destination | Maximum flow (trains/day) |
| --- | --- | --- |
| Bristol Parkway | London Paddington | 56 |
| Exeter St Davids | Oxford | 27 |
| Plymouth | Bath Spa | 27 |
| Swansea | Reading | 20 |
| Cardiff Central | Brighton | 20 |

Routes into London from Bristol have the most headroom. Routes starting in Wales and cross-regional routes to the south coast are the most constrained, which is where extra services during events would run into bottlenecks first.

## Repository contents

```
gwr-rail-capacity-tool/
├── gwr_max_flow_tool.xlsm    # the working tool (enable macros, then run ShowGWRTool)
├── vba/
│   ├── Module1.bas           # Ford–Fulkerson algorithm and output
│   ├── frmGWRTool.frm        # the user interface
│   └── Module2.bas           # launcher (ShowGWRTool)
└── screenshots/
```

The `vba/` folder holds the same code as the workbook, exported as text so it can be read on GitHub.

## Using the tool

1. Download `gwr_max_flow_tool.xlsm` and open it in Excel for Windows.
2. Click **Enable Content** to allow macros.
3. Press **Alt + F8**, choose **ShowGWRTool** and click **Run**.
4. Pick an origin and a destination, then click **Run Algorithm**.

## Tools

Excel · VBA (UserForms) · network optimisation
