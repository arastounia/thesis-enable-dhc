# District Heating Modernization Assessment Tool

A modular Python tool for municipalities, utilities, and energy planners comparing district heating investments at the early planning stage.

**Mehrdad Arastounia** · MSc in Sustainable Energy Systems · University of Applied Sciences Upper Austria

## Project overview

I developed this tool for my master's thesis within **ENABLE DHC**, an EU-funded project that supports the transition to climate-neutral district heating and cooling. My thesis contributed to **Task T3.1 – Strategic Investment Planning**.

The tool helps planners explore questions such as whether connecting neighboring networks could reduce emissions and how much additional investment the connection would require.

## Modernization options

- Integrate renewable heat sources.
- Add decentralized heat supply units.
- Reduce network supply temperatures.
- Extend, interconnect, or upgrade existing networks.

## Assessment workflow

| Stage | What the planner can do |
| --- | --- |
| Define scenarios | Set a baseline and specify the supply mix, heat demand, cost assumptions, and infrastructure changes for each alternative. |
| Assess performance | Estimate energy flows, capital expenditure (CAPEX), and operating expenditure (OPEX). |
| Compare trade-offs | Review primary energy savings, renewable energy generation, greenhouse gas emissions, and investment side by side. |
| Rank alternatives | Optionally use the Analytic Hierarchy Process (AHP) to weight criteria and TOPSIS to rank scenarios against those priorities. |
| Share findings | Review scenario charts, export spreadsheet summaries for investment discussions, and use JSON outputs for further analysis. |

## My contribution

I designed and implemented the Python modules for scenario assessment, indicator calculation, multi-criteria ranking, and reporting. I also wrote a step-by-step guide for running the tool and reviewing its outputs.

This repository contains the project overview. The source code and case-study data are private.
