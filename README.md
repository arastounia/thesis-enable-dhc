# Comparing district heating modernization options

Mehrdad Arastounia · MSc in Sustainable Energy Systems 

For my master's project, I developed a Python tool to help district heating planners compare investments in renewable heat and network interconnection. Connecting neighboring networks can change both the mix of heat sources and the investment needed. I wanted planners to be able to examine those trade-offs in a single assessment.

## How I compared the options

I organized the workflow around a baseline and alternative modernization scenarios. For each alternative, I compared primary energy savings, renewable energy, greenhouse gas emissions and investment. I used the Analytic Hierarchy Process (AHP) to translate pairwise judgments about the importance of these criteria into weights. I then used TOPSIS to rank the scenarios according to their distance from the most and least desirable combinations of indicator values.

## What a planner can learn

A planner interested in emissions can examine how an interconnection changes the heat supply mix. A planner working within a capital budget can assess the investment required for that same option. Changing the weights makes it possible to test whether the preferred scenario depends on which objective receives the most emphasis.

I built the assessment workflow in Python and wrote a step-by-step guide for running it. The tool produces spreadsheet outputs for reviewing results and JSON outputs for further analysis.
