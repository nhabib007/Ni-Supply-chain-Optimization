# Ni-Supply-chain-Optimization
We are building a model to optimize battery grade Ni supply chain in USA
Ni(OH)2 supply network optimization

A multi period, multi objective mixed integer linear program (MILP) for designing the United States supply network for battery grade nickel hydroxide. It asks three questions:

How far can buyers cut geopolitical risk by changing where they buy from?
When does cutting it further need new processing capacity, allied or domestic?
What does each step cost in money and emissions, and how much shortage does it prevent if Chinese supply is cut?

The model chooses the sourcing network year by year, and every change has a cost. Its starting point is a material flow reconstruction of observed bilateral trade. The augmented epsilon constraint method (AUGMECON) traces the trade offs among four objectives:

Objective	Meaning
f1	Cost, minimized; discounted to 2025 on the prospective horizon
f2	Emissions, t CO2e
f3	Unmet demand, t Ni
f4	Flow weighted geopolitical risk exposure, "risk tonnes"

This repository holds the code and data behind a manuscript on optimizing the United States battery grade nickel hydroxide supply network, which is in preparation.

Code author: Nasib Al Habib (NAH), Mining Sustainability Group, Missouri University of Science and Technology.
