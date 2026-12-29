# fossagrim

Scripts that prepare input to, and handle results from, the forest growth simulator
[Heureka](https://www.heurekaslu.se) for Fossagrim's project forests.

The scripts in the *core* folder contains the basic functionality of the Fossagrim library.

See the README.md file for a more general overview of the functionality

## stands.py
The scripts read a project's **Forvaltningsplan** (aka *Bestandsutvalg*, an Excel file with one row per forest
stand). They compute one area weighted *average stand* per tree species (Spruce, Pine, Birch, but more tree species will 
be allowed i the near future, this means that *SPECIES_NAMES* and *HEUREKA_SITE_INDEX_SPECIES* in *definitions.py* needs 
to be updated to cover more species) over the active stands. 
A forest stand (one row in the **Forvaltningsplan**) is considered *Active* if the *Proj vol* column in the *Forvaltning* 
sheet of the **Forvaltningsplan** is equal to 1.
Each "average" tree species is represented in the resulting *Averaged stand data* .csv file, which Heureka can import. 

Previously, the scripts have read the *data* sheet of the **Forvaltningsplan** to calculate the average forest stands.
We noticed that that sheet forgot to take into account that not all of the area in each stand was to be cut down. The 
columns *Gran hogst%"*, *Furu hogst%"* and *Lauv hogst%"* in the *Forvaltning* sheet represents the percentage of the 
area to be cut down, and this was not always taken into account in the *data* sheet when calculating the active area and
active volume.

* Need to add a *Forvaltning* option to the existing method, which reads the data from the *Forvaltning* sheet instead
of the default *data* sheet. This would imply that we need to add some more parameters to the *definitions.py* file
* Need to add two other average weighting methods, one by active volume, and one by number of "active" trees 
("Trees per daa", times the active areas) in addition to the default "active area"
* Would also like to add the option to calculate the *Geometric* mean instead of the default *Arithmetic* mean
* We also need a test script, similar to *qc_inputs_pdfs.py", that tests the different versions against each other, and the python calculated averages against the *excel* calculated averages 


