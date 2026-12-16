# GBA1-coverage-analysis
Automated amplicon read-depth analysis for GBA1 genotyping using a Thermo Fisher Scientific sequencer.

This analysis uses Ion Torrent Amplicon Coverage Analysis Reports as input and generates an Excel file containing normalized amplicon read depths for each sample, organized by gene, with abnormal read-depth values highlighted. One practical application of this approach is the detection of potential read misassignments between a target gene (e.g., *GBA1*) and its highly homologous pseudogene (e.g., *GBAP1*) based on characteristic reductions in amplicon read depth.

The analysis script (coverageanalysis_R1.py) runs on Python version 3.

## Usage
After running the analysis program on a command line, a dialog box appears prompting you to specify the “coverage analysis report” folder to be analyzed.

`python coverageanalysis_R1.py`

Input folder type: Amplicon Coverage Analysis Report

<br>
For example, a suffix such as "_PARK_Mix_V4_F7_Ion540_coverageAnalysisReport" is included in the folder name.

"PARK_Mix_V4_F7" indicates the PARK gene panel/project, Mix, version V4, and plate/well or batch F7.

"Ion540" indicates that the sequencing run was performed on an Ion 540™ Chip. We used an Ion S5 sequencer.

<br>
After running the analysis program, a drop-down menu appears, where you can select a gene (or all genes) for analysis.
Two result files appears in the coverage analysis report folder. The data contained in these two files is identical.

1. result.xlsx
 
2. resultHighlighted_[gene].xlsx     ([gene] indicates the selected gene. (e.g., *GBA*))

When the relative length is between 0.3 and 0.7, that cell is highlighted in orange. Cells with relative lengths greater than 1.3 are highlighted in red.

<br>
The number of barcodes is specified by "Cmax" on line 17 of the program. This variable can be changed to match your environment.

## Sample
You can download a sample data (Sample_PARK_Mix_V9_Ion540_coverageAnalysisReport.zip) and test the coverage analysis.

The folder in which the zip file is unzipped is the input of the analysis.

## Requirements
The following additional libraries are required. We have verified that it works with the following versions.

numpy==2.0.1

pandas=2.2.3

openpyxl=3.1.5
