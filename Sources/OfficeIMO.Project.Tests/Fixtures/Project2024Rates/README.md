# Dated work rates

Microsoft Project desktop 16.0.20625.20206 created these synthetic files for OfficeIMO under the repository license.

Start five automatic five-day tasks on 5 October 2026 at 08:00. Assign Engineer at full units to each and select cost tables A through E respectively. Set hourly rates of 125 standard, 160 overtime and 15 per use for A. Leave B through E at zero. Set new rows for all five tables at midnight on 7 and 9 October.

| Effective day | A standard | A overtime | A per use | Increment per successive table |
| --- | ---: | ---: | ---: | --- |
| 7 October | 225 | 260 | 55 | 25 standard, 10 overtime, 5 per use |
| 9 October | 325 | 360 | 75 | 25 standard, 10 overtime, 5 per use |

Calculate and save Rates.mpp and Rates.xml. Project stores 125 as the native scalar standard rate and exports 325 in XML. The dated rows match. The assignment totals are 8215, 6800, 7400, 8000 and 8600.

Rates12.mpp and Rates12.xml use the same plan saved in Project 2007 format.
After the changes below, Project saved and reopened both the edited MPP12
and the XML conversion with all 15 dated rates and five table selections
intact. Each retained the original totals.

For Recalculated.xml, create the same plan with 450 as the 7 October standard rate in B and assign the fifth task to C. Project calculates 8215, 10000, 7400, 8000 and 7400. Merely saving the rate and selection in the original MPP retains the old cost totals.

To check resizing, remove the 7 October row from D and extend the first
row to 9 October. Add an E row effective 12 October at 555 standard,
688 overtime and 88 per use. For both native inputs Project retained
3, 3, 3, 2 and 4 rows in tables A through E after saving and reopening.
The exported dates and amounts matched all fifteen rows and the five
assignment costs still held their original totals.
