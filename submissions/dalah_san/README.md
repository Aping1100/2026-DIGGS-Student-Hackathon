# Dalah San Beta Submission

## Team Members
- Irene Peng

## Challenge Theme
Direct Design/Interpretation: Develop tools that use DIGGS data for engineering analysis, design recommendations, or automated interpretations.

## Project Description
Dalah San is a geotechnical engineering web application that integrates DIGGS XML data into practical engineering workflows. The project focuses on transforming DIGGS-structured subsurface data into engineering calculations, design checks, and interpretation-ready outputs for field and design decisions.

Current completed modules used for submission:
- Liquefaction analysis, with settlement, lateral spreading and damage indexes
- Shallow foundation analysis
- Shallow foundation settlement (Schmertmann and elastic methods, consolidation of clay with time, secondary compression)
- Deep excavation safety checks (uplift and sand boil)
- Supported diaphragm wall depth (toe kick-out, basal heave, piping)
- Cantilever excavation (wall length, moment, shear)
- Anchors, struts, wales and wall section (support loads by two diagrams and two methods, bond and tendon, strut buckling)
- Excavation movement and adjacent building (wall movement, ground settlement, damage class by two methods)
- Pile foundation (capacity, group, uplift, downdrag; lateral load with nonlinear p-y curves and group p-multipliers; group settlement by the equivalent footing, neutral plane and Meyerhof methods)
- Retaining wall (overturning, sliding, bearing, optional water and earthquake)
- MSE wall with steel strips, steel grids or geosynthetics (AASHTO LRFD, FHWA-HIF-24-002): sliding, eccentricity, bearing, strength and pullout of every layer by up to four methods side by side, overall stability, earthquake
- Soil nail wall (FHWA GEC-7): overall stability by five methods, every construction stage, nail bar and pullout, facing, basal heave, movement, earthquake
- Slope stability of slopes, cuts and embankments (Ordinary, Bishop, Janbu, Spencer and Morgenstern-Price, with a search for the critical slip surface, water, surcharge, tension crack and earthquake)
- Overall stability of concrete retaining walls, cantilever and supported excavation walls, and anchored walls: the same five methods, on the page of each wall and from the values already entered there
- Knowledge Base page: the methods, formulas, limits and sources behind the design tools
- Soil data by hand or from a DIGGS file on every soil tool (preset file or your own upload, up to 60 MB). Imported values stay editable. φ' and Su are estimates from SPT N and are marked as such
- Earth pressure by several methods, side by side: Rankine, Coulomb, Caquot-Kerisel (log spiral) and at-rest; the IBC Table 1610.1 loads for retaining walls; Terzaghi-Peck, FHWA and Henkel diagrams for struts and anchors

Design basis: IBC 2024 with ASCE 7-22, OSHA 29 CFR 1926 Subpart P, and FHWA / UFC guidance where the IBC gives no number (embedded walls, basal heave, piping). Each new design report lists the source of every required value and marks it as code or practice. The locally adopted edition and amendments govern, and a licensed Professional Engineer must review the design. AASHTO LRFD is used only for the MSE wall and, as an option, the soil nail wall.

Results and figures are shown on the web page. The Excel report is optional and holds the same figures.

The application includes DIGGS import/processing, engineering parameter handling, calculation pipelines, and result visualization to support applied geotechnical practice.

## Technologies Used
- Python
- Flask
- NumPy
- Pandas
- Matplotlib
- OpenPyXL / XlsxWriter
- HTML/CSS/JavaScript
- DIGGS XML data model

## Setup Instructions
Dalah San is a web-based tool.
https://dalah-san.onrender.com/

To run the checks against published worked examples:

```bash
python -m unittest discover tests
```

## Demo

<img width="1086" height="615" alt="welcome" src="https://github.com/user-attachments/assets/7f21c4bf-6bd9-405f-9565-80f16d5c3a37" />
<img width="1086" height="937" alt="Diggs_map" src="https://github.com/user-attachments/assets/eb43ba38-b4c7-49df-bcef-bc96a17a2724" />
<img width="1086" height="783" alt="shallow" src="https://github.com/user-attachments/assets/1c666333-c3f0-4ec8-b238-4e7f21bcc4de" />
<img width="1086" height="753" alt="uplift_sanboil" src="https://github.com/user-attachments/assets/54fac390-e79b-480b-96e7-f1f92558a7b9" />
<img width="979" height="801" alt="USGS_API" src="https://github.com/user-attachments/assets/60fd065a-9a16-4d33-bad1-dad1495a216c" />
<img width="601" height="754" alt="analysis_summary" src="https://github.com/user-attachments/assets/5d72d7e8-52b6-483f-a8ed-a1c38d2f5d97" />



## Repository Structure

<pre>
dalah_san/
├── README.md
├── LICENSE
├── docs/              # Documentation
├── demo/              # Demo materials
├── tests/             # Checks against published examples
└── src/               # Application source
    ├── app.py         # Flask entry
    ├── knowledge/     # Knowledge base for the design tools
    ├── routes/        # API routes (feedback, diggs, excavation, shallow, etc.)
    ├── templates/     # index.html (single-page UI)
    ├── static/        # CSS, JS, images, Leaflet
    ├── utils/         # Helpers
    └── tools/         # Preprocessing scripts
</pre>


