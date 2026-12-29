# LDAC — Luminescence Dose and Age Calculator

LDAC v2.0.1 · User Guide (English)

Sharp tools make good work — *The Analects of Confucius*

[中文 →](user_guide.html)

Guide updated 2026-12-25 · LDAC v2.0.1 built 2026-12-24

This Markdown edition preserves the guide’s text, figures and download links. The videos are linked below for download.

![LDAC — Luminescence Dose and Age Calculator](user_guide_images/ldac_logo.png)

> **Every figure of this guide comes from the demo the program ships with.** Choose *File → Load Demo* and press `F5` to follow it: sample ZJU23105 (quartz, 63–100 µm, 32 aliquots) gives CAM 93.33 ± 3.27 Gy, 3.20 Gy/ka and an age of 29.13 ± 1.8 ka. The project itself is [ZJU23105Q (63-100) Fermi_LDAC (v2.0.1).ldac](examplesForm/ZJU23105Q%20(63-100)%20Fermi_LDAC%20(v2.0.1).ldac).

- [1. About LDAC](#start)
- [Introduction film](#promo)
- [2. Download and installation](#download)
- [3. The window and a project](#window)
- [4. Sample information](#sample)
- [5. Dose rate information](#dose)
- [6. Measurement sequence and pretreatment](#sequence)
- [7. Equivalent-dose data](#aliquots)
- [8. SAR / BINX analysis](#sar)
- [9. PH-DR visualization](#preheat)
- [10. Dose rate and age](#calculate)
- [11. De statistics and figures](#models)
- [12. Age models](#agemodels)
- [13. Fading and the KF-De correction](#fading)
- [14. Fast ratio and component fitting](#fastratio)
- [15. Report and export](#report)
- [16. Preferences and criteria](#settings)
- [17. AI assistant](#ai)
- [Appendix](#appendix)
- [Quick-start video](#training-video)

<a name="start"></a>

## 1. About LDAC

[**Luminescence Dose and Age Calculator (LDAC v2.0.1)**](https://github.com/Peng-Liang/LDAC) is a comprehensive software package for luminescence equivalent dose (*D*<sub>e</sub>) and burial age calculations, developed as a complete rebuild of the original Excel/VBA-based LDAC v1.3 (Liang & Forman, 2019). It addresses the key statistical considerations involved in determining equivalent doses, dose rates, burial ages and their associated uncertainties, providing an efficient, accurate and reliable solution for the entire luminescence dating workflow.

To get to know LDAC, start with this 2 min 10 s introduction film…

<a name="promo"></a>

[![Introduction film preview](user_guide_images/promo_video_poster.jpg)](user_guide_images/LDAC_Promo_v2.0.1_EN_VO.mp4)

[Download the video](user_guide_images/LDAC_Promo_v2.0.1_EN_VO.mp4)

LDAC v2.0.1 introduction film (2 min 10 s, English narration, Chinese and English subtitles). This film was produced by deepseek v4.1 flash from LDAC content.

The software integrates raw measurement data analysis, growth-curve fitting, equivalent-dose determination, statistical assessment, equivalent-dose calculation under different age models, environmental dose-rate correction, burial-age estimation and uncertainty propagation into a single platform.

Building on the strengths of LDAC v1.0–v1.3, LDAC v2.0.1 works not only as a calculation tool but also as a comprehensive data-management system: users can enter, maintain, store, update and retrieve all primary data of a dating project, which keeps the analytical results traceable and reproducible years later. Because data are entered only once and used throughout the workflow, the risk of transcription errors between platforms is minimised. Laboratory measurement reports can also be generated directly from the data and the results, so the reported values match the analysis.

Since LDAC v1.0 was released in January 2020, the software has been adopted as a standard calculation tool by more than ten luminescence dating laboratories in China and abroad. **LDAC v2.0.1 is a major upgrade: the previous version was rebuilt from the ground up, with a wide range of new features introduced.** In particular, the dose-rate calculation is now more transparent, and every step of it can be inspected, traced and independently verified.

![One sample from the reader's file to the age report](user_guide_images/01_workflow.png)

Fig. 1 One sample from end to end: the file of the reader is read and its discs analysed; sample and dose-rate information are entered; doses are transferred to the aliquot table and then to the statistical and age-model calculations; and a report is generated. All steps are completed in one program and stored in one project file. Each box identifies the relevant page; the appendix gives the complete workflow.

### What this edition adds to LDAC v1.3

| New in v2.0.1 | What it means for the work |
| --- | --- |
| Rebuilt interface | One page for each analysis step instead of a workbook of sheets; the appendix gives the recommended workflow. |
| BINX analysis | Reads instrument `.binx` files directly, without prior data screening. Natural signals and growth curves are identified and fitted for each disc. Nine dose-response models are available, including linear and polynomial models, saturating exponentials, the general-order kinetics model of Guralnik et al. (2015), and the OTOR and TTOR models of Kitis et al. (2025). The workflow runs from the instrument file to the age report. |
| Fading correction and ADM | Feldspar *g*-value measurement and KF-D<sub>e</sub> correction (chapter 13), plus the Average Dose Model alongside CAM, MAM, MAX, and FMM (chapter 12). |
| Gamma spectrometry | Enter the activities of five nuclides: <sup>238</sup>U, <sup>226</sup>Ra, <sup>210</sup>Pb, <sup>232</sup>Th, and <sup>40</sup>K. LDAC then assesses uranium-series disequilibrium, including radon loss and the Ra/U and Pb/Ra ratios (chapter 5). |
| Layered burial model | Calculates the gamma dose rate for a sample in two or three layers from the U, Th, and K concentrations of each layer, the sampling layer, and the distance to each boundary (chapter 5). This supports accurate dose-rate estimates for strongly heterogeneous sequences, including samples collected at a stratigraphic boundary. |
| PH-DR visualisations | Displays and evaluates preheat-plateau and dose-recovery experiments on a dedicated page (chapter 9). |
| Single grains | Calibrates the radiation-source strength of each disc hole, either manually or from a workbook, and provides a workflow designed for single-grain data (chapter 8). |

For the complete update history and download information, open *About* from the menu bar.

<a name="download"></a>

## 2. Download and installation

LDAC is distributed as a **portable build** for each supported system. It runs directly from the extracted folder and requires no installation. Write to **Peng Liang, Zhejiang University** ([pliang@zju.edu.cn](mailto:pliang@zju.edu.cn)) to ask for a beta build — the release of this edition will be online as soon as possible.

### Portable build

1. Unpack the folder of your system (`LDACv2.0.1-Windows-x64`, `-Mac-x64` or `-Linux-x64`).
2. Start it: `LDAC.exe` (Windows), `LDAC.app` (macOS), or `./run_LDAC.sh` (Linux).
3. *File → Create Shortcut* puts an entry on the desktop and in the Start menu (on macOS it copies the application into Applications and leaves a link on the desktop). Run it again if the folder is moved.

### Double-clicking a file

- *File → Associate .ldac* — associate LDAC project files with this copy of LDAC.
- *File → Associate .binx* — associate BINX measurement files with this copy of LDAC.
- Linux writes no association of its own: the build ships a `.desktop` file — run `extras/install menu entry.sh` once in the program folder.

### Settings files

Your settings (analyst, workspace, criteria, and reader calibration) are stored in `localconfig.json` in the program folder and saved when you select *OK* in a dialog. Default values are stored in `ldacpy/parameters/factory_settings.json`. LDAC never modifies this file, so it can be edited before distributing a copy.

<a name="window"></a>

## 3. The window and a project

The window contains pages arranged in the usual analysis order.

| Page | What you do there |
| --- | --- |
| **SAR / BINX analysis** | Read a measurement file, set the integration window and models, then transfer equivalent doses to the table. |
| **Summary** | Sample, dose-rate inputs, the aliquot table, the results, and age. |
| **De Calculation** | Statistics, the figures and the models that are ticked |
| **Age Models** | Parameters and run buttons of the MAM, MAX, FMM and ADM |
| **FR and Component fitting** | Fast ratio and the components of one decay curve |
| **PH-DR visualization** | Preheat plateau and dose-recovery experiments |
| **Fading Correction** | The *g*-value of a feldspar |
| **Age-depth model** | The Bayesian age–depth model of a section: the samples are fitted together under the order of their depths (the page is still under test and asks for a password, which the author gives on request) |
| **Batch Dose Rate** | Dose rates of many samples at once |

### A project

- **New** (`Ctrl+N`) starts an empty analysis.
- **Open** (`Ctrl+O`, or `Ctrl+I`) reads a `.ldac` project, *imports* an older LDAC workbook (`.xlsm`, `.xlsx` — nothing is written back), or reads a `.binx` measurement into the SAR page.
- **Save** / **Save As** (`Ctrl+S`, `Ctrl+Shift+S`) write the whole analysis: sample, dose-rate inputs, sequence, aliquot table, settings, the figures of each page and the state of the SAR and FR pages.
- **Undo** / **Redo** (`Ctrl+Z`, `Ctrl+Shift+Z`) revert or restore changes; `F5` reruns the analysis.

<a name="sample"></a>

## 4. Sample information

The upper-left panel of the *Summary* page records the sample identity: *Lab ID*, *Field No.*, locality, additional information, sediment type, reader, analyst, submitter, and submission date.

![The sample panel](user_guide_images/02_panel_sample.png)

Fig. 2 The sample panel.

### The map of the location

Coordinates may be entered in decimal degrees, degrees–minutes, or degrees–minutes–seconds. The map centres on the location and displays a marker. *Elevation*, in metres above sea level, is used in the cosmic dose-rate calculation; valid values range from **−500 to 8848.86 m**. *Depth* is the depth below the ground surface.

The small icon under *Depth* opens the **overburden water** sheet: the metres of water that stood over the sample while it was buried — a lake, a river, the sea. The water is overburden as much as the sediment is, so with a water depth entered the cosmic dose rate is read at *water depth × 1.0 + depth × bulk density*, in hg/cm², instead of at *depth × bulk density* alone; **No water** puts the sample back under the sediment alone, and the sheet says what the two columns add up to while the number is typed.

![The location map](user_guide_images/02b_map_location.png)

Fig. 3 The map, the coordinates and the elevation.

### Auto fill sample info

*Auto fill sample info* reads a sample **submission form** and uses the row matching the lab number to fill the panel: field number, coordinates, elevation, depth, locality, sediment type, submitter, and date. Fields not provided by the form retain their existing values, so incomplete forms do not erase manually entered information.

Headings are recognised by their wording in either Chinese or English (`样品区域` / `Site`, `野外编号` / `Field ID`, `经度` / `Longitude`, `高程` / `Altitude`), so the form need not keep one fixed layout.

![The submission form of the ZJU luminescence laboratory](user_guide_images/31_submission_form_ZJU.png)

Fig. 4 The submission form of this laboratory: one row per sample, the field data on the left, the submitter, the date and the comments beside it. A ready-made form, [ZJUL_SubmissionForm-2026.xlsx](examplesForm/ZJUL_SubmissionForm-2026.xlsx), comes with the program.

<a name="dose"></a>

## 5. Dose rate information

This panel contains all inputs used to calculate the dose rate. Empty fields are excluded from the calculation.

![The dose-rate panel, gamma spectrometry unticked](user_guide_images/03_panel_dose_rate.png)

Fig. 5 *γ spectrometry* **unticked**: the four element concentrations can be entered manually or read with *Auto fill elements*; the radon-chain fields below are inactive.

![The dose-rate panel, gamma spectrometry and the layer model ticked](user_guide_images/03b_panel_dose_params.png)

Fig. 6 *γ spectrometry* **ticked**: the element concentrations are supplied by the report and locked, while radon loss and the two ratios become available. *Apply layer model* is also selected, so its icon is shown; it displays *not configured* until the layer table has been completed.

### Grain size and etching

- **Grain size**: lower and upper limits in µm. Below **60 µm**, the fine fraction retains part of the alpha dose; this is described by the a-value.
- **Etching medium**: `40% HF`, `10% HF`, `30% H2SiF6` or `None`. It decides the unit of the *Etch time*: HF etching is measured in minutes and the other media in days. It also determines whether etch depth is corrected. No correction is applied for `None`, bulk H2SiF6 etching, or grains smaller than **40 µm**.
- **Etch depth** 18–22 µm by default, the laboratory default for HF; the mark <img src="user_guide_images/icon_etch.png" alt="the mark of the etch table" width="18" height="18"> after the row opens the etching experiments on which it is based (Fig. 14).

### Element concentrations

- U, Th, Rb in `ppm` or `Bq/kg`; K as `% K2O`, `% K` or `Bq/kg`. The box converts what it is given; the calculation always works in ppm and % K.
- **Internal** radionuclides (inside the grain) go in the same units.
- **Rb from K** calculates the rubidium instead of asking for it.
- **Water** in % of dry weight, **organic content** in % if the sample has one.

### Auto fill elements

The button below **Rubidium (Rb)** imports U, Th, K, and Rb, including their uncertainties and units, from an element-concentration table. The matching row is identified by **Lab ID**. Supported files are CSV, TSV, TXT, and Excel workbooks (`.xls`, `.xlsx`, and `.xlsm`); LDAC v1.0–v1.3 workbooks are read from their *Summary* page.

- The button is disabled until *Lab ID* is entered, because this value identifies the source row.
- An element the table gives without an error gets **2 %** of its value (**5 %** for potassium); the log line then says *error assumed*.
- Existing values are **checked** rather than silently overwritten: matching values flash green; conflicting values retain a **red outline** until edited or until another table is read.
- While a gamma-spectrometry report owns the four rows, the button and the rows are switched off: the contents then come from that report.

### Gamma spectrometry

A gamma-spectrometry report provides five activities: <sup>238</sup>U, <sup>226</sup>Ra, <sup>210</sup>Pb, <sup>232</sup>Th, and <sup>40</sup>K. U, Th, and K concentrations are derived from <sup>238</sup>U, <sup>232</sup>Th, and <sup>40</sup>K. The <sup>226</sup>Ra / <sup>238</sup>U ratio evaluates uranium-series disequilibrium above radon, while <sup>210</sup>Pb / <sup>226</sup>Ra is used to calculate **radon loss**.

Selecting ***γ spectrometry*** assigns the four element rows to the report and locks them against manual editing. The three uranium-chain fields below become available. Figures 5 and 6 show the panel before and after this option is selected.

A small **icon** <img src="user_guide_images/icon_gamma.png" alt="gamma-spectrometry icon" width="18" height="18"> appears beside the option. It opens the five-activity dialog (Fig. 7), which displays the two decay chains and writes U, Th, K, radon loss, and the two chain ratios back to the panel. Activities are converted using the selected *Conversion* factor set. An activity without an uncertainty is assigned **2 %** of its value (**5 %** for potassium).

![The sheet of the five gamma-spectrometry activities](user_guide_images/03c_gamma_spectrometry.png)

Fig. 7 The mark behind the tick opens the activities of the report: ²³⁸U, ²²⁶Ra, ²¹⁰Pb, ²³²Th, and ⁴⁰K, with their uncertainties in Bq/kg. The dialog also displays the two decay chains and transfers U, Th, K, radon loss, and the two chain ratios to the panel.

### Water content

*Water* is the water content of the sample, expressed as a percentage of dry weight. The **drop icon** <img src="user_guide_images/icon_water.png" alt="water-content chart icon" width="18" height="18"> opens *Water content and dose rate* (Fig. 8). It holds the current concentrations, grain size, burial depth, and conversion factors constant while sweeping water content across the axis. Drag the marker along the curve to read the dose rate at another water content and its change relative to the sample value. When an equivalent dose (De) is already on the page - the selected age model's, or one typed under *Input De* - the age it gives at each water content (De / Dr, iterated with PADM2M) is drawn on the right-hand axis as well. This is a reference tool and does not change the water-content field. Similar icons are available beside the attenuation lists and radon-loss field.

### Radon loss

*Radon loss* is the fraction of <sup>222</sup>Rn that left the sample before decaying. A value of **0** represents equilibrium at radon in the uranium series; **100** represents complete radon loss. The **icon** <img src="user_guide_images/icon_radon.png" alt="radon-loss chart icon" width="18" height="18"> opens *Radon loss and dose rate* (Fig. 9). It holds the current page inputs constant while sweeping radon loss from 0 to 100 %. The sample value is marked on the curve, and the marker can be dragged to inspect other values. Like the water-content chart, it is a reference tool and does not modify the sample.

![Dose rate against water content](user_guide_images/03d_water_contents.png)

Fig. 8 *Water content and dose rate*: the total curve with its four components, the dashed line at the water content the sample is computed with, and the marker dragged to 29.2 % — 2.818 against 3.204 mGy/yr, 12.1 % lower.

![Dose rate against the radon loss](user_guide_images/03e_radon_loss.png)

Fig. 9 *Radon loss and dose rate*: the total curve over its four components, the loss of the sample (0.0 %) marked, and the marker dragged to 40.1 % — 3.062 against 3.204 mGy/yr, 4.4 % lower.

### Dose rate parameters

| Row | Choices |
| --- | --- |
| Conversion factors | `Adamiec1998`, `Guérin2011` (default), `Liritzis2013`, `Cresswell2018` |
| Alpha grain attenuation | `Bell1980`, `Brennan1991` (default), `Martin2014` |
| Beta grain attenuation | `Mejdahl1979`, `Brennan2003`, `Guérin2012-Q` (default), `Guérin2012-F` |
| Etch attenuation | alpha: `Bell1979`; beta: `Bell1979` or `Brennan2003` |
| a-value, bulk density | the alpha efficiency and the density in g/cm³ (1.6 by default) |

Four rows in this section include a small **icon**. Click it to open the source table for the selected parameter set or a curve with the current sample value marked:

| Mark behind | What it opens |
| --- | --- |
| <img src="user_guide_images/icon_conversion.png" alt="conversion-factor table icon" width="18" height="18"> *Conversion* | The nine factors in the selected set: α, β, and γ factors for U, Th, K, and Rb, with their uncertainties. |
| <img src="user_guide_images/icon_attenuation.png" alt="attenuation-curve icon" width="18" height="18"> *α grain atten.* | The selected attenuation curve against grain size, with the current sample range marked. |
| <img src="user_guide_images/icon_attenuation.png" alt="attenuation-curve icon" width="18" height="18"> *β grain atten.* | The corresponding beta attenuation curve, marked at the same grain size. |
| <img src="user_guide_images/icon_attenuation.png" alt="attenuation-curve icon" width="18" height="18"> *β etch atten.* | The selected curve against etch depth, marked at the current sample depth. |

The *α efficiency* row has its own icon <img src="user_guide_images/icon_a_value.png" alt="alpha-efficiency table icon" width="18" height="18">. It opens the a-value table of Durcan et al. (2015); for example, the value for coarse quartz is 0.10 ± 0.02 (Fig. 15).

Figures 10–13 show these four dialogs for the demo sample (63–100 µm, etch depth 18–22 µm, Guérin et al., 2011 conversion factors).

![The conversion factors of the four sets](user_guide_images/03f_conversion_table.png)

Fig. 10 The nine factors of all four sets, the one in use (Guérin et al., 2011) highlighted in amber, including its name, values, and uncertainties. The other three sets are greyed out. The lower section lists uranium factors before and after <sup>222</sup>Rn loss. Zoom in to read the wide table.

![Alpha grain-size attenuation of the set](user_guide_images/03g_alpha_grain_attenuation.png)

Fig. 11 The alpha grain-size attenuation of Brennan1991: U, Th, and combined-factor curves, with the sample range of 63–100 µm shaded. The dashed line is the mean value used in the dose-rate calculation.

![Beta grain-size attenuation of the set](user_guide_images/03h_beta_grain_attenuation.png)

Fig. 12 The same for beta (Guérin2012-Q), marked at the sample grain size.

![Beta etch attenuation of the set](user_guide_images/03i_beta_etch_attenuation.png)

Fig. 13 The beta attenuation against the etch depth (Brennan2003), marked at the sample etch depth of 18–22 µm.

Two additional icons work in the same way. The icon beside *Etch depth* in the sample panel opens the HF-etching experiments underlying the 18–22 µm range: material removed after 10, 20, 40, and 60 minutes for each mineral, acid strength, and stirring condition (Duval et al., 2018). The icon beside *α efficiency* opens the published a-values (Durcan et al., 2015). Both dialogs are reference tables; neither changes the sample.

![The etching experiments behind the etch depth](user_guide_images/03j_etch_table.png)

Fig. 14 HF-etching experiments underlying the selected etch depth: material removed after 10, 20, 40, and 60 minutes for quartz in 40 % HF and K-feldspar in 10 % HF. The column and row for this sample (quartz, 40 % HF, 40 min) are highlighted in amber. The upper panel shows the alpha dose removed by etching against etch depth, with the sample's 18 µm depth marked.

![The published a-values](user_guide_images/03l_a_value_table.png)

Fig. 15 The published a-values, per mineral and grain size, each with the paper it comes from; the value of this sample (0.100 ± 0.020, coarse quartz) is printed in the heading.

Ticking ***User-specified dose rates*** replaces the calculated alpha, beta, gamma, cosmic and internal dose rates with your own values (in the unit of the *ka* / *yr* switch); the fields appear below the tick.

### Layered burial model

Ticking *Apply layer model* scales the gamma dose rate by the layers around the sample — two layers, or three with a bed in between. The small column <img src="user_guide_images/icon_layer_model.png" alt="the mark of the layer model" width="18" height="18"> that appears behind the tick opens the table (Fig. 16): the U, Th and K of each layer, the layer the sample came from, the distance *d* from the sample to the boundary and, for three layers, the thickness *t* of the bed. The three concentrations of the panel are written into the row of the sampling layer, and a table filled in from nothing writes its sampling layer back into the panel, so a sample can be entered in either place. Untick the box and the table, its numbers and the column go.

![The table of the layered burial model](user_guide_images/03k_layermodel.png)

Fig. 16 *Layered burial model*: the three layers with their U, Th and K, the sampling layer B, *d* = 10 cm and *t* = 20 cm. On the left the curve of U against *d* — solid: the fraction of the nuclide's dose rate, broken: the contribution of the layer — on the right the burial column with the 30 cm within which most of the gamma dose rate is gathered. The three layers contribute 12.0, 76.1 and 12.0 % here.

### Cosmic dose rate

The mark <img src="user_guide_images/icon_cosmic.png" alt="the mark of the cosmic sheet" width="18" height="18"> behind the *Age estimate* row opens the four figures the cosmic dose rate of the sample is read from (Fig. 17): **A** the standard curve of the dose rate against the depth, **B** the table of the geomagnetic field-strength correction, **C** the altitude factor of the elevation and **D** the three parameters F, J and H. Everything is held as the panel stands it — the age range, the coordinates, the depth, the density and the elevation — and the footer prints the numbers the calculation used for this sample: F, J, H, *f*<sub>s</sub>, *f*<sub>h</sub>, the sea-level dose rate and the cosmic dose rate. Nothing is written back into the sample.

![The cosmic dose rate of the sample in four figures](user_guide_images/02c_cosmic_dose_rate.png)

Fig. 17 *Cosmic dose rate calculations*: **A** the dose rate against the depth in hg/cm² with the two fits of Prescott & Hutton and the depth of the sample, **B** the field-strength correction *f*<sub>s</sub> over the age range and the geomagnetic latitude, with the cell of this sample marked (λ = 37.1°), **C** the altitude factor (*f*<sub>h</sub> = 1.474 at 1.1 km) and **D** F, J and H. The footer gives D<sub>c</sub> = 0.1628 mGy/yr for this sample.

### Batch Dose Rate

The *Batch Dose Rate* page computes the dose rate of many samples from a table and writes the result back into the table.

<a name="sequence"></a>

## 6. Measurement sequence and pretreatment

The panel records how the run was measured, so the project carries the protocol and not only the numbers.

![The sequence panel](user_guide_images/04_panel_sequence.png)

Fig. 18 The sequence and the pretreatment.

- **Protocol** — SAR, pIRIR, TT-OSL … — is the measurement sequence the run was measured with. The **name of the measurement file carries it**, so *Info Check* fills it in (below) or it is picked here by hand. Beside it stand the **irradiation date**, the stimulation power, preheat and cutheat, the test dose and the stimulation time, the beta strength (e.g. 70 %) and the plate diameter.
- **Dating mineral**: `Quartz`, `K-Feldspar`, `Polymineral` or `Other`; the list is editable.
- **Sequence**: one row per step, a *dose* step with its series, a *heat* step with temperature and time, a *stim* step with the light source as well. The steps are read out of the measurement files (`.binx`, `.SEQ`) and the logs of a run when the program is given them.

**How the sequence gets in.** *Info Check* on the toolbar opens on **the measurement file of the sample and the sequence file beside it** (`.SEQ`, or the `.sec` the sequence editor saved), so the right file is found without browsing. The recorded steps are then laid beside the *Record sequence information* table, one row each, and every row the file can answer is marked; **Update** writes what the files say into the form — the Lab ID, the grain size, the dating protocol, the reader of the file and the steps of the sequence.

The dialog lists one check per row: **Lab ID**, **grain size**, **dating protocol**, the name stored in the files, the **reader** and its System ID, file names, and each sequence step with its dose, preheat, cutheat, and measurement conditions. *In LDAC* is shown alongside *In the files*. The *Result* column reports **matches**, **differs** (the file value is red), **incomplete**, or **cannot be read**. *Update* updates one row, *Update all* updates all differing rows, and *Check again* rereads the files. A summary at the bottom counts the results, while *What was read from the file* shows the original source text.

![The info check of the measurement files](user_guide_images/33_InfoCheck.png)

Fig. 19 *Info Check* of one measurement: the sample number, grain size, protocol, and reader stored in the file are compared with the values in LDAC; the sequence steps are listed below. Four of the seven checks match and three differ (red). *Update* copies the file value into the form.

### Naming the measurement files

*Info Check* reads information from file names. For efficient batch analysis, use a consistent naming convention. The laboratory number should be the unique sample identifier, and each sequence file should be named

`LabID (grain size) (discs)_protocol_reader.binx`

For example: `ZJU23105 (63-100) (1-8)_dSAR_Fermi.binx`. The lab number, grain size, and disc range precede the final underscore; the protocol and reader follow it. LDAC therefore reads the protocol from the name and the remaining details from the file. Quartz is the default and needs no suffix. Add `KF` or `PM` after the lab number for K-feldspar or polymineral samples, for example `ZJU23105KF (63-100) (1-8)_pIRIR_Fermi.binx`. Saved projects use the same order and spell out the mineral code, for example `ZJU23105Q (63-100) Fermi_LDAC (v2.0.1).ldac`.

**Reader and irradiation date** are stored for each file. With **Auto date** selected, LDAC uses the date recorded in each file. With *Multi-readers* selected, each row can have its own date; blank rows use the panel's *Irradiation date*. A single date for the entire table implies one radiation-source strength for the sample.

<a name="aliquots"></a>

## 7. Equivalent-dose data

The aliquot table contains the data used by every model: one row per disc with its *D*<sub>e</sub> and uncertainty, recycling ratio, recuperation, fast ratio, and IR depletion.

![The aliquot table](user_guide_images/06_table_aliquots.png)

Fig. 20 The aliquot table.

### Where the rows come from

- the *SAR / BINX analysis* page, after *Analyze all aliquots* and *Transfer data* (chapter 8);
- a summary table of **Analyst** (`.anr`), read by its column names (`ED`, `ED_Err`, `Recup1`, `RR1` …);
- an **LDAC workbook** (`.xlsm` / `.xlsx`);
- the keyboard, or a paste from a spreadsheet.

### The *Use* box and the criteria

- A row is included when **Use** is selected *and* both *D*<sub>e</sub> and its uncertainty are available. Negative doses are included unchanged; only Normal statistics can use them (chapter 11).
- *Accept criteria* **mark** a row: the cell is coloured and its tooltip identifies the failed limit. Criteria never reject a row automatically; use *Use* or the context menu to make that decision.
- Each value is assessed with its own uncertainty. It is marked only when it remains outside the limit after that uncertainty is considered.

The *De* column is in seconds for a timed reader and in Gy otherwise. The two units are converted using the sample radiation-source strength. A table with **more than one** source strength has no single seconds scale, so conversion is disabled and values remain in Gy.

<a name="sar"></a>

## 8. SAR / BINX analysis

This page converts a measurement file into equivalent-dose data.

![The SAR / BINX analysis page](user_guide_images/16_window_sar_analysis.png)

Fig. 21 The SAR / BINX analysis page.

### Reading a file

1. *File → Open* a `.binx` / `.bin` file, or drop it on the page.
2. Select the **signal** — `OSL` or `IRSL` — and, when relevant, the measurement temperature.
3. On every load, the *Data type* of the first signal record of each disc (each grain for a single-grain file) and measurement condition is set to `Natural`. *Data type (file)* still shows the original value; it can be changed by hand in *Raw data*.
4. Set the **unit** used to report equivalent doses.

The *Current file* list holds the `.binx` files of the working folder (the *Workspace*); *Browse…* reads a BINX file of any folder. Click the *Show Sequence* button below the *Current file* list to open the matching `.sec` (preferred; otherwise `.SEQ`) file beside the BINX in a window.

The *Summary* page has the same *SEQ* button beside the *Dating protocol* list. Its window can select any `.sec` in the current folder; *Auto record SEQ* at the top right writes the selected sequence into the Summary table.

*Samples* shows only the interval the file explicitly gives for each set; a wholly empty set stays blank. The *Run* header and Set rows have the same height. With a sequence file, *Recycl.* selects identical test conditions at the same irradiation; *IR deplet.* compares the same irradiation with and without IR excitation, with IR as the numerator.

![The raw data and the decay curve](user_guide_images/17_window_sar_raw_decay.png)

Fig. 22 The record, the decay curve and the integral window.

### The integral window

- With **Auto channel** selected, the four channels are calculated from the two durations: *Signal* (0.32 s) and *Background* (5.0 s), measured after the reader run-up before the lamps reach full power.
- The two durations - the channel widths - belong to the **settings of this installation**: a width that is moved is written into `localconfig.json` at once, and the next disc file opens on the widths last used. A window a project carries still wins. A single-grain file starts at 0.02 s of signal and 0.2 s of background (chapter 8).
- The arrows of the two duration boxes step by **one channel** of the open record: 0.16 s where a channel lasts 0.16 s, 0.01 s on a single-grain file. Without a file they keep the half second. A value that stands between two channels is brought onto the nearest one **in the direction of the click** first - 5.00 s goes up to 5.12 s and down to 4.96 s - and the clicks behind it add or take one channel each.
- When it is cleared, enter the four channels manually; LDAC retains those values.
- **Background mode**: `lbg` uses the final seconds of the record, after the signal has decayed. `ebg` uses an equally long interval immediately after the signal window, the early background of a SAR protocol.

### Models and options

| Item | Meaning |
| --- | --- |
| Decay model | the model the decay curves are fitted with |
| Growth model | the dose-response model: Linear, Quadratic, Cubic, Exponential, Two exponentials, Exponential + linear, GOK, OTOR or TTOR (chapter 1) |
| Previous BG for test | Reads the test dose against the background of the previous record. |
| Use recycled | Includes the recycled point in the fit. |
| Through origin | the growth curve is fitted without an intercept |
| Fit error | `covariance` (the parameters and their correlation), `chi2` (scaled by the reduced chi-square) or `deviation` (the average deviation, what *Analyst* uses) |
| Measurement error | an error of the measurement itself, added in quadrature |

### Acceptance criteria

The *Acceptance criteria* group in the left column sets the limits a disc is judged by: *Recycling ratio limit* (%), *Max test dose error* (%), *Max paleodose error* (%), *Max Recup.* (in Lx/Tx, % of N or % of TD, chosen in the box beside it), *Min IR deplet.* and *Tn signal > 3σ above BG*. Every criterion has a tick box of its own; only a ticked criterion is applied, and its limit box is enabled or greyed with it. A disc that misses a limit is written in red in the *Results* box but is only **marked** by default: tick *Reject a disc that misses a criterion* to have it rejected as well (a single-grain file opens with this ticked and is filtered by the criteria); cleared, the disc stays until *Accept* / *Reject* or the *Use* box of the aliquot table decides. *Use errors when applying criteria* (ticked by default) judges each limit with the error of the number, so a disc is marked only when it misses the limit even at its best.

### Disc, grain and pseudo-SA

*Aliquot mode* determines how LDAC reads a disc: `SA` for the whole disc, `SG` for one grain of a single-grain disc, or `PSA` for the summed grains of a single-grain disc. Disc runs open in `SA`; single-grain files open in `SG`.

### Writing the results into the table

*Analyze all aliquots* reads every disc of the file with the settings the page stands on; *D*<sub>e</sub>, its uncertainty, the ratios and the recuperation first go into the *Sample data* table of this page, one line per disc. Records whose *Used* box is cleared in *Raw data* take no part in the analysis. When the run has been checked, press *Transfer data*: the lines that carry a dose are then written into the aliquot table of *Summary* — the row of the same file and disc is updated, a missing row is added, and the *Accept* / *Reject* marks and the integration window travel with the dose. Lines without a dose stay in the *Sample data* table and are named on the status line.

### An interrupted run

A run that was stopped and restarted may be stored in two files. Open the first file and select *Merge BINX…*; LDAC joins records in measurement order and immediately loads the merged measurement.

![Merging two BINX files](user_guide_images/25_dialog_merge_binx.png)

Fig. 23 *Merge BINX…*.

![The merged measurement read into the page](user_guide_images/26_window_sar_merge.png)

Fig. 24 The merged measurement in the page: 248 curves of 8 discs, with records from the two files joined in measurement order. The *Source* column identifies the originating file for each record, and a disc split by the interruption is processed as one disc.

### The figures

*Plot parameters* in the left column controls the figures displayed above the tables (Fig. 21). *Decay curves* and *Growth curve* are selected when a file opens; select any of the other five figures to add them. The ticked figures stand in one row in the order they were ticked: signal-reading figures first, dose-reading figures after them, each panel lettered in its top left corner (A, B, …), and an unticked figure takes no room.

Clicking the *NatSAR* button or tab clears *Growth curve*; it can be selected again manually when needed.

| Figure | What it shows |
| --- | --- |
| Decay curves | the counts of the record against the time of its stimulation, the fitted decay behind them, and the signal and background windows filled in their own colours |
| Growth curve | *Lx/Tx* of every step against its dose, the curve fitted through the points, and the natural signal carried across to the equivalent dose |
| Test-dose sensitivity | the test response of every cycle, *Tx/Tn* around 1 — a sensitivity that drifts is seen as it drifts |
| IRSL + OSL | the infrared stimulation of one step against the OSL measured behind it; disabled while the file runs one stimulation per step. **Align initial points**, ticked by default, shifts the IR and the OSL of a step by the run-up of their own record so that the two start together at nought; cleared, every curve is drawn on the seconds the reader wrote. **Log x** and **Log y** independently switch the time and counts axes to logarithmic scales; the log time axis is labelled in the seconds of the signal, exactly as in *Decay curves*, and the run-up in front of the signal is left out of it |
| Abanico plot | the doses of the discs the aliquot table accepted, as the fan, the precision axis and the density strip of Galbraith & Green (1990) |
| De comparison | the dose of every signal of the file, one point per test condition — does the dose move with the condition? |
| Multi-signal DRC | the growth curve of every ticked condition in one drawing, each with its own colour and marker, the natural signal of a condition projected onto the dose axis on request |

Each figure has its own controls: line width, logarithmic time or count axes, axis ranges, and phase shine-down (one time-axis band per test condition, with the width of that condition's stimulation). A logarithmic time axis carries about five numbers — 0.1, 0.3, 1, 3, 10, 30 s — spread evenly over the figure, and the seconds between two of them are marked by the short ticks of a minor tick, so a reading that falls between two labels still has a mark to sit on; a decade that a couple of pixels hold is left unmarked. The growth-curve options can show equivalent-dose uncertainty at both intersections. *De comparison* selects the display mode (run CAM, one point per condition, or every disc coloured by number) and whether values are labelled. The *Conditions* list in *Multi-signal DRC* selects the displayed curves.

Three figures are available for the complete file:

![The Multi-signal DRC of three IRSL temperatures](user_guide_images/30_window_sar_multi_drc.png)

Fig. 25 *Multi-signal DRC* of a sample measured at 110, 140 and 170 °C: **A** the decay curves of the disc, the phase shine-down banding the time axis by condition, **B** the growth curve of every ticked condition in the colour of its band, each natural signal projected onto its own dose.

![The De comparison of three measurement conditions](user_guide_images/30b_De_comparison.png)

Fig. 26 *De comparison*: **A** the CAM of the discs each condition accepted — 26.0 ± 0.8 s at 110 °C, 30.5 ± 1.0 s at 140 °C, 30.4 ± 1.1 s at 170 °C — and **B** the growth curve of one of those discs with its natural signal. The table under the figures carries the dose of every disc and the CAM of every condition.

![The infrared and the blue stimulation of one step](user_guide_images/30c_IRSL-OSL.png)

Fig. 27 *IRSL + OSL* of a double-SAR file: **A** the two stimulations of one step, the natural, the test dose and a regeneration point read one after the other, **B** the infrared and the blue signal of the natural, each read from the start of its own stimulation. The infrared is drawn in dark red, the OSL behind it in blue; *Step* chooses the step that is drawn, *All steps* draws every one of them.

*All figures* controls shared settings: axis-label, tick-label, and legend sizes. *Save figure…* exports the row as one plate, with panels 1 mm apart and lettered, to the workspace *Figures* folder as PNG, SVG, or PDF. *Export width* is 150 mm by default (one printed column), and *Figure DPI* sets the raster resolution. The on-screen display is unchanged. In an SVG or a PDF every tick, every point and every error-bar cap is a path of its own, so the line width of a tick can be set in Illustrator or Inkscape like that of any other line of the drawing. *Grid* draws the grid of the figures of this page (the row opens cleared, so a figure is drawn clean until the grid is asked for; the Abanico plot keeps its own frame and has none) and *Grid width* sets how heavy its lines are. A legend carries no box and no fill: it is written straight on the drawing.

### Single grains

A single-grain file contains one record per grain. In `SG` *Aliquot mode*, the page analyses one grain at a time: *Disc number* and *Grain number* select the grain, the disc image marks its hole, and the figures and tables show data for that grain only. A grain whose signal does not exceed its hole background fails the criteria; therefore, a single-grain file opens with *Reject a disc that misses a criterion* ticked.

*Analyze all grains* analyses every grain of every disc and writes one row per grain to *Sample data*.

![One grain of a single-grain disc](user_guide_images/33_SingleGrainAnalysis.png)

Fig. 28 One grain of disc 2: its decay curves (**A**), its growth curve with the natural signal carried across (**B**), and the grains of the disc in *Sample data* — the row of the grain on the screen in blue, the rows a criterion marked in red. The line under the table gives the CAM of the discs that were accepted.

The irradiator of a single-grain disc does not have the same intensity in every hole. Calibrate it grain by grain in *File → Source calibration*, on the *Single grain* tab (Fig. 29), using the time each standard-quartz grain requires to receive its known dose. LDAC then calculates the radiation-source strength for each hole and uses that strength for its grain. One disc belongs to **one instrument**: the *Instrument* list at the head of the tab picks the disc that is shown, *Add instrument…* gives another single-grain reader a disc of its own and *Remove* drops the one on the screen - a grain is read with the disc of the instrument its measurement file was run on. This laboratory's calibration file is [ZJUL_SG_DoseRate.csv](examplesForm/ZJUL_SG_DoseRate.csv), which records the standard-grain doses and calibration date; select *Load CSV…* to import it.

![The source strength of every hole of a single-grain disc](user_guide_images/32_SingleGrainSourceCalibration.png)

Fig. 29 The calibration of one disc, hole by hole: the dose of every grain of the standard and the strength it gives, the map of the disc with the strength painted in the colour of each hole — the grain on the screen ringed — and the mean, the standard deviation and the range of the disc under the two pictures.

<a name="preheat"></a>

## 9. PH-DR visualization

This page groups a run for **preheat-plateau** or **dose-recovery** analysis and displays the figures used to interpret the experiment.

![PH-DR visualization](user_guide_images/22_window_ph_dose_recovery.png)

Fig. 30 A dose-recovery measurement.

- **Source of conditions:** Preheat temperatures and cutheats are read directly from the measurement files, so they do not need to be entered twice.
- **Left column:** Selects included records, associates cutheats with preheats, and selects displayed discs.
- **Figures:** tick them under *Plot parameters* — *PH (D-T plot)* (the *D*<sub>e</sub> against the preheat temperature), *DRT plot* (the dose-recovery ratio *D*<sub>e</sub> / given dose), *DRT hist* (the histogram of that ratio, unticked at the start) and *Recycl./Recup.* (recycling ratio and recuperation), with the growth curve of the aliquot below them.

![Cutheats](user_guide_images/23_window_ph_cutheats.png)

Fig. 31 The cutheat subsets.

![Sample menu](user_guide_images/24_window_ph_sample_menu.png)

Fig. 32 The samples of the run.

**Interpreting the result:** A plateau is a range of preheat temperatures over which *D*<sub>e</sub> remains stable. Dose recovery is the ratio of measured to administered dose, reported with its uncertainty and aliquot overdispersion.

<a name="calculate"></a>

## 10. Dose rate and age

![Dose rate and age](user_guide_images/05_panel_calc.png)

Fig. 33 The dose rate, the age and the age estimate.

- The panel lists every component — alpha, beta, gamma, cosmic, internal — with the water and organic corrections already applied, and the total.
- **Cosmic** is read from the elevation, the depth and the density; a **layer model** scales the gamma component by the layers around the sample.
- **Age** = *D*<sub>e</sub> / dose rate. The **datum** correction shifts an age by a known offset (years CE) when it is needed.
- Ages are quoted in *ka* or *yr*, and the *Round* list beside them sets the step the tables are written in: 0.01, 0.1 or 1 ka (10, 100 or 1000 years) with *ka* — 0.01 ka, 10 years, by default — and 5, 10 or 100 years with *yr*. The result panel above keeps every digit.

<a name="models"></a>

## 11. De statistics and figures

This page displays equivalent-dose statistics, figures, and the selected models.

![The De Calculation page](user_guide_images/07_window_de.png)

Fig. 34 The *De Calculation* page.

### Statistics

- COM and CAM; overdispersion by fixed-point iteration; profile log-likelihood with its 95 % interval; weighted skewness; and the χ² homogeneity test.
- **Normal** / **Log-Normal**: Log-Normal statistics log the doses, so zero and negative values cannot be used; LDAC identifies the affected discs. Normal statistics use doses unchanged and label each model as **unlogged**: `CAM-ul`, `MAM-3ul`, or `FMM-ul`.
- Overdispersion always uses the fixed-point estimate. *Plot-Lik (profile log-likelihood)* chooses which deviation is shown beside the overdispersion — the 95 % interval of the profile, or 1/√(2·OD²·Σw²) — and draws, in the sheet opened by the mark beside the CAM row, the profile log-likelihood of the overdispersion beside the likelihood of the dose. An overdispersion that rounds to 0 % is shown as **0**.

### Figures

Six figures are available: **Radial plot**, **KDE/PDF**, **Abanico plot**, **Histogram**, **Recycling ratio**, and **Recuperation**. At most four are displayed at once. A new project opens with four side-by-side panels: **A** radial plot, **B** Abanico plot, **C** KDE/PDF, and **D** recycling ratio. The profile log-likelihood of the overdispersion is no longer one of these figures: it is the second panel of the sheet the mark beside the CAM row opens, beside the likelihood of the central dose, and *Plot-Lik* works the profile out.

Figures can be exported as **PNG**, **SVG**, or **PDF** using the page's *Export width* (150 mm) and *Figure DPI* (400) settings. SVG and PDF preserve curves as vectors and labels as text. Every file is written *without a white background*: the drawing carries no page of its own, so a figure dropped on a slide or set in a coloured column shows the colour behind it. What is drawn on the figure — the wash of a histogram, the box behind a legend — is kept.

### Rows the statistics use

Statistics use every row with *Use* selected and both a *D*<sub>e</sub> and an uncertainty. Negative doses are allowed only for Normal statistics.

<a name="agemodels"></a>

## 12. Age models

![The Age Models page](user_guide_images/11_window_age_models.png)

Fig. 35 The *Age Models* page.

| Model | What it is |
| --- | --- |
| **CAM** | central age model; the overdispersion is estimated |
| **COM** | common age model; no overdispersion |
| **ADM** | average dose model; one sigma_m, no chain |
| **IEU** | internal–external consistency model (Smedley, 2015): the criterion *R* = α<sup>2</sup><sub>in</sub> / α<sup>2</sup><sub>ex</sub> is read from the lowest doses upwards and the weighted mean of the well-bleached group is the dose; the overdispersion of the *MAM-3* row is added to the error of every aliquot first |
| **MAM-3**, **MAM-4** | minimum age model, three or four parameters, sampled by a Monte-Carlo chain |
| **MAX-3**, **MAX-4** | maximum age model, likewise |
| **FMM** | finite mixture model of component ages (Galbraith & Green, 1990): each component a normal distribution of ln *D*<sub>e</sub> (of *D*<sub>e</sub> itself under Normal statistics) with one spread σ<sub>b</sub> shared by them all, the number of components chosen by the BIC |

The boxes are the **selection** of the sample: a ticked model is drawn in the figure and listed in the *Results* table, the *Full table* and the report; an unticked one appears nowhere. Ticking one also makes it the model the sample is **reported with**, and *Preferred model* picks another out of the ticked ones. In the *Full table* every ticked model gets an age column — a MAM carries *, a MAX or an FMM **, an ADM †, the CAM no mark at all.

### Parameters

| Model | Defaults |
| --- | --- |
| MAM / MAX | 8000 iterations, 500 burn-in, thinning 10; initial parameters worked out of the data unless given |
| MAM-3 | σ<sub>b</sub> = 0.11 ± 0.04 |
| ADM | σ<sub>m</sub> = 0.10 ± 0.02, 5000 resamples, 95 % interval |
| FMM | σ<sub>b</sub> = 0.11 while *Auto* rules the number of components; K = 1 … 6 fitted and the BIC chooses |
| Monte-Carlo | 5000 repeats; *Random seed* makes a run repeatable |

σ<sub>b</sub> and σ<sub>m</sub> are typed in **per cent** (`11` stands for 0.11). γ and μ are log-dose parameters and do not follow the dose unit; *D*<sub>e</sub> does. A MAM-4 that comes out with γ above μ is written in red with a tooltip: the data then carry a single component, and the three-parameter model is the one to quote. A MAX-4 is never marked.

<a name="fading"></a>

## 13. Fading and the KF-De correction

![Fading correction](user_guide_images/12_window_fading.png)

Fig. 36 The *g*-value of a feldspar.

The **Fading Correction** page measures the anomalous fading of a feldspar: the *g*-value in %/decade, with the two measurement times and the aliquots it was worked out from, and the corrected age of the sample following Huntley & Lamothe (2001), with the *g*-value of the sample referred to two days.

On the Summary page the **Optional KF-De correction** block applies the correction to the **result of an age model**: the *Residual subtraction* row holds the residual dose in Gy and its error, that dose is taken off the De the model answers (the errors added in quadrature) before the De is read as an age, and the age it gives is then corrected for the fading with the *g-value (2 d)* row. Neither step is put on the discs: the age models, the De tables and the figures work on the doses as they were measured, and the corrected age stands in a column of its own beside the age as measured.

<a name="fastratio"></a>

## 14. Fast ratio and component fitting

![Fast ratio and components](user_guide_images/27_window_fast_ratio.png)

Fig. 37 The fast ratio and the components of one curve.

The page reads **one** record of a measurement file and gives two readings of it:

- **Fast ratio** — the ratio of the fast to the medium and slow component in two windows of the decay curve (Durcan & Duller 2011). The lamp power is taken from the calibration of the reader of that file; the blue LED is 56 mW/cm² at 100 %, the IR and green powers are typed after the measurement.
- **Component fit** — the curve is decomposed into its components, and the parameters of each are listed.

![Component decomposition](user_guide_images/28_panel_fr_decomposition.png)

Fig. 38 The decomposition.

![The record table](user_guide_images/29_table_fr_records.png)

Fig. 39 The records of the file.

The record table lists the records of the file with their windows and ratios; the file that was open and the record that stood in it are kept with the project.

Under *Plot parameters* each of the three figures carries its own scales and ranges, the shared *Grid* box draws the grid of all three of them (or takes it away; it opens cleared) and sets the width of its lines, and *Fig. text (pt)* sets the three sizes of the text.

<a name="report"></a>

## 15. Report and export

*Export Report* creates a PDF laboratory report containing the sample and dose-rate information, equivalent dose, age, age models (Table 5), and the complete parameter table (Table 6). Table 6 reproduces the window's *Full table* column by column. Each selected model has its own column, and the age from the reporting model is bold. Download the demo report for comparison: [ZJU23105Q (63-100) Report_LDAC(v2.0.1).pdf](examplesForm/ZJU23105Q%20(63-100)%20Report_LDAC(v2.0.1).pdf).

![The first page of the report](user_guide_images/13_report_page1.png)

Fig. 40 The report.

- **Report figures** are the figures shown on the SAR page, arranged as one lettered plate. LDAC also saves a sample's figures in `Figures/` beside the project and uses `Growth curves.png` as the representative growth curve.
- **Table of a folder…** exports the results of multiple projects to one table.
- **Export results** exports the sample tables as an Excel workbook.

<a name="settings"></a>

## 16. Preferences and criteria

![Preferences](user_guide_images/14_dialog_preferences.png)

Fig. 41 *Preferences*.

| Setting | What it does |
| --- | --- |
| Analyst | the name the report is signed with |
| Processes | processes a parallel calculation may use; ticked *auto* is half of the threads of the machine |
| Interface scale | 0.60 – 2.00 (default 1.00), on top of the scaling of the system |
| Figure text | how much larger the words, lines and dots of a figure stand on the screen than in the file: 1.00 – 2.00 (default 1.25) |
| Set workspace | the folder the file dialogs start in; it follows the project that is opened |

### Accept Criteria

![Accept criteria](user_guide_images/15_dialog_criteria.png)

Fig. 42 *Accept criteria*.

| Criterion | Default |
| --- | --- |
| Recycling ratio | 0.90 – 1.10 |
| IR depletion | ≥ 0.80 |
| Recuperation | ≤ 5.00 % of N |
| Fast ratio | ≥ 15 % |
| De error | ≤ 10 % |
| De | ≥ 0 Gy |

Every criterion starts switched **on** and has a switch of its own. They **mark** a disc — the cell is painted and the tooltip names the limit — and never reject it; the *Use* box of the table stays your decision.

### Source Calibration

*File → Source Calibration* holds the readers, their source strength and *System ID*, the half-life and the isotope of the irradiator, and the name of the laboratory — which is printed on the report and written into the name of the report file. The table is read and written as CSV (*Load CSV…*, *Save CSV…*), one reader per row. The tab *Single grain* of the same dialog holds the calibration of the disc of **each** single-grain instrument, hole by hole (chapter 8, Fig. 29): the *Instrument* list picks the disc that is shown, *Add instrument…* gives another reader a disc of its own and *Remove* drops the one on the screen.

### Restore Factory Settings

*File → Restore Factory Settings* deletes `localconfig.json` and puts back what `ldacpy/parameters/factory_settings.json` carries. A project that is open keeps its own criteria, readers and laboratory name until it is saved again.

<a name="ai"></a>

## 17. AI assistant

![AI settings](user_guide_images/43a_ai_settings_en.png)

Fig. 43 *AI settings…*: the switch, the service, the key and the options.

![The assistant answers about the merits of LDAC](user_guide_images/43b_ai_chat_sample_en.png)

Fig. 44 Asking about the merits of LDAC: the answer is taken from chapter 1 of this guide, point by point.

![The assistant answers about the statistical basis of the MAM](user_guide_images/43c_ai_chat_manual_en.png)

Fig. 45 Asking about the statistical basis of the MAM: the answer is taken from the program's notes (Liang & Forman, 2019) and prints the equations.

The *AI Assistant* button on the toolbar — or `Ctrl+Shift+A` — opens an independent chat window, **Lumi**, beside the right edge of the main window, and the program stays usable while it stands there. It reads the project that is open — the numbers on the sample, dose-rate, statistics and age pages — answers questions about the sample and suggests the next steps; it also answers questions about the program (it searches this guide) and about luminescence dating itself, where a built-in library of the published papers gives the answer with its full references.

Before the first question press *AI settings…* at the top right, tick *Enable the AI assistant*, choose the service in the *Provider* drop-down (DeepSeek, Qwen (DashScope), Kimi, GLM, ERNIE (Qianfan), Hunyuan, Spark, MiniMax, StepFun, SiliconFlow, OpenAI, Anthropic Claude, Google Gemini, xAI Grok, Mistral, Groq, OpenRouter and a local Ollama - its address and model are filled in at once and both may still be edited; *Custom / 自定义* keeps any OpenAI-compatible address, default `https://api.deepseek.com`), type the API key (it may also stand in the environment variable `LDAC_AI_API_KEY` or in that of the service, e.g. `DEEPSEEK_API_KEY`, `OPENAI_API_KEY`), then *Save*. **While the switch is off nothing is read and nothing is sent anywhere.** Once it is on, every question sends the conversation and a **summary** of the open sample; the table of the aliquots is sent only when *Send the aliquot table* is ticked as well.

| Control | What it does |
| --- | --- |
| Enable the AI assistant | the master switch; while it is off nothing is read and nothing sent |
| Record procedure… | records the steps and key parameters of a standard sample — the settings of the SAR page, the sample and dose-rate information filled in on the Summary page, and the tables the two *Auto fill* buttons read — so the next sample can be dated the same way; while recording the button reads *■ Stop recording (N)* and a click asks for the name of the record |
| Text size | the size of the words of the conversation (8–24 pt), kept with the settings |
| Send / Stop / Clear | send (Enter does the same), stop the answer in progress, empty the conversation |
| AI settings… | the switch, the service (*Provider*, *Endpoint*, *Model*), the API key, the timeout and the language of the answer; and three options: *Send the aliquot table* (allows every *D*<sub>e</sub> and its error to be sent), *Let the assistant run the program* (allows the actions *Analyze all aliquots*, *Transfer data*, *Run analysis*, *Save*, applying the parameters of a recorded procedure, the two *Auto fill* buttons and *Info Check*; it asks before each of them) and *Allow all* (runs every step without asking) |

The numbered steps of an answer are drawn as badges, and what looks suspicious or was left blank is marked in **red**. An answer is a guide, not a result: the numbers the program itself calculates are the ones to quote.

<a name="appendix"></a>

## Appendix

### Workflow of one sample

Follow this sequence for one sample. Each step identifies the chapter with the full instructions.

1. **The measurement** — *File → Open* a `.binx` file of the reader (or drop it on the window). LDAC loads it in the *SAR / BINX analysis* page. Set the signal, integration window, and decay and growth models; select *Analyze all aliquots* (or *Analyze all grains*) — the results first land in the *Sample data* table of this page — then select *Transfer data*. This writes each disc's *D*<sub>e</sub>, uncertainty, recycling ratio, IR depletion and recuperation into the aliquot table of *Summary*, and fills the Lab ID, grain size and reader of *Summary* from the file where they are still empty (chapter 8).
    Ready to try: [ZJU23105 (63-100) (1-8)_dSAR_Fermi.binx](examplesForm/ZJU23105%20(63-100)%20(1-8)_dSAR_Fermi.binx), the measurement of the demo.
2. **The sample** — identity, coordinates, elevation, depth, sediment type, mineral, grain size and the etching of the separate (chapter 4).
3. **The dose-rate inputs** — U, Th, K (typed, read from a table by *Auto fill elements*, or taken from a *γ spectrometry*), water content, radon loss, a-value, bulk density, and the age estimate the cosmic dose rate is read with (chapter 5).
4. **The dose rate** — conversion factors, the three attenuations, the layer model where the sample is buried in layers; the page answers the dose rate and its components (chapter 5).
5. **The sequence** — protocol, irradiation times and steps; *Info Check* fills them from the `.SEQ` / `.sec` file beside the measurement (chapter 6).
6. **The aliquot table** — read the marks of the criteria, decide *Use* for every disc, and add the doses of a foreign table when the sample comes with one (chapter 7).
7. **D<sub>e</sub> and the age** — the distribution and the statistics of *De Calculation* (chapter 11), the dose rate and the age beside them (chapter 10), the age models that are ticked and run (chapter 12).
8. **A feldspar** — the *g*-value of the fading measurement and the KF-D<sub>e</sub> correction (chapter 13); the fast ratio and the component fit describe the signal itself (chapter 14).
9. **The report** — *Export Report* for the PDF of the sample, *Export results* for the Excel tables, *Save* for the project (chapter 15).

### Shortcuts

| Key | What it does |
| --- | --- |
| `F5` | Run the analysis |
| `Ctrl+S` / `Ctrl+Shift+S` | Save / Save As |
| `Ctrl+O` / `Ctrl+N` / `Ctrl+I` | Open / New / Import a workbook |
| `Ctrl+Z` / `Ctrl+Shift+Z` | Undo / Redo |
| `F11` / `Esc` | Full screen / leave it |
| `F1` | Open this guide |
| `Ctrl+Shift+A` | Open the AI assistant |

### Files and folders

| Path | What is in it |
| --- | --- |
| `_internal/` | the program and everything it reads (in the macOS app all of it is inside `LDAC.app`) |
| `extras/` | the helper files of a portable copy: the association files, `install menu entry.sh`, `Register with the Finder.command` and `Smoke test.bat` |
| `_internal/examples/` | `Demodata_LDAC` and `Demodata_Fading` |
| `_internal/ldacpy/parameters/` | the sixteen parameter tables (conversion factors, attenuation coefficients …) and `factory_settings.json` |
| `_internal/docs/` | this guide, in English and in Chinese |
| `localconfig.json` | your own settings, written by the dialogs |

### Messages

| Message | Cause and what to do |
| --- | --- |
| “No valid equivalent-dose data” | at least two discs need both a *D*<sub>e</sub> and an error |
| “Log-Normal statistics cannot be used” | a dose that takes part is zero or negative; the message lists the discs — switch to **Normal** |
| “Illegal initial parameters” | γ has to lie between the smallest and the largest *D*<sub>e</sub>, and σ must be positive |
| “An irradiation date is required” | the reader needs a calibration date and the sample an irradiation date |
| A button went gray after an edit | the result is out of date; press `F5` |
| The dose rate is zero | check the grain size, the depth and the concentrations |
| A double-clicked `.binx` does not open LDAC | run *File → Associate .binx* and finish the choice in the *Open with* box |

### Key references

- **Liang, P. & Forman, S.L. (2019). LDAC: An Excel-based program for luminescence equivalent dose and burial age calculations. *Ancient TL* 37(2), 21–40. doi:10.26034/la.atl.2019.536**
- Aitken, M.J. (1985). *Thermoluminescence Dating*. Academic Press, London.
- Duller, G.A.T. (2007). Assessing the error on equivalent dose estimates derived from single aliquot regenerative dose measurements. *Ancient TL* **25**(1), 15–24.
- Durcan, J.A., King, G.E. & Duller, G.A.T. (2015). DRAC: Dose Rate and Age Calculator for trapped charge dating. *Quaternary Geochronology* **28**, 54–61.
- Galbraith, R.F. & Green, P.F. (1990). Estimating the component ages in a finite mixture. *Nuclear Tracks and Radiation Measurements* **17**(3), 197–206.
- Galbraith, R.F. & Roberts, R.G. (2012). Statistical aspects of equivalent dose and error calculation and display in OSL dating: An overview and some recommendations. *Quaternary Geochronology* **11**, 1–27.
- Prescott, J.R. & Hutton, J.T. (1994). Cosmic ray contributions to dose rates for luminescence and ESR dating: Large depths and long-term time variations. *Radiation Measurements* **23**(2–3), 497–500. doi:10.1016/1350-4487(94)90086-8

<a name="training-video"></a>

### Quick-start video

This 5 min video runs through a complete age calculation on a real sample: opening a `.binx` file, reading and fitting the discs, filling in the sample information and the dose-rate parameters, the equivalent-dose statistics, the age calculation and the exported PDF report. The narration is in English, with Chinese and English subtitles burned in.

[![Quick-start video preview](user_guide_images/training_video_poster.jpg)](user_guide_images/LDAC_Training%20video_EN.mp4)

[Download the quick-start video](user_guide_images/LDAC_Training%20video_EN.mp4)

Fig. 46 LDAC 2.0.1 quick-start video (English narration, Chinese and English subtitles)

LDAC (v2.0.1) — Luminescence Dose and Age Calculator. Luminescence Dating Laboratory, Zhejiang University.

---

**About this document:** this guide was generated automatically with **DeepSeek V4 Flash** at the developer's request, then reviewed and verified item by item by the developer (every screenshot is a real output of the running software). Some wording may read as machine-written or be less precise in its usage; as this does not affect the use or the understanding of the software, it was not polished sentence by sentence. **The author takes responsibility for the contents of this document.** Should anything here disagree with the actual behaviour of the software, the software prevails - please contact the author so the guide can be corrected.

© 2026 [Peng Liang](https://person.zju.edu.cn/en/pliang), Luminescence Dating Laboratory, Zhejiang University. All rights reserved.
