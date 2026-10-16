# Basic Chain Ladder IBNR Estimation in Python

A general insurance reserving study that converts a claim register into monthly development triangles, calculates volume-weighted development factors and projects ultimate claim amounts using the Basic Chain Ladder method.

The project demonstrates Python implementation of actuarial calculations and comparison with an Excel reference model. Development is measured from the loss date to the first reporting date, so the underlying triangle describes **reporting-delay development of the supplied claim amounts**.

**Author:** Tapiwa Matariranwa  
**Study area:** Advanced General Insurance / Actuarial Science  
**Valuation date:** 31 December 2025  
**Loss-month scope:** January 2024 to December 2025

## What the project does

- Reads claim dates and amounts from an Excel workbook.
- Filters records with missing amounts, implausible dates or reporting dates before loss dates.
- Groups claim amounts by loss month and reporting delay.
- Builds incremental and cumulative development triangles.
- Calculates volume-weighted age-to-age factors from observed pairs.
- Projects future development and calculates monthly and total reserve indications.
- Presents the calculation in both a Python script and a Jupyter notebook.

## Repository files

| File | Purpose |
|---|---|
| [IBNR_Advanced_General_Insurance.ipynb](IBNR_Advanced_General_Insurance.ipynb) | Notebook with the calculation and saved example output. |
| [ibnr_chain_ladder (1).py](ibnr_chain_ladder%20%281%29.py) | Standalone Python implementation. |
| [data IBNR.xlsx](data%20IBNR.xlsx) | Workbook containing the `Data` claim register and the `IBNR` Excel reference. |
| [data (4).xlsx](data%20%284%29.xlsx) | Alternative claim-register workbook containing `Sheet1`. |
| README.md | Setup, methodology, example results and current limitations. |

The calculation reads the claim register. It does not use the Excel `IBNR` result to calculate the Python estimate.

## Get started

### 1. Download the project

On GitHub, select **Code → Download ZIP**, extract the archive and open the extracted folder in VS Code or another Python environment.

Alternatively, clone the repository:

```bash
git clone https://github.com/Matariranwa/IBNR-Basic-Chain-Ladder.git
cd IBNR-Basic-Chain-Ladder
```

Use Python 3.10 or later. The documented script configuration was checked with Python 3.12.

### 2. Install the dependencies

```bash
python -m pip install numpy pandas openpyxl jupyterlab
```

`datetime` is part of the Python standard library and needs no separate installation.

### 3. Choose the workbook and worksheet

The code currently expects a local file named `data.xlsx`. The repository workbooks have different names, so update the configuration to match the input you intend to use.

For the workbook containing the Excel reference, use:

```python
SOURCE_FILE = "data IBNR.xlsx"
DATA_SHEET = "Data"
```

For the alternative workbook, use:

```python
SOURCE_FILE = "data (4).xlsx"
DATA_SHEET = "Sheet1"
```

Make this change near the top of the script, or in the notebook's first code cell. Run from the repository folder so relative workbook paths resolve correctly. The standalone script defaults to `Data`; the notebook currently defaults to `Sheet1`.

### 4. Run the script or notebook

For the standalone script:

```bash
python "ibnr_chain_ladder (1).py"
```

For the notebook:

```bash
python -m jupyterlab
```

Open `IBNR_Advanced_General_Insurance.ipynb`, choose a Python kernel, check the input configuration and run all cells in order. The notebook can also be opened directly in VS Code with its Python and Jupyter extensions.

### 5. Inspect the output

The program prints the cleaned record count, cumulative triangle, development factors, monthly results and portfolio totals. Full incremental and projected triangles are also available as in-memory objects. The current implementation does not automatically export new Excel or CSV result files.

## Input fields and filtering

The program reads worksheet columns by position, so keep the input layout consistent:

| Excel column | Position | Field used by the code |
|---|---:|---|
| K | 11 | Precomputed date of loss |
| O | 15 | Precomputed reporting / intimation date |
| S | 19 | `RESERVE` amount |

Amounts are converted to numbers after removing supported currency text and thousands separators. Dates must be Excel datetime values with years between 2018 and 2026. Records are excluded when a required date or amount is invalid, or when reporting precedes the loss.

Triangle construction then restricts loss months to January 2024–December 2025 and reporting months to December 2025 or earlier. The printed cleaned-record count is **before** these period restrictions. The current script does not remove duplicate claim records.

## Methodology

### Reporting delay

The implementation follows the completed-month convention of Excel's `DATEDIF(..., "m")`:

```text
delay = 12 × (report year − loss year) + (report month − loss month)
subtract 1 when report day < loss day
```

For example, a loss on 30 September reported on 3 October has zero completed elapsed months. This differs from a calendar-month lag of one. The convention is preserved here to study the source workbook; its consistency with the monthly valuation diagonal requires review before using the model for reserve selection.

### Triangles and development factors

Incremental amounts are summed within each loss-month / delay cell and accumulated across development periods. Future cumulative cells beyond the valuation diagonal are masked.

For development age $j$, the volume-weighted factor is:

$$
f_j = \frac{\sum_i C_{i,j+1}}{\sum_i C_{i,j}}
$$

Only origins with both cumulative observations available enter each factor. The current code sets the factor to 1 when its denominator is zero. This is a fallback assumption, not evidence that development has finished.

Future cumulative amounts are projected by multiplying the latest observed amount by the remaining development factors. No additional development beyond month 23 is assumed: the tail factor is effectively 1.

### Reserve indication

For each loss month:

$$
\text{Indicated reserve} = \text{Projected ultimate} - \text{Latest observed cumulative amount}
$$

The program labels this difference `IBNR`. Its actuarial interpretation depends on what the source `RESERVE` field represents. A reporting-delay triangle built from current per-claim amounts does not reconstruct historical payments or changes in case outstanding on already reported claims.

## Reproduced example results

These are deterministic outputs from the stated inputs and assumptions, **not validated reserve selections**.

| Configuration | Latest observed amount | Projected ultimate | Indicated IBNR |
|---|---:|---:|---:|
| `data IBNR.xlsx` / `Data` | 20,743,328.56 | 26,584,371.14 | **5,841,042.58** |
| `data (4).xlsx` / `Sheet1` | 20,739,593.56 | 26,607,101.69 | **5,867,508.13** |

The configurations produce different results because their underlying worksheet date values differ. Use the same workbook and worksheet when comparing runs. The notebook's saved output corresponds to the second configuration. The existing print statements use the label `ZMW`; confirm the source currency before interpreting that label.

## Model scope and limitations

- **Date accuracy:** precomputed Excel date columns are inputs, not independently verified dates. Plausibility checks do not repair incorrect original records.
- **Data completeness:** the reporting history and excluded amounts need reconciliation before the result is used for a reserve decision.
- **Duplicates:** repeated claim records are not currently resolved by the calculation.
- **Amount basis:** confirm whether `RESERVE` contains paid amounts, outstanding case reserves or total reported claim cost.
- **Development assumptions:** sparse late observations, the zero-denominator fallback and the tail assumption can materially affect the estimate.
- **Uncertainty:** the current implementation is deterministic and does not calculate a prediction interval, Mack standard error or bootstrap distribution.

Agreement with an Excel reference demonstrates reproducibility of a calculation; it does not establish that the resulting reserve is adequate. The project is an educational implementation whose reserve assumptions and data require further validation.

## Further development

Useful extensions include a claim-level exclusion audit, verified date corrections, explicit duplicate handling, configurable reporting conventions, factor sensitivity analysis and automated result exports.

## Author

**Tapiwa Matariranwa**  
Actuarial Science graduate, University of Zimbabwe  
[GitHub profile](https://github.com/Matariranwa)
