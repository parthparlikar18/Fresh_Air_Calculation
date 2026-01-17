# Fresh_Air_Calculation
A python based calculation tool for creating input sheet for heat-load &amp; cooling load calucaltion of buildings. The features of this tool are follows:
1. Fresh air requirement in building/room can be calculated based on pressurization requirement, Air change per hour(ACPH), ASHRAE 62.1, Local standard(flow rate per area or flow rate per person)
2. The input requirement for heat load calculation is furnished in an excel file.
3. Calculation of roof, false ceiling and flooring area is performed based on coefficients which are attributes of the dimesnion of the room.
4. a directory of door and windows can be built to calculate leakage through them and infilteration.

## Usage

### Standalone Python Script
Run the standalone script:
```bash
python3 fresh_air_calculation.py
```

The script will automatically look for `Ashrae_62.1.xlsx` in the same directory. If not found, you will be prompted to enter the path.

### Jupyter Notebook
Alternatively, you can use the Jupyter notebook `Fresh Air Calculation.ipynb`.

**Note**: If using the notebook, you need to change the path of the ASHRAE file in the code before executing.

## Requirements
- Python 3.x
- numpy
- pandas
- xlsxwriter
- openpyxl (for reading Excel files)

Install dependencies:
```bash
pip install numpy pandas xlsxwriter openpyxl
```

This file will be developed further for HVAC system sizing..
