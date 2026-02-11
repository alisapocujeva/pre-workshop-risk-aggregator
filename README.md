## Pre-Workshop Risk Aggregator

This tool automates the creation of a **Draft Risk Register** from client questionnaires
using Azure OpenAI and an Excel risk register template.

### Folder Layout (expected)

- `Questionaires/` – contains client questionnaires (`.xlsx` and/or `.docx`)
- `template.xlsx` – master Excel risk register template
- `Draft_Risk_Register.xlsx` – output file (created by the tool)

### Dependencies

Install Python dependencies:

```bash
pip install -r requirements.txt
```

### Environment Variables

Create a `.env` file in this folder with:

```bash
AZURE_OPENAI_API_KEY=YOUR_API_KEY
AZURE_OPENAI_ENDPOINT=YOUR_ENDPOINT_URL
AZURE_OPENAI_DEPLOYMENT_NAME=YOUR_GPT4O_DEPLOYMENT_NAME
```

### How It Works

1. **Data Ingestion**
   - Reads all `.xlsx` and `.docx` files in `Questionaires/`.
   - For Excel: reads the first sheet and concatenates non-empty cells row by row.
   - For Word: concatenates non-empty paragraphs.
   - Keeps track of which text came from which file.

2. **AI Processing**
   - Sends consolidated text (structured by file) to Azure OpenAI (`gpt-4o` deployment).
   - Asks the model (via system instructions) to:
     - Extract distinct risks.
     - Merge duplicates.
     - Categorize them using your specified matrix.
   - Receives JSON of risks with:
     - `Category`, `Risk Name`, `Description`, `Cause`, `Source_Files`.

3. **Excel Generation**
   - Loads `template.xlsx` with `openpyxl`.
   - Targets a sheet named `Risk register` or `Risikoregister` (falls back to active sheet).
   - Detects header row and the first data row.
   - Detects formula columns on the first data row (cells starting with `=`).
   - For each AI-generated risk:
     - Appends a row.
     - Fills `ID`, `Category`, `Risk Name`, `Description`, `Cause`.
     - Fills a Mitigation/Source column with `Source files: file1; file2; ...`.
     - Copies formulas from the base data row and translates them to the new row.
   - Leaves input columns (e.g. Likelihood/Impact) blank for workshop use.

### Running the Tool

From this folder:

```bash
python main.py
```

On success, you will see a message with the full path to the generated
`Draft_Risk_Register.xlsx`.


