# SaaS-Cohort-Forecasting-Engine
Fully automated SaaS financial engine built with Excel and VBA. Features dynamic cohort decay logic, MRR forecasting, and a complete 3-statement scenario generator to project unit economics, CAC, and cash runway. Demonstrates advanced financial architecture, data automation, and scalable FP&amp;A modeling for high-growth B2B tech companies.

## 📊 Executive Dashboard
The UI is designed for clean, low-cognitive-load scenario testing. It isolates core SaaS KPIs (Runway, NTM ARR, LTV:CAC, CAC Payback) and features a dynamic toggle to visualize cash flow disconnects and MRR movements.

<img width="1920" height="887" alt="Dashboard" src="https://github.com/user-attachments/assets/65d346eb-105c-46dd-a0c8-c9760bd1857c" />

## ⚙️ The Engine: Dynamic Cohorts & Deferred Revenue
Unlike standard straight-line churn models, this engine utilizes a VBA-powered matrix to calculate complex cohort survival. Rather than acting as a "black box" that outputs hardcoded numbers, the VBA script programmatically maps and injects live, auditable formulas across the matrix.

Furthermore, the engine bridges the gap between GAAP revenue and cash flow by utilizing modulo arithmetic to automatically schedule upfront billing events (e.g., Annual vs. Monthly contracts), perfectly syncing the MRR waterfall with the deferred revenue schedule on the Balance Sheet.

<img width="1920" height="965" alt="image" src="https://github.com/user-attachments/assets/7b327c66-03d8-45c3-ae5e-f59b1a2ce81e" />

### Under the Hood: VBA Architecture
Instead of relying on volatile, massive arrays of manual Excel formulas, the cohort math is executed via a clean VBA loop that processes the variables and prints hardcoded curves to a staging sheet.

```vba
' Core Engine: Dynamically writes cascading cohort formulas across a 2D matrix
For c = 1 To forecast_months ' Iterates through Cohort Vintages
    mrr_row = mrr_anchor.Row + c
    bill_row = bill_anchor.Row + c
        
    For m = 1 To forecast_months ' Iterates through the Forecast Timeline
        If m > c Then
            ' 1. MRR Logic: Injects auditable formulas linking Churn and Expansion
            prev_mrr_addr = wsOutput.Cells(mrr_row, m + 1).Address(False, False)
            chrn_cell_addr = "'" & wsChurn.Name & "'!" & wsChurn.Cells(churn_row, m + 2).Address(False, False)
                
            wsOutput.Cells(mrr_row, m + 2).Formula = "=" & prev_mrr_addr & " - " & chrn_cell_addr & " + (" & prev_mrr_addr & " * expansion_rate)"
        End If
            
        ' 2. Deferred Revenue Logic: Cash vs. Recognized Revenue
        If m >= c Then
            active_months = m - c
            mrr_cell_addr = wsOutput.Cells(mrr_row, m + 2).Address(False, False)
                
            ' Uses Modulo arithmetic to evaluate upfront billing frequency (e.g., Annual contracts)
            If active_months Mod billing_months = 0 Then
                wsBillings.Cells(bill_row, m + 2).Formula = "='" & wsOutput.Name & "'!" & mrr_cell_addr & " * billing_months"
            Else
                wsBillings.Cells(bill_row, m + 2).Value = 0
            End If
        End If
    Next m
Next c
```

#### 🎛️ Centralized Assumptions
All operational levers (CAC, OPEX, Expansion Rates, Funding) are isolated on a single control panel, ensuring the model's outputs are strictly separated from its inputs for clean auditing.

<img width="559" height="887" alt="image" src="https://github.com/user-attachments/assets/8f61eea1-9a5e-417b-92c7-2065dd6c3441" />

##### 🏛️ 3-Statement Integration
The cohort engine flows directly into a fully integrated Income Statement, Balance Sheet, and Cash Flow Statement, accurately modeling deferred revenue schedules and zero-balance checks.

<img width="1920" height="887" alt="image" src="https://github.com/user-attachments/assets/21da7eea-c59f-4a4d-876a-08a9aef31c67" />

###### 📥 How to Run the Model
1. **Download the File:** Click on `SaaS_Forecast_Model.xlsm` in the file list above, then click the **Download icon** (or the **View raw** button) to save it to your computer.
2. **Enable Macros:** Open the file in desktop Excel and click "Enable Content" or "Enable Macros" when prompted so the VBA engine can run.
3. **Test the Engine:** Adjust the blue inputs on the `Assumptions` tab and click **Run Forecast** to watch the cohort matrices rebuild dynamically.
4. **Toggle Audit Mode** Click Enable Audit Mode to explore formulas, hidden tabs, and protected cells.
