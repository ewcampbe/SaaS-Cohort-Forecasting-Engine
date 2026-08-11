Sub generate_cohort_model()

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    Dim wsDashboard As Worksheet
    Dim wsInput As Worksheet
    Dim wsOutput As Worksheet
    Dim wsBillings As Worksheet
    Dim wsLogos As Worksheet
    Dim wsChurn As Worksheet
    Dim wsStaging As Worksheet
    Dim wsFin As Worksheet
    
    Set wsDashboard = ThisWorkbook.Sheets("Dashboard")
    Set wsInput = ThisWorkbook.Sheets("Assumptions")
    Set wsOutput = ThisWorkbook.Sheets("Cohort MRR")
    Set wsBillings = ThisWorkbook.Sheets("Cohort Billings")
    Set wsLogos = ThisWorkbook.Sheets("Cohort Logos")
    Set wsChurn = ThisWorkbook.Sheets("Cohort Churn")
    Set wsStaging = ThisWorkbook.Sheets("Staging")
    Set wsFin = ThisWorkbook.Sheets("Financial Statements")
    
    wsDashboard.Unprotect
    wsInput.Unprotect
    wsOutput.Unprotect
    wsBillings.Unprotect
    wsLogos.Unprotect
    wsChurn.Unprotect
    wsStaging.Unprotect
    wsFin.Unprotect
    
    Dim pic_top As Double
    Dim pic_left As Double
    Dim pic_width As Double
    Dim pic_height As Double
    
    On Error Resume Next
    pic_top = wsDashboard.Shapes("dash_chrt").Top
    pic_left = wsDashboard.Shapes("dash_chrt").Left
    pic_width = wsDashboard.Shapes("dash_chrt").Width
    pic_height = wsDashboard.Shapes("dash_chrt").Height
    wsDashboard.Shapes("dash_chrt").Delete
    On Error GoTo 0

    '\\\BUILD DYNAMIC ROWS AND COLUMNS///


    
    Dim forecast_months As Integer
    Dim start_date As Date
    Dim starting_customers As Double
    Dim new_customers As Double
    Dim start_mrr As Double
    Dim churn_initial As Double
    Dim churn_decay As Double
    Dim churn_floor As Double
    Dim expansion_rate As Double
    Dim billing_months As Integer
    Dim cust_anchor As Range
    Dim bill_anchor As Range
    Dim logo_anchor As Range
    Dim churn_anchor As Range
    Dim total_mrr_chrt As Range
    Dim new_mrr_chrt As Range
    Dim cash_rev_chrt As Range
    Dim cohort_chrt As Range
        
    Dim c As Integer
    Dim m As Integer
    
    Set cust_anchor = wsLogos.Range("cust_anchor")
    Set mrr_anchor = wsOutput.Range("mrr_anchor")
    Set bill_anchor = wsBillings.Range("bill_anchor")
    Set logo_anchor = wsLogos.Range("logo_anchor")
    Set churn_prof_anchor = wsLogos.Range("churn_prof_anchor")
    Set churn_anchor = wsChurn.Range("churn_anchor")
    Set total_mrr_chrt = wsStaging.Range("total_mrr_chrt")
    Set new_mrr_chrt = wsStaging.Range("new_mrr_chrt")
    Set cash_rev_chrt = wsStaging.Range("cash_rev_chrt")
    Set cohort_chrt = wsStaging.Range("cohort_chrt")
    
    forecast_months = wsInput.Range("forecast_months").Value
    start_date = wsInput.Range("model_start_date").Value
    starting_customers = wsInput.Range("starting_customers").Value
    new_customers = wsInput.Range("new_customers_per_month").Value
    start_mrr = wsInput.Range("start_mrr").Value
    churn_initial = wsInput.Range("churn_initial").Value
    churn_decay = wsInput.Range("churn_decay").Value
    churn_floor = wsInput.Range("churn_floor").Value
    expansion_rate = wsInput.Range("expansion_rate").Value
    billing_months = wsInput.Range("billing_months").Value
    
    wsOutput.Range(wsOutput.Cells(1, 3), wsOutput.Cells(1000, 500)).Clear
    wsBillings.Range(wsBillings.Cells(1, 3), wsBillings.Cells(1000, 500)).Clear
    wsLogos.Range(wsLogos.Cells(1, 3), wsLogos.Cells(1000, 500)).Clear
    wsChurn.Range(wsChurn.Cells(1, 3), wsChurn.Cells(1000, 500)).Clear
    
    For m = 1 To forecast_months
        
        wsOutput.Cells(1, m + 2).Value = m
        wsOutput.Cells(2, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsOutput.Cells(2, m + 2).NumberFormat = "mmm-yy"
        wsOutput.Cells(mrr_anchor.Row + m, 1).Value = DateAdd("m", m - 1, start_date)
        wsOutput.Cells(mrr_anchor.Row + m, 1).NumberFormat = "mmm-yy"
        
        wsBillings.Cells(1, m + 2).Value = m
        wsBillings.Cells(2, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsBillings.Cells(2, m + 2).NumberFormat = "mmm-yy"
        wsBillings.Cells(bill_anchor.Row + m, 1).Value = DateAdd("m", m - 1, start_date)
        wsBillings.Cells(bill_anchor.Row + m, 1).NumberFormat = "mmm-yy"
        
        wsLogos.Cells(1, m + 2).Value = m
        wsLogos.Cells(2, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsLogos.Cells(2, m + 2).NumberFormat = "mmm-yy"
        wsLogos.Cells(logo_anchor.Row + m, 1).Value = DateAdd("m", m - 1, start_date)
        wsLogos.Cells(logo_anchor.Row + m, 1).NumberFormat = "mmm-yy"
        
        wsChurn.Cells(1, m + 2).Value = m
        wsChurn.Cells(2, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsChurn.Cells(2, m + 2).NumberFormat = "mmm-yy"
        wsChurn.Cells(churn_anchor.Row + m, 1).Value = DateAdd("m", m - 1, start_date)
        wsChurn.Cells(churn_anchor.Row + m, 1).NumberFormat = "mmm-yy"
        
    Next m
    
    wsOutput.Cells(mrr_anchor.Row, 1).Value = "Cohort Vintage"
    wsOutput.Cells(mrr_anchor.Row, 2) = "Starting MRR"
    wsOutput.Rows(mrr_anchor.Row).Font.Bold = True
    wsOutput.Rows(2).Font.Bold = True
    
    wsBillings.Cells(bill_anchor.Row, 1).Value = "Cohort Vintage"
    wsBillings.Cells(bill_anchor.Row, 2) = "First Invoice"
    wsBillings.Rows(2).Font.Bold = True
    wsBillings.Rows(bill_anchor.Row).Font.Bold = True
    
    wsLogos.Cells(logo_anchor.Row, 1).Value = "Cohort Vintage"
    wsLogos.Cells(logo_anchor.Row, 2).Value = "Starting Vintage"
    wsLogos.Rows(logo_anchor.Row).Font.Bold = True
    wsLogos.Rows(2).Font.Bold = True
    
    wsChurn.Cells(churn_anchor.Row, 1).Value = "Cohort Vintage"
    wsChurn.Rows(churn_anchor.Row).Font.Bold = True
    wsChurn.Rows(2).Font.Bold = True
    
    '\\\DYNAMIC CHURN PROFILE///
    
    Dim churn_profile_row As Long
    churn_profile_row = churn_prof_anchor.Row
    
    wsLogos.Cells(churn_profile_row, 1).Value = "Dynamic Churn Profile"
    wsLogos.Cells(churn_profile_row, 1).Font.Bold = True
    
    wsLogos.Cells(churn_profile_row, 3).Formula = "=IF(AND(C$1>0, MOD(C$1, billing_months) = 0), MAX(churn_initial * (1 - churn_decay)^((C$1 / billing_months) - 1), churn_floor), 0)"
    wsLogos.Range(wsLogos.Cells(churn_profile_row, 3), wsLogos.Cells(churn_profile_row, forecast_months + 2)).FillRight
    wsLogos.Range(wsLogos.Cells(churn_profile_row, 3), wsLogos.Cells(churn_profile_row, forecast_months + 2)).NumberFormat = "0.0%"
    wsLogos.Range(wsLogos.Cells(churn_profile_row, 3), wsLogos.Cells(churn_profile_row, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    
    '\\\CUSTOMER COUNT MATRIX///
    
    wsLogos.Cells(3, 1).Value = "Total Active Logos"
    wsLogos.Cells(3, 2).Font.Bold = True
    wsLogos.Cells(3, 3).Formula = "=SUM(" & wsLogos.Cells(logo_anchor.Row + 1, 3).Address(False, False) & ":" & wsLogos.Cells(logo_anchor.Row + forecast_months, 3).Address(False, False) & ")"
    wsLogos.Range(wsLogos.Cells(3, 3), wsLogos.Cells(3, forecast_months + 2)).FillRight
    wsLogos.Range(wsLogos.Cells(3, 3), wsLogos.Cells(3, forecast_months + 2)).NumberFormat = "#,##0"
    
    wsLogos.Cells(cust_anchor.Row + 3, 2).Formula = "= starting_customers"
    wsLogos.Cells(cust_anchor.Row, 3).Formula = "=" & wsLogos.Cells(cust_anchor.Row + 3, 2).Address(False, False)
    wsLogos.Cells(cust_anchor.Row + 1, 3).Formula = "=new_customers_per_month"
    wsLogos.Cells(cust_anchor.Row + 3, 3).Formula = "=" & wsLogos.Cells(3, 3).Address(True, False)
    wsLogos.Cells(cust_anchor.Row + 2, 3).Formula = "=MAX(0, " & wsLogos.Cells(cust_anchor.Row, 3).Address(False, False) & "+" & wsLogos.Cells(cust_anchor.Row + 1, 3).Address(False, False) & "-" & wsLogos.Cells(cust_anchor.Row + 3, 3).Address(False, False) & ")"
    
    wsLogos.Range(wsLogos.Cells(cust_anchor.Row, 3), wsLogos.Cells(cust_anchor.Row + 3, 3)).Resize(, forecast_months).FillRight
    wsLogos.Range(wsLogos.Cells(cust_anchor.Row - 1, 3), wsLogos.Cells(cust_anchor.Row - 1, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsLogos.Range(wsLogos.Cells(cust_anchor.Row + 1, 3), wsLogos.Cells(cust_anchor.Row + 1, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsLogos.Range(wsLogos.Cells(logo_anchor.Row + 1, 2), wsLogos.Cells(logo_anchor.Row + forecast_months, 2)).Font.Color = RGB(0, 100, 0)
    wsLogos.Range(wsLogos.Cells(cust_anchor.Row, 3), wsLogos.Cells(cust_anchor.Row + 3, forecast_months + 2)).NumberFormat = "#,##0"
    
    '\\\MATRIXES///
    
    Dim mrr_row As Long
    Dim bill_row As Long
    Dim prev_mrr_addr As String
    Dim mrr_cell_addr As String
    Dim logo_row As Long
    Dim prev_logo_addr As String
    Dim cohort_age As Integer
    Dim dynamic_churn_addr As String
    Dim churn_row As Long
    Dim chrn_cell_addr As String
    
    For c = 1 To forecast_months
        mrr_row = mrr_anchor.Row + c
        bill_row = bill_anchor.Row + c
        logo_row = logo_anchor.Row + c
        churn_row = churn_anchor.Row + c
        
        If c = 1 Then
            wsOutput.Cells(mrr_row, 2).Formula = "=(starting_customers + new_customers_per_month) * start_mrr"
            wsLogos.Cells(logo_row, 2).Formula = "=starting_customers + new_customers_per_month"
            wsChurn.Cells(churn_row, 2).Value = 0
        Else
            wsOutput.Cells(mrr_row, 2).Formula = "=new_customers_per_month * start_mrr"
            wsLogos.Cells(logo_row, 2).Formula = "=new_customers_per_month"
            wsChurn.Cells(churn_row, 2).Value = 0
        End If
        
        wsBillings.Cells(bill_row, 2).Formula = "='" & wsOutput.Name & "'!" & wsOutput.Cells(mrr_row, 2).Address(False, False) & " * billing_months"
        
        For m = 1 To forecast_months
        
            If m = c Then
                wsOutput.Cells(mrr_row, m + 2).Formula = "=" & wsOutput.Cells(mrr_row, 2).Address(False, False)
                wsLogos.Cells(logo_row, m + 2).Formula = "=" & wsLogos.Cells(logo_row, 2).Address(False, False)
            ElseIf m > c Then
                prev_mrr_addr = wsOutput.Cells(mrr_row, m + 1).Address(False, False)
                chrn_cell_addr = "'" & wsChurn.Name & "'!" & wsChurn.Cells(churn_row, m + 2).Address(False, False)
                
                cohort_age = m - c + 1
                dynamic_churn_addr = "'" & wsLogos.Name & "'!" & wsLogos.Cells(churn_profile_row, cohort_age + 2).Address(True, False)
                wsOutput.Cells(mrr_row, m + 2).Formula = "=" & prev_mrr_addr & " - " & chrn_cell_addr & " + (" & prev_mrr_addr & " * expansion_rate)"
                
                prev_logo_addr = wsLogos.Cells(logo_row, m + 1).Address(False, False)
                cohort_age = m - c + 1
                dynamic_churn_addr = wsLogos.Cells(churn_profile_row, cohort_age + 2).Address(True, False)
                wsLogos.Cells(logo_row, m + 2).Formula = "=" & prev_logo_addr & " * (1 - " & dynamic_churn_addr & ")"
            End If
            
            '\\\BILLINGS MATRIX///
            
            If m >= c Then
                Dim active_months As Integer
                active_months = m - c
                
                mrr_cell_addr = wsOutput.Cells(mrr_row, m + 2).Address(False, False)
                
                If active_months Mod billing_months = 0 Then
                    wsBillings.Cells(bill_row, m + 2).Formula = "='" & wsOutput.Name & "'!" & mrr_cell_addr & " * billing_months"
                Else
                    wsBillings.Cells(bill_row, m + 2).Value = 0
                End If
            End If
            
            '\\\CHURN MATRIX///
            
            If m = c Then
                wsChurn.Cells(churn_row, m + 2).Value = 0
            ElseIf m > c Then
                Dim chrn_prev_logo As String
                Dim chrn_curr_logo As String
                Dim chrn_prev_mrr As String
                
                chrn_prev_logo = "'" & wsLogos.Name & "'!" & wsLogos.Cells(logo_row, m + 1).Address(False, False)
                chrn_curr_logo = "'" & wsLogos.Name & "'!" & wsLogos.Cells(logo_row, m + 2).Address(False, False)
                chrn_prev_mrr = "'" & wsOutput.Name & "'!" & wsOutput.Cells(mrr_row, m + 1).Address(False, False)
                
                wsChurn.Cells(churn_row, m + 2).Formula = "=IFERROR((" & chrn_prev_logo & " - " & chrn_curr_logo & ") * (" & chrn_prev_mrr & " / " & chrn_prev_logo & "), 0)"
            End If
            
        Next m
        
    Next c
    
    wsOutput.Range(wsOutput.Cells(mrr_anchor.Row + 1, 2), wsOutput.Cells(mrr_anchor.Row + 1, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    wsBillings.Range(wsBillings.Cells(bill_anchor.Row + 1, 2), wsBillings.Cells(bill_anchor.Row + 1, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    wsLogos.Range(wsLogos.Cells(logo_anchor.Row + 1, 2), wsLogos.Cells(logo_anchor.Row + forecast_months, forecast_months + 2)).NumberFormat = "#,##0"
    wsChurn.Range(wsChurn.Cells(churn_anchor.Row + 1, 2), wsChurn.Cells(churn_anchor.Row + 1, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    
    If forecast_months > 1 Then
        wsOutput.Range(wsOutput.Cells(mrr_anchor.Row + 2, 2), wsOutput.Cells(mrr_anchor.Row + forecast_months, forecast_months + 2)).NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
        wsBillings.Range(wsBillings.Cells(bill_anchor.Row + 2, 2), wsBillings.Cells(bill_anchor.Row + forecast_months, forecast_months + 2)).NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
        wsChurn.Range(wsChurn.Cells(churn_anchor.Row + 2, 2), wsChurn.Cells(churn_anchor.Row + forecast_months, forecast_months + 2)).NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
    End If
    
    '\\\TOTAL MRR ROW///
    
    wsOutput.Cells(3, 1).Value = "Total MRR"
    wsOutput.Cells(3, 1).Font.Bold = True
    
    Dim first_mrr_row As Long
    Dim last_mrr_row As Long
    first_mrr_row = mrr_anchor.Row + 1
    last_mrr_row = mrr_anchor.Row + forecast_months
    
    wsOutput.Cells(3, 3).Formula = "=SUM(" & wsOutput.Cells(first_mrr_row, 3).Address(False, False) & ":" & wsOutput.Cells(last_mrr_row, 3).Address(False, False) & ")"
    wsOutput.Range(wsOutput.Cells(3, 3), wsOutput.Cells(3, forecast_months + 2)).FillRight
    wsOutput.Range(wsOutput.Cells(3, 3), wsOutput.Cells(3, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

    '\\\TOTAL BILLINGS ROW///
    
    wsBillings.Cells(3, 1).Value = "Total Billings"
    wsBillings.Cells(3, 1).Font.Bold = True
    
    Dim first_bill_row As Long
    Dim last_bill_row As Long
    first_bill_row = bill_anchor.Row + 1
    last_bill_row = bill_anchor.Row + forecast_months
    
    wsBillings.Cells(3, 3).Formula = "=SUM(" & wsBillings.Cells(first_bill_row, 3).Address(False, False) & ":" & wsBillings.Cells(last_bill_row, 3).Address(False, False) & ")"
    wsBillings.Range(wsBillings.Cells(3, 3), wsBillings.Cells(3, forecast_months + 2)).FillRight
    wsBillings.Range(wsBillings.Cells(3, 3), wsBillings.Cells(3, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    
    '\\\TOTAL CHURN ROW///
    
    wsChurn.Cells(3, 1).Value = "Total Churn"
    wsChurn.Cells(3, 1).Font.Bold = True
    
    Dim first_churn_row As Long
    Dim last_churn_row As Long
    first_churn_row = churn_anchor.Row + 1
    last_churn_row = churn_anchor.Row + forecast_months
 
    wsChurn.Cells(3, 3).Formula = "=SUM(" & wsChurn.Cells(first_churn_row, 3).Address(False, False) & ":" & wsChurn.Cells(last_churn_row, 3).Address(False, False) & ")"
    wsChurn.Range(wsChurn.Cells(3, 3), wsChurn.Cells(3, forecast_months + 2)).FillRight
    wsChurn.Range(wsChurn.Cells(3, 3), wsChurn.Cells(3, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"

    wsOutput.Range(wsOutput.Cells(mrr_anchor.Row + 1, 2), wsOutput.Cells(mrr_anchor.Row + forecast_months, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsBillings.Range(wsBillings.Cells(bill_anchor.Row + 1, 2), wsBillings.Cells(bill_anchor.Row + forecast_months, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsChurn.Range(wsChurn.Cells(churn_anchor.Row + 1, 3), wsChurn.Cells(churn_anchor.Row + forecast_months, forecast_months + 2)).Font.Color = RGB(0, 100, 0)

    '\\\FINANCIAL STATEMENT ROLLUP///
    
    Dim anchor As Range
    Set fin_anchor = wsFin.Range("fin_anchor")

    Dim dr_anchor As Range
    Set dr_anchor = wsFin.Range("dr_anchor")

    Dim is_anchor As Range
    Set is_anchor = wsFin.Range("is_anchor")

    Dim bs_anchor As Range
    Set bs_anchor = wsFin.Range("bs_anchor")

    Dim cf_anchor As Range
    Set cf_anchor = wsFin.Range("cf_anchor")

    wsFin.Range(wsFin.Cells(1, fin_anchor.Column + 3), wsFin.Cells(100, 500)).Clear
    wsFin.Cells(1, fin_anchor.Column + 1).Resize(2, 2).ClearContents
    
    wsFin.Cells(1, fin_anchor.Column + 1).Value = 0
    wsFin.Cells(2, fin_anchor.Column + 1).Value = DateAdd("m", -1, start_date)
    wsFin.Range(wsFin.Cells(2, fin_anchor.Column + 1), wsFin.Cells(2, fin_anchor.Column + forecast_months + 2)).NumberFormat = "mmm-yy"
    wsFin.Rows(2).Font.Bold = True
    
    For m = 1 To forecast_months
        wsFin.Cells(1, fin_anchor.Column + m + 1).Value = m
        wsFin.Cells(2, fin_anchor.Column + m + 1).Value = DateAdd("m", m - 1, start_date)
    Next m
    
    wsFin.Range(fin_anchor.Offset(0, 2), dr_anchor.Offset(5, 2)).Resize(, forecast_months).FillRight
    wsFin.Range(is_anchor.Offset(1, 2), is_anchor.Offset(25, 2)).Resize(, forecast_months).FillRight
    wsFin.Range(bs_anchor.Offset(1, 2), bs_anchor.Offset(25, 2)).Resize(, forecast_months).FillRight
    wsFin.Range(cf_anchor.Offset(1, 2), cf_anchor.Offset(25, 2)).Resize(, forecast_months).FillRight
    
    '\\\DASHBOARD STAGING TABLES///
    
    Dim stage_mrr As Range
    Dim stage_cash As Range
    Dim stage_cohort As Range
    Set stage_mrr = wsStaging.Range("stage_mrr_anchor")
    Set stage_cash = wsStaging.Range("stage_cash_anchor")
    Set stage_cohort = wsStaging.Range("stage_cohort_anchor")
    
    wsStaging.Range(wsStaging.Cells(1, 2), wsStaging.Cells(1000, 500)).Clear
    
    wsStaging.Cells(stage_mrr.Row, 2).Value = "MRR Bridge"
    wsStaging.Cells(stage_mrr.Row, 2).Font.Bold = True
    wsStaging.Cells(stage_mrr.Row + 1, 2).Value = "Beg MRR"
    wsStaging.Cells(stage_mrr.Row + 2, 2).Value = "New MRR"
    wsStaging.Cells(stage_mrr.Row + 3, 2).Value = "Expansion MRR"
    wsStaging.Cells(stage_mrr.Row + 4, 2).Value = "Churned MRR"
    wsStaging.Cells(stage_mrr.Row + 5, 2).Value = "End MRR"
    
    wsStaging.Cells(stage_cash.Row, 2).Value = "Cash vs Revenue"
    wsStaging.Cells(stage_cash.Row, 2).Font.Bold = True
    wsStaging.Cells(stage_cash.Row + 1, 2).Value = "Recognized Revenue"
    wsStaging.Cells(stage_cash.Row + 2, 2).Value = "Total Billings (Cash)"
    
    wsStaging.Cells(stage_cohort.Row, 2).Value = "Cohort Survival"
    wsStaging.Cells(stage_cohort.Row, 2).Font.Bold = True
    wsStaging.Cells(stage_cohort.Row + 1, 2).Value = "Active %"
    wsStaging.Cells(stage_cohort.Row + 2, 2).Value = "Net Revenue %"
    
    Dim end_addr As String
    Dim beg_addr As String
    Dim new_addr As String
    Dim churn_addr As String

    For m = 1 To forecast_months
    
        wsStaging.Cells(stage_mrr.Row, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsStaging.Cells(stage_mrr.Row, m + 2).NumberFormat = "mmm-yy"
        
        wsStaging.Cells(stage_cash.Row, m + 2).Value = DateAdd("m", m - 1, start_date)
        wsStaging.Cells(stage_cash.Row, m + 2).NumberFormat = "mmm-yy"
               
        wsStaging.Cells(stage_mrr.Row + 5, m + 2).Formula = "='" & wsOutput.Name & "'!" & wsOutput.Cells(3, m + 2).Address(False, False)
        
        If m = 1 Then
            wsStaging.Cells(stage_mrr.Row + 1, m + 2).Formula = "=starting_customers * start_mrr"
        Else
            wsStaging.Cells(stage_mrr.Row + 1, m + 2).Formula = "='" & wsOutput.Name & "'!" & wsOutput.Cells(3, m + 1).Address(False, False)
        End If
        
        wsStaging.Cells(stage_mrr.Row + 2, m + 2).Formula = "=new_customers_per_month * start_mrr"
        wsStaging.Cells(stage_mrr.Row + 4, m + 2).Formula = "=-'" & wsChurn.Name & "'!" & wsChurn.Cells(3, m + 2).Address(False, False)
        
        end_addr = wsStaging.Cells(stage_mrr.Row + 5, m + 2).Address(False, False)
        beg_addr = wsStaging.Cells(stage_mrr.Row + 1, m + 2).Address(False, False)
        new_addr = wsStaging.Cells(stage_mrr.Row + 2, m + 2).Address(False, False)
        churn_addr = wsStaging.Cells(stage_mrr.Row + 4, m + 2).Address(False, False)
        
        wsStaging.Cells(stage_mrr.Row + 3, m + 2).Formula = "=" & beg_addr & " * expansion_rate"
        
        wsStaging.Cells(stage_cash.Row + 1, m + 2).Formula = "=" & end_addr
        wsStaging.Cells(stage_cash.Row + 2, m + 2).Formula = "='" & wsBillings.Name & "'!" & wsBillings.Cells(3, m + 2).Address(False, False)
                
    Next m
    
    wsStaging.Cells(stage_cohort.Row, 3).Value = 0
    wsStaging.Cells(stage_cohort.Row + 1, 3).Formula = "=1"
    wsStaging.Cells(stage_cohort.Row + 2, 3).Formula = "=1"
    
    Dim max_months As Integer
    max_months = 120
    Dim surv_addr As String
    Dim calc_churn As String
    Dim active_addr As String
    
    For m = 1 To max_months
        wsStaging.Cells(stage_cohort.Row, m + 3).Value = m / 12
        surv_addr = wsStaging.Cells(stage_cohort.Row + 1, m + 2).Address(False, False)
        calc_churn = "IF(MOD(" & m & ", billing_months) = 0, MAX(churn_initial * (1 - churn_decay)^((" & m & " / billing_months) - 1), churn_floor), 0)"
        wsStaging.Cells(stage_cohort.Row + 1, m + 3).Formula = "=" & surv_addr & " * (1 - " & calc_churn & ")"
        active_addr = wsStaging.Cells(stage_cohort.Row + 1, m + 3).Address(False, False)
        wsStaging.Cells(stage_cohort.Row + 2, m + 3).Formula = "=" & active_addr & " * (1 + expansion_rate)^" & m
    Next m
    
    wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 1, 3), wsStaging.Cells(stage_mrr.Row + 1, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 2, 3), wsStaging.Cells(stage_mrr.Row + 4, forecast_months + 2)).NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
    wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 5, 3), wsStaging.Cells(stage_mrr.Row + 5, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    
    wsStaging.Range(wsStaging.Cells(stage_cash.Row + 1, 3), wsStaging.Cells(stage_cash.Row + 1, forecast_months + 2)).NumberFormat = "_($* #,##0_);_($* (#,##0);_($* ""-""??_);_(@_)"
    wsStaging.Range(wsStaging.Cells(stage_cash.Row + 2, 3), wsStaging.Cells(stage_cash.Row + 2, forecast_months + 2)).NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
    
    wsStaging.Range(wsStaging.Cells(stage_cohort.Row + 1, 3), wsStaging.Cells(stage_cohort.Row + 1, max_months + 3)).NumberFormat = "0.0%"
    wsStaging.Range(wsStaging.Cells(stage_cohort.Row + 2, 3), wsStaging.Cells(stage_cohort.Row + 2, max_months + 3)).NumberFormat = "0.0%"
    
    wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 1, 3), wsStaging.Cells(stage_mrr.Row + 5, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsStaging.Range(wsStaging.Cells(stage_cash.Row + 1, 3), wsStaging.Cells(stage_cash.Row + 2, forecast_months + 2)).Font.Color = RGB(0, 100, 0)
    wsStaging.Range(wsStaging.Cells(stage_cohort.Row + 1, 3), wsStaging.Cells(stage_cohort.Row + 1, max_months + 3)).Font.Color = RGB(0, 100, 0)
    wsStaging.Range(wsStaging.Cells(stage_cohort.Row + 2, 3), wsStaging.Cells(stage_cohort.Row + 2, max_months + 3)).Font.Color = RGB(0, 100, 0)
    wsStaging.Range(wsStaging.Cells(stage_cash.Row + 1, 3), wsStaging.Cells(stage_cash.Row + 1, forecast_months + 2)).Font.Color = RGB(0, 0, 0)
    
    wsStaging.Range(wsStaging.Columns(2), wsStaging.Columns(500)).ColumnWidth = 14
    
    '\\\CHART GENERATION///
    
    Dim chrt As ChartObject
    
    For Each chrt In wsStaging.ChartObjects
        chrt.Delete
    Next chrt
    
    Dim totalMrrChart As ChartObject
    Set totalMrrChart = wsStaging.ChartObjects.Add(Left:=wsStaging.Range("total_mrr_chrt").Left, Top:=wsStaging.Range("total_mrr_chrt").Top, Width:=800, Height:=400)
    With totalMrrChart.Chart
        .ChartType = xlArea
        .HasTitle = True
        .ChartTitle.Text = "Total MRR"
        
        Set s = .SeriesCollection.NewSeries
        s.Name = wsStaging.Cells(stage_mrr.Row + 5, 2).Value
        s.XValues = wsStaging.Range(wsStaging.Cells(stage_mrr.Row, 3), wsStaging.Cells(stage_mrr.Row, forecast_months + 2))
        s.Values = wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 5, 3), wsStaging.Cells(stage_mrr.Row + 5, forecast_months + 2))
        s.Format.Fill.ForeColor.RGB = RGB(43, 135, 199)
        .Axes(xlValue).HasMajorGridlines = False
        .ChartArea.Format.Line.Visible = msoFalse
        .Legend.Position = xlLegendPositionTop
        .Axes(xlValue).TickLabels.NumberFormat = "$#,##0.0,,""M"""
    End With
    
    Dim netMrrChart As ChartObject
    Set netMrrChart = wsStaging.ChartObjects.Add(Left:=wsStaging.Range("new_mrr_chrt").Left, Top:=wsStaging.Range("new_mrr_chrt").Top, Width:=800, Height:=400)
    With netMrrChart.Chart
        .ChartType = xlColumnStacked
        .HasTitle = True
        .ChartTitle.Text = "Net New MRR Movements"
        
        Set s = .SeriesCollection.NewSeries
        s.Name = wsStaging.Cells(stage_mrr.Row + 2, 2).Value
        s.XValues = wsStaging.Range(wsStaging.Cells(stage_mrr.Row, 3), wsStaging.Cells(stage_mrr.Row, forecast_months + 2))
        s.Values = wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 2, 3), wsStaging.Cells(stage_mrr.Row + 2, forecast_months + 2))
        s.Format.Fill.ForeColor.RGB = RGB(39, 174, 96)
        
        Set s = .SeriesCollection.NewSeries
        s.Name = wsStaging.Cells(stage_mrr.Row + 3, 2).Value
        s.XValues = wsStaging.Range(wsStaging.Cells(stage_mrr.Row, 3), wsStaging.Cells(stage_mrr.Row, forecast_months + 2))
        s.Values = wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 3, 3), wsStaging.Cells(stage_mrr.Row + 3, forecast_months + 2))
        s.Format.Fill.ForeColor.RGB = RGB(43, 135, 199)
        
        Set s = .SeriesCollection.NewSeries
        s.Name = wsStaging.Cells(stage_mrr.Row + 4, 2).Value
        s.XValues = wsStaging.Range(wsStaging.Cells(stage_mrr.Row, 3), wsStaging.Cells(stage_mrr.Row, forecast_months + 2))
        s.Values = wsStaging.Range(wsStaging.Cells(stage_mrr.Row + 4, 3), wsStaging.Cells(stage_mrr.Row + 4, forecast_months + 2))
        s.Format.Fill.ForeColor.RGB = RGB(231, 76, 60)
        
        .Axes(xlCategory).TickLabelPosition = xlTickLabelPositionLow
        .Axes(xlValue).HasMajorGridlines = False
        .ChartArea.Format.Line.Visible = msoFalse
        .Legend.Position = xlLegendPositionTop
        .Axes(xlValue).TickLabels.NumberFormat = "$#,##0,""K"""
    End With
        
    Dim cashChart As ChartObject
    Set cashChart = wsStaging.ChartObjects.Add(Left:=wsStaging.Range("cash_rev_chrt").Left, Top:=wsStaging.Range("cash_rev_chrt").Top, Width:=800, Height:=400)
    With cashChart.Chart
        .SetSourceData Source:=wsStaging.Range(wsStaging.Cells(stage_cash.Row, 2), wsStaging.Cells(stage_cash.Row + 2, forecast_months + 2))
        .FullSeriesCollection(1).ChartType = xlLine
        .FullSeriesCollection(2).ChartType = xlColumnClustered
        .HasTitle = True
        .ChartTitle.Text = "Cash vs Recognized Revenue"
        .Axes(xlValue).HasMajorGridlines = False
        .ChartArea.Format.Line.Visible = msoFalse
        .Legend.Position = xlLegendPositionTop
        .Axes(xlValue).TickLabels.NumberFormat = "$#,##0.0,,""M"""
    End With
    
    Dim cohortChart As ChartObject
    Set cohortChart = wsStaging.ChartObjects.Add(Left:=wsStaging.Range("cohort_chrt").Left, Top:=wsStaging.Range("cohort_chrt").Top, Width:=800, Height:=400)
    With cohortChart.Chart
        .ChartType = xlLine
        .HasTitle = True
        .ChartTitle.Text = "Cohort Survival (Years)"
        
        Set s = .SeriesCollection.NewSeries
        s.Name = "Active %"
        s.XValues = wsStaging.Range(wsStaging.Cells(stage_cohort.Row, 3), wsStaging.Cells(stage_cohort.Row, max_months + 3))
        s.Values = wsStaging.Range(wsStaging.Cells(stage_cohort.Row + 1, 3), wsStaging.Cells(stage_cohort.Row + 1, max_months + 3))
        .Axes(xlCategory).TickLabels.NumberFormat = "0"
        .Axes(xlCategory).TickLabelSpacing = 12
        .Axes(xlValue).TickLabels.NumberFormat = "0%"
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).MaximumScale = 1
        .Axes(xlCategory).AxisBetweenCategories = False
        .ChartArea.Format.Line.Visible = msoFalse
        .FullSeriesCollection(1).MarkerStyle = xlMarkerStyleNone
        .FullSeriesCollection(1).Format.Line.Weight = 2.25
        .Legend.Position = xlLegendPositionTop
    End With
    
    Application.Calculation = xlCalculationAutomatic

    wsDashboard.Activate
    wsDashboard.Range("E5").Activate
    wsDashboard.Range("A1").Copy
    ActiveSheet.Pictures.Paste(Link:=True).Select
    
    Dim new_pic As Shape
    Set new_pic = Selection.ShapeRange(1)
    new_pic.Name = "dash_chrt"
    new_pic.OLEFormat.Object.Formula = "=dynamic_chart"
    
    If pic_top > 0 Then
        new_pic.LockAspectRatio = msoFalse
        new_pic.Top = pic_top
        new_pic.Left = pic_left
        new_pic.Width = pic_width
        new_pic.Height = pic_height
    End If
    
    wsDashboard.Range("chart_select").Select
    
    Application.CutCopyMode = False
    
    wsDashboard.Protect
    wsInput.Protect
    wsOutput.Protect
    wsBillings.Protect
    wsLogos.Protect
    wsChurn.Protect
    wsStaging.Protect
    wsFin.Protect
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    
End Sub
