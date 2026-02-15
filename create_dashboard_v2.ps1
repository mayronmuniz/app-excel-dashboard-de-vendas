
# Define paths
$sourcePath = "c:\Users\Mayron Muniz\Documents\App-Excel-Dashboard-de-Vendas\dashboard_xbox_finalizado.xlsx"
$destPath = "c:\Users\Mayron Muniz\Documents\App-Excel-Dashboard-de-Vendas\App-Excel-Dashboard-de-Vendas.xlsx"

# Create Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    Write-Host "Opening source workbook..."
    $sourceWb = $excel.Workbooks.Open($sourcePath)
    $sourceSheet = $sourceWb.Sheets.Item("Bases") # Assuming sheet name is 'Bases' based on inspection
    
    # Create new workbook
    Write-Host "Creating new workbook..."
    $newWb = $excel.Workbooks.Add()
    
    # --- Setup 'Bases' Sheet ---
    $baseSheet = $newWb.Sheets.Item(1)
    $baseSheet.Name = "Bases"
    
    # Copy data from source to new
    Write-Host "Copying data..."
    $sourceSheet.UsedRange.Copy()
    $baseSheet.Range("A1").PasteSpecial(-4104) # xlPasteAll
    
    # Create Table for easy referencing
    $rng = $baseSheet.UsedRange
    try {
        $listObject = $baseSheet.ListObjects.Add(1, $rng, $null, 1) # xlSrcRange, yes headers
        $listObject.Name = "TabelaVendas"
        $listObject.TableStyle = "TableStyleMedium2"
    } catch {
        Write-Host "Table creation failed or already exists (if data had table). Continuing..."
    }

    # --- Setup 'Calculos' Sheet ---
    Write-Host "Creating Calculos sheet..."
    $calcSheet = $newWb.Sheets.Add()
    $calcSheet.Name = "Calculos"
    
    # --- Setup 'Dashboard' Sheet ---
    Write-Host "Creating Dashboard sheet..."
    $dashSheet = $newWb.Sheets.Add()
    $dashSheet.Name = "Dashboard"
    $excel.ActiveWindow.DisplayGridlines = $false
    
    # --- Create Pivot Tables & Charts ---
    
    # Use R1C1 reference style for robustness
    # Cache for Pivot Tables
    # IMPORTANT: Reference the TABLE name carefully. 
    # If table creation failed, we use range.
    $sourceData = "Bases!" + $rng.Address($true, $true, 1) # xlA1
    
    Write-Host "Creating Pivot Cache from $sourceData..."
    # Version 6 is for Excel 2016+, usually safer to rely on default or check version
    $pivotCache = $newWb.PivotCaches().Create(1, $sourceData, 6) # xlDatabase, Version 6

    # 1. Sales by Plan (Pie/Donut Chart)
    Write-Host "Creating Sales by Plan chart..."
    $pt1Dest = $calcSheet.Cells.Item(1, 1)
    $pt1 = $pivotCache.CreatePivotTable($pt1Dest, "PT_Plan")
    
    # Use exact field names from inspection
    $pt1.PivotFields("Plan").Orientation = 1 # xlRowField
    $pt1.AddDataField($pt1.PivotFields("Total Value"), "Soma de Total Value", -4157) # xlSum
    
    $chart1 = $dashSheet.Shapes.AddChart2(251, -4102) # xlPie
    $chart1.Chart.SetSourceData($pt1.TableRange2)
    $chart1.Chart.ChartTitle.Text = "Vendas por Plano"
    $chart1.Left = 50
    $chart1.Top = 50
    $chart1.Width = 300
    $chart1.Height = 200

    # 2. Sales by Subscription Type (Column Chart)
    Write-Host "Creating Sales by Type chart..."
    $pt2Dest = $calcSheet.Cells.Item(10, 1)
    $pt2 = $pivotCache.CreatePivotTable($pt2Dest, "PT_Type")
    $pt2.PivotFields("Subscription Type").Orientation = 1 # xlRowField
    $pt2.AddDataField($pt2.PivotFields("Total Value"), "Soma de Total Value 2", -4157) # xlSum
    
    $chart2 = $dashSheet.Shapes.AddChart2(201, 51) # xlColumnClustered
    $chart2.Chart.SetSourceData($pt2.TableRange2)
    $chart2.Chart.ChartTitle.Text = "Vendas por Tipo"
    $chart2.Left = 400
    $chart2.Top = 50
    $chart2.Width = 300
    $chart2.Height = 200

    # 3. Monthly Trend (Line Chart)
    Write-Host "Creating Monthly Trend chart..."
    $pt3Dest = $calcSheet.Cells.Item(20, 1)
    $pt3 = $pivotCache.CreatePivotTable($pt3Dest, "PT_Trend")
    $pt3.PivotFields("Start Date").Orientation = 1 # xlRowField
    $pt3.AddDataField($pt3.PivotFields("Total Value"), "Soma de Total Value 3", -4157)
    
    # Grouping logic often requires specific selection
    # Skipping grouping for now to avoid errors, defaulting to date points

    $chart3 = $dashSheet.Shapes.AddChart2(227, 4) # xlLine
    $chart3.Chart.SetSourceData($pt3.TableRange2)
    $chart3.Chart.ChartTitle.Text = "Evolução Mensal"
    $chart3.Left = 50
    $chart3.Top = 300
    $chart3.Width = 650
    $chart3.Height = 200

    # --- Slicers ---
    # Slicers can be tricky via COM if names don't match, wrapping in try/catch
    try {
        Write-Host "Adding Slicers..."
        # Slicer for Plan
        $slicerCache = $newWb.SlicerCaches.Add($pt1, "Plan", "Plan")
        $slicer = $slicerCache.Slicers.Add($dashSheet, $null, "Plan", "Plan", 50, 550, 144, 200)
    } catch {
        Write-Host "Slicer creation warning: $_"
    }

    # Save
    Write-Host "Saving to $destPath..."
    if (Test-Path $destPath) { Remove-Item $destPath -Force }
    $newWb.SaveAs($destPath)
    
    Write-Host "Done!"

} catch {
    Write-Error "An error occurred: $_"
} finally {
    if ($sourceWb) { $sourceWb.Close($false) }
    if ($newWb) { $newWb.Close($false) }
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    Remove-Variable excel
}
