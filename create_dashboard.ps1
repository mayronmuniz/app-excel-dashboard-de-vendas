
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
    $listObject = $baseSheet.ListObjects.Add(1, $rng, $null, 1) # xlSrcRange, yes headers
    $listObject.Name = "TabelaVendas"
    $listObject.TableStyle = "TableStyleMedium2"

    # --- Setup 'Calculos' Sheet ---
    Write-Host "Creating Calculos sheet..."
    $calcSheet = $newWb.Sheets.Add()
    $calcSheet.Name = "Calculos"
    $calcSheet.Move($newWb.Sheets.Item($newWb.Sheets.Count)) # Move to end

    # --- Setup 'Dashboard' Sheet ---
    Write-Host "Creating Dashboard sheet..."
    $dashSheet = $newWb.Sheets.Add()
    $dashSheet.Name = "Dashboard"
    $dashSheet.Move($newWb.Sheets.Item(1)) # Move to beginning
    $excel.ActiveWindow.DisplayGridlines = $false
    
    # --- Create Pivot Tables & Charts ---
    
    # Cache for Pivot Tables
    $pivotCache = $newWb.PivotCaches().Create(1, "TabelaVendas") # xlDatabase

    # Function to create a KPI Pivot
    function Create-KPI ($row, $col, $field, $name) {
        $ptName = "PT_$name"
        $ptDest = $calcSheet.Cells.Item($row, $col)
        $pt = $pivotCache.CreatePivotTable($ptDest, $ptName)
        $pt.PivotFields($field).Orientation = 4 # xlDataField
        $pt.PivotFields($field).Function = -4157 # xlSum
        $pt.PivotFields($field).NumberFormat = "$ #,##0.00"
        
        # Link to Dashboard (Simple Cell Reference for KPI Card)
        $dashSheet.Cells.Item($row, $col).Value2 = $name
        # Formulas to reference pivot data would normally go here, 
        # but for simplicity we will just put the value directly in the visual logic if we were drawing shapes.
        # Instead, let's create a Chart for visuals.
    }

    # 1. Sales by Plan (Pie/Donut Chart)
    Write-Host "Creating Sales by Plan chart..."
    $pt1Dest = $calcSheet.Cells.Item(1, 1)
    $pt1 = $pivotCache.CreatePivotTable($pt1Dest, "PT_Plan")
    $pt1.PivotFields("Plan").Orientation = 1 # xlRowField
    $pt1.PivotFields("Total Value").Orientation = 4 # xlDataField
    $pt1.PivotFields("Total Value").NumberFormat = "$ #,##0.00"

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
    $pt2.PivotFields("Total Value").Orientation = 4 # xlDataField
    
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
    # Group by Months/Years usually automatic in newer Excel, but safer to assume individual dates if not grouped
    # Let's try to drag 'Total Value'
    $pt3.PivotFields("Total Value").Orientation = 4
    
    # Attempt to group by Month if possible, otherwise it might be too granular
    try {
        $pt3.PivotFields("Start Date").LabelRange.Group($true, $true, 1, @($false, $false, $false, $true, $true, $true, $true)) # Seconds..Years
    } catch {
        Write-Host "Could not group dates, skipping grouping."
    }

    $chart3 = $dashSheet.Shapes.AddChart2(227, 4) # xlLine
    $chart3.Chart.SetSourceData($pt3.TableRange2)
    $chart3.Chart.ChartTitle.Text = "Evolução Mensal"
    $chart3.Left = 50
    $chart3.Top = 300
    $chart3.Width = 650
    $chart3.Height = 200

    # --- Slicers ---
    Write-Host "Adding Slicers..."
    # Slicer for Plan
    $slicerCache = $newWb.SlicerCaches.Add($pt1, "Plan", "Plan")
    $slicer = $slicerCache.Slicers.Add($dashSheet, $null, "Plan", "Plan", 50, 550, 144, 200)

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
