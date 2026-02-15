
$ErrorActionPreference = "Stop"
Start-Transcript -Path "c:\Users\Mayron Muniz\Documents\App-Excel-Dashboard-de-Vendas\dashboard_log.txt" -Force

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
    
    # FIX: Use Index 2 because name has unicode characters
    Write-Host "Selecting source sheet by index 2..."
    try {
        $sourceSheet = $sourceWb.Sheets.Item(2) 
        Write-Host "Source Sheet Name: $($sourceSheet.Name)"
    }
    catch {
        throw "Could not find sheet at index 2. Sheets count: $($sourceWb.Sheets.Count)"
    }
    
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
    Write-Host "Creating Table at $($rng.Address())..."
    try {
        $listObject = $baseSheet.ListObjects.Add(1, $rng, $null, 1) # xlSrcRange, yes headers
        $listObject.Name = "TabelaVendas"
        $listObject.TableStyle = "TableStyleMedium2"
    }
    catch {
        Write-Warning "Table creation warning: $_"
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
    
    # Source Data Reference
    $sourceData = "Bases!" + $rng.Address($true, $true, 1) # xlA1
    Write-Host "Source Data: $sourceData"
    
    Write-Host "Creating Pivot Cache..."
    # Version 6 (Excel 2016)
    try {
        $pivotCache = $newWb.PivotCaches().Create(1, $sourceData, 6) 
    }
    catch {
        Write-Warning "Failed with Version 6, trying default..."
        $pivotCache = $newWb.PivotCaches().Create(1, $sourceData) 
    }

    # 1. Sales by Plan
    try {
        Write-Host "Creating Sales by Plan pivot..."
        $pt1Dest = $calcSheet.Cells.Item(1, 1)
        $pt1 = $pivotCache.CreatePivotTable($pt1Dest, "PT_Plan")
        
        $pt1.PivotFields("Plan").Orientation = 1 # xlRowField
        $dataField = $pt1.AddDataField($pt1.PivotFields("Total Value"), "Valor Total", -4157) # xlSum
        $dataField.NumberFormat = "$ #,##0.00"

        Write-Host "Creating Chart 1..."
        $chart1 = $dashSheet.Shapes.AddChart2(251, -4102) # xlPie
        $chart1.Chart.SetSourceData($pt1.TableRange2)
        $chart1.Chart.ChartTitle.Text = "Vendas por Plano"
        $chart1.Left = 50; $chart1.Top = 50; $chart1.Width = 300; $chart1.Height = 200
    }
    catch {
        Write-Error "Error in PT1: $_"
    }

    # 2. Sales by Subscription Type
    try {
        Write-Host "Creating Sales by Type pivot..."
        $pt2Dest = $calcSheet.Cells.Item(15, 1)
        $pt2 = $pivotCache.CreatePivotTable($pt2Dest, "PT_Type")
        
        $pt2.PivotFields("Subscription Type").Orientation = 1 # xlRowField
        $dataField2 = $pt2.AddDataField($pt2.PivotFields("Total Value"), "Valor Total 2", -4157)
        $dataField2.NumberFormat = "$ #,##0.00"
        
        Write-Host "Creating Chart 2..."
        $chart2 = $dashSheet.Shapes.AddChart2(201, 51) # xlColumnClustered
        $chart2.Chart.SetSourceData($pt2.TableRange2)
        $chart2.Chart.ChartTitle.Text = "Vendas por Tipo"
        $chart2.Left = 400; $chart2.Top = 50; $chart2.Width = 300; $chart2.Height = 200
    }
    catch {
        Write-Error "Error in PT2: $_"
    }

    # 3. Monthly Trend
    try {
        Write-Host "Creating Trend pivot..."
        $pt3Dest = $calcSheet.Cells.Item(30, 1)
        $pt3 = $pivotCache.CreatePivotTable($pt3Dest, "PT_Trend")
        
        $pt3.PivotFields("Start Date").Orientation = 1 # xlRowField
        
        $dataField3 = $pt3.AddDataField($pt3.PivotFields("Total Value"), "Valor Total 3", -4157)
        
        Write-Host "Creating Chart 3..."
        $chart3 = $dashSheet.Shapes.AddChart2(227, 4) # xlLine
        $chart3.Chart.SetSourceData($pt3.TableRange2)
        $chart3.Chart.ChartTitle.Text = "Evolução Mensal"
        $chart3.Left = 50; $chart3.Top = 300; $chart3.Width = 650; $chart3.Height = 200
    }
    catch {
        Write-Error "Error in PT3: $_"
    }

    # Check for Slicers
    try {
        Write-Host "Adding Slicers..."
        $slicerCache = $newWb.SlicerCaches.Add($pt1, "Plan", "Plan")
        $slicer = $slicerCache.Slicers.Add($dashSheet, $null, "Plan", "Plan", 50, 550, 144, 200)
    }
    catch {
        Write-Warning "Slicer failed: $_"
    }

    # Save
    Write-Host "Saving to $destPath..."
    if (Test-Path $destPath) { Remove-Item $destPath -Force }
    $newWb.SaveAs($destPath)
    
    Write-Host "Done!"

}
catch {
    Write-Error "FATAL ERROR: $_"
}
finally {
    Write-Host "Cleaning up..."
    if ($sourceWb) { $sourceWb.Close($false) }
    if ($newWb) { $newWb.Close($false) }
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    Stop-Transcript
}
