param(
  [Parameter(Mandatory = $true)]
  [ValidateSet('word', 'excel', 'ppt')]
  [string]$Kind,
  [Parameter(Mandatory = $true)]
  [string]$InputPath,
  [Parameter(Mandatory = $true)]
  [string]$OutputPath,
  [Parameter(Mandatory = $true)]
  [int]$SaveFormat
)

$ErrorActionPreference = 'Stop'

function Close-Com($app) {
  if ($null -ne $app) {
    try { $app.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
  }
}

if ($Kind -eq 'word') {
  $programs = @('Word.Application', 'KWPS.Application')
  $lastError = ''
  foreach ($prog in $programs) {
    $app = $null
    try {
      $app = New-Object -ComObject $prog
      try { $app.Visible = $false } catch {}
      try { $app.DisplayAlerts = 0 } catch {}
      try { $app.AutomationSecurity = 3 } catch {}
      $doc = $app.Documents.Open($InputPath, $false, $true, $false)
      try {
        $doc.SaveAs2($OutputPath, $SaveFormat)
      } catch {
        $doc.SaveAs($OutputPath, $SaveFormat)
      }
      $doc.Close($false)
      $converterName = $prog.ToLower().Replace('.application','')
      if ($prog -like 'K*') { $converterName = 'wps' }
      Write-Output "CONVERTER=$converterName"
      Close-Com $app
      exit 0
    } catch {
      $lastError = $_.Exception.Message
      Close-Com $app
    }
  }
  throw "Word conversion failed: $lastError"
}

if ($Kind -eq 'excel') {
  $programs = @('Excel.Application', 'KET.Application')
  $lastError = ''
  foreach ($prog in $programs) {
    $app = $null
    try {
      $app = New-Object -ComObject $prog
      try { $app.Visible = $false } catch {}
      try { $app.DisplayAlerts = $false } catch {}
      try { $app.AutomationSecurity = 3 } catch {}
      $workbook = $app.Workbooks.Open($InputPath, 0, $true)
      $workbook.SaveAs($OutputPath, $SaveFormat)
      $workbook.Close($false)
      $converterName = $prog.ToLower().Replace('.application','')
      if ($prog -like 'K*') { $converterName = 'wps' }
      Write-Output "CONVERTER=$converterName"
      Close-Com $app
      exit 0
    } catch {
      $lastError = $_.Exception.Message
      Close-Com $app
    }
  }
  throw "Excel conversion failed: $lastError"
}

if ($Kind -eq 'ppt') {
  $programs = @('PowerPoint.Application', 'KWPP.Application')
  $lastError = ''
  foreach ($prog in $programs) {
    $app = $null
    try {
      $app = New-Object -ComObject $prog
      try { $app.AutomationSecurity = 3 } catch {}
      $presentation = $app.Presentations.Open($InputPath, -1, 0, 0)
      $presentation.SaveAs($OutputPath, $SaveFormat)
      $presentation.Close()
      $converterName = $prog.ToLower().Replace('.application','')
      if ($prog -like 'K*') { $converterName = 'wps' }
      Write-Output "CONVERTER=$converterName"
      Close-Com $app
      exit 0
    } catch {
      $lastError = $_.Exception.Message
      Close-Com $app
    }
  }
  throw "PowerPoint conversion failed: $lastError"
}

throw "Unsupported conversion kind: $Kind"
