param(
  [Parameter(Mandatory=$true)][string]$RawDir,
  [Parameter(Mandatory=$true)][string]$TemplatePath,
  [switch]$DeleteSourceCsv
)

if (!(Test-Path $RawDir)) { throw "RawDir が見つかりません: $RawDir" }
if (!(Test-Path $TemplatePath)) { throw "template.xlsx が見つかりません: $TemplatePath" }

function FormatYmdFrom8($s){
  if ([string]::IsNullOrWhiteSpace($s)) { return "" }
  if ($s -match '^\d{8}$') { return "{0}/{1}/{2}" -f $s.Substring(0,4),$s.Substring(4,2),$s.Substring(6,2) }
  return $s
}

function JoinPartFinding($part, $finding){
  $p = ("$part").Trim()
  $f = ("$finding").Trim()
  if ([string]::IsNullOrWhiteSpace($p) -and [string]::IsNullOrWhiteSpace($f)) { return "" }
  if ([string]::IsNullOrWhiteSpace($p)) { return $f }
  if ([string]::IsNullOrWhiteSpace($f)) { return $p }
  return "$p $f"
}

# ★ CR付きのCSVを全部拾う（例：20260119CR.csv）
$csvFiles = Get-ChildItem -Path $RawDir -Filter "*CR*.csv" | Sort-Object Name

if (!$csvFiles -or $csvFiles.Count -eq 0) {
  throw "CR付きCSVが見つかりません。$RawDir に YYYYMMDDCR.csv を置いてください。"
}

# Excel COM（1回起動して使い回す）
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
  foreach ($csv in $csvFiles) {

    # ファイル名から8桁日付抽出（例：20260119CR.csv → 20260119）
    $rawName = [System.IO.Path]::GetFileNameWithoutExtension($csv.FullName)
    $date8 = ([regex]::Match($rawName, '\d{8}')).Value
    if ([string]::IsNullOrWhiteSpace($date8)) { $date8 = $rawName }

    # ヘッダー無しCSVなので仮ヘッダーを付けて読む
    $headers = 1..120 | ForEach-Object { "C$_" }
    $rows = Get-Content -Path $csv.FullName -Encoding Default | ConvertFrom-Csv -Header $headers

    # 出力ファイル名（日付ごと）
    $outXlsx = Join-Path $RawDir ($date8 + "_出力.xlsx")

    # テンプレを開く（毎ファイル新規で開く）
    $wb = $excel.Workbooks.Open($TemplatePath)
    $ws = $wb.Worksheets.Item(1)   # 必要ならシート名指定に変更

    # B1 = 検査日
    $ws.Range("B1").Value2 = (FormatYmdFrom8 $date8)

    $startRow = 3

    foreach ($r in $rows) {

      # --- シングル（3行）---
      $ws.Range("B$startRow").Value2 = $r.C4   # ID（結合は左上だけ）
      $ws.Range("C$startRow").Value2 = $r.C5   # 生年月日（結合は左上だけ）

      # 所見（部位+所見）→ D列
      $ws.Range("D$startRow").Value2       = JoinPartFinding $r.C11 $r.C12   # 肺
      $ws.Range("D$($startRow+1)").Value2  = JoinPartFinding $r.C13 $r.C14   # 心
      $ws.Range("D$($startRow+2)").Value2  = JoinPartFinding $r.C15 $r.C16   # 骨

      # 判定 → F列
      $ws.Range("F$startRow").Value2       = $r.C7
      $ws.Range("F$($startRow+1)").Value2  = $r.C8
      $ws.Range("F$($startRow+2)").Value2  = $r.C9

      # --- ダブル（ある場合だけ、直下3行に追記）---
      $hasDouble =
        -not [string]::IsNullOrWhiteSpace($r.C23) -or
        -not [string]::IsNullOrWhiteSpace($r.C24) -or
        -not [string]::IsNullOrWhiteSpace($r.C25) -or
        -not [string]::IsNullOrWhiteSpace($r.C27) -or
        -not [string]::IsNullOrWhiteSpace($r.C28) -or
        -not [string]::IsNullOrWhiteSpace($r.C29) -or
        -not [string]::IsNullOrWhiteSpace($r.C30) -or
        -not [string]::IsNullOrWhiteSpace($r.C31) -or
        -not [string]::IsNullOrWhiteSpace($r.C32)

      if ($hasDouble) {
        $dr = $startRow + 3

        # ★ B列に「シングル」を入れる（あなたの指定どおり）
        $ws.Range("B$dr").Value2 = "シングル"
        $ws.Range("C$dr").Value2 = ""   # 生年月日は空欄のまま

        # 所見（追記側）→ D列
        $ws.Range("D$dr").Value2       = JoinPartFinding $r.C27 $r.C28   # 肺
        $ws.Range("D$($dr+1)").Value2  = JoinPartFinding $r.C29 $r.C30   # 心
        $ws.Range("D$($dr+2)").Value2  = JoinPartFinding $r.C31 $r.C32   # 骨

        # 判定（追記側）→ F列
        $ws.Range("F$dr").Value2       = $r.C23  # W
        $ws.Range("F$($dr+1)").Value2  = $r.C24  # X
        $ws.Range("F$($dr+2)").Value2  = $r.C25  # Y

        $startRow += 6
      } else {
        $startRow += 3
      }
    }

    # 保存（上書きOK）
    $excel.CalculateFullRebuild() | Out-Null
    $wb.SaveAs($outXlsx, 51) | Out-Null  # 51 = xlsx
    $wb.Close($false) | Out-Null

    # ★ 出力成功後に元CSVを削除（オプション）
    if ($DeleteSourceCsv) {
      Remove-Item -Path $csv.FullName -Force
    }

    Write-Host "Done:" $outXlsx " / from " $($csv.Name)
  }

} finally {
  $excel.Quit() | Out-Null
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
