<#
.SYNOPSIS
  Write AceMoney import CSV files (Big5 / CP950) in the same layout as the
  staff-expense import: Num,Date,Payee,Category,S,Withdrawal,Deposit,Total,Comment

.DESCRIPTION
  Two uses:
  1. -FixStaffExport <csv>: re-write a staff expense export whose amounts landed in
     the Deposit column (seen in the 20260909 and 20261110 exports), moving them to
     Withdrawal so AceMoney imports them as expenses.
  2. -Rows <objects>: write new entries; each object has Date, Category, Comment and
     either Withdrawal or Deposit (positive numbers). Payee and Num are optional.

  Output goes next to the inputs, never into the repo (AceMoney/ is gitignored).
#>
param(
    [string]$FixStaffExport,
    [object[]]$Rows,
    [Parameter(Mandatory)][string]$OutFile
)
$big5 = [Text.Encoding]::GetEncoding(950)
$header = 'Num,Date,Payee,Category,S,Withdrawal,Deposit,Total,Comment'

function Format-Field([string]$v) {
    if ($v -match '[,"]') { return '"' + ($v -replace '"', '""') + '"' }
    return $v
}
function Format-Amount($n) {
    if ($null -eq $n -or "$n" -eq '') { return '' }
    return Format-Field ('$' + ([decimal]$n).ToString('#,0.##'))
}

$out = [Collections.Generic.List[string]]::new()
$out.Add($header)

if ($FixStaffExport) {
    $data = [IO.File]::ReadAllLines($FixStaffExport, $big5) | Select-Object -Skip 1 | ConvertFrom-Csv -Header Num,Date,Payee,Category,S,Withdrawal,Deposit,Total,Comment
    foreach ($r in $data) {
        $w = if ($r.Withdrawal) { $r.Withdrawal } else { $r.Deposit }
        $w = [decimal](($w -replace '[$,]', ''))
        $out.Add((@(
            (Format-Field $r.Num), $r.Date, (Format-Field $r.Payee), (Format-Field $r.Category), '',
            (Format-Amount $w), '', '', (Format-Field $r.Comment)
        )) -join ',')
    }
}
foreach ($r in $Rows) {
    $out.Add((@(
        (Format-Field $r.Num), $r.Date, (Format-Field $r.Payee), (Format-Field $r.Category), '',
        (Format-Amount $r.Withdrawal), (Format-Amount $r.Deposit), '', (Format-Field $r.Comment)
    )) -join ',')
}
[IO.File]::WriteAllLines($OutFile, $out, $big5)
"{0}: {1} rows" -f $OutFile, ($out.Count - 1)
