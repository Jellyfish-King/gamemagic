$ErrorActionPreference = "Stop"

function Escape-Xml([string]$text) {
  if ($null -eq $text) { $text = "" }
  $text = $text -replace "&", "&amp;"
  $text = $text -replace "<", "&lt;"
  $text = $text -replace ">", "&gt;"
  $text = $text -replace '"', "&quot;"
  return $text
}

function Paragraph-Xml([string]$text, [bool]$bold, [int]$sizeHalfPoints, [string]$align) {
  $t = Escape-Xml $text
  $rPr = "<w:rPr><w:rFonts w:eastAsia=""Microsoft YaHei"" w:ascii=""Arial"" w:hAnsi=""Arial""/>"
  if ($bold) { $rPr += "<w:b/>" }
  if ($sizeHalfPoints -gt 0) { $rPr += "<w:sz w:val=""$sizeHalfPoints""/><w:szCs w:val=""$sizeHalfPoints""/>" }
  $rPr += "</w:rPr>"
  $jc = ""
  if ($align) { $jc = "<w:jc w:val=""$align""/>" }
  return "<w:p><w:pPr>$jc</w:pPr><w:r>$rPr<w:t xml:space=""preserve"">$t</w:t></w:r></w:p>"
}

function Table-Xml([string[]]$headers, [string[]]$rows, [int]$columns) {
  $part = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>'
  foreach ($side in @("top", "left", "bottom", "right", "insideH", "insideV")) {
    $part += "<w:$side w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""999999""/>"
  }
  $part += '</w:tblBorders></w:tblPr><w:tblGrid>'
  for ($i = 0; $i -lt $columns; $i++) { $part += '<w:gridCol w:w="1700"/>' }
  $part += '</w:tblGrid>'
  $part += '<w:tr>'
  foreach ($h in $headers) {
    $part += '<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="EEF0EA"/></w:tcPr>'
    $part += '<w:p><w:r><w:rPr><w:b/><w:rFonts w:eastAsia="Microsoft YaHei" w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>' + (Escape-Xml $h) + '</w:t></w:r></w:p></w:tc>'
  }
  $part += '</w:tr>'
  foreach ($row in $rows) {
    $part += '<w:tr>'
    for ($i = 0; $i -lt $columns; $i++) {
      $cell = ""
      if ($i -lt $row.Count) { $cell = $row[$i] }
      $part += '<w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr>'
      $part += '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="Microsoft YaHei" w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">' + (Escape-Xml $cell) + '</w:t></w:r></w:p></w:tc>'
    }
    $part += '</w:tr>'
  }
  $part += '</w:tbl>'
  return $part
}

function New-Docx([string]$path, [string]$title, [string[]]$intro, [string[]]$headers, $rows, [string[]]$footer) {
  $body = Paragraph-Xml $title $true 36 "center"
  foreach ($line in $intro) { $body += Paragraph-Xml $line $false 24 "" }
  $body += "<w:p/>"
  $body += Table-Xml $headers $rows $headers.Count
  $body += "<w:p/>"
  foreach ($line in $footer) { $body += Paragraph-Xml $line $false 22 "" }
  $body += '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>'

  $docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    $body + '</w:body></w:document>'

  $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>'

  $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>'

  $tmp = Join-Path $env:TEMP ("docx_" + [guid]::NewGuid().ToString("N"))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  New-Item -ItemType Directory -Path (Join-Path $tmp "_rels") | Out-Null
  New-Item -ItemType Directory -Path (Join-Path $tmp "word") | Out-Null
  $utf8 = New-Object System.Text.UTF8Encoding($false)
  [System.IO.File]::WriteAllText((Join-Path $tmp "[Content_Types].xml"), $contentTypes, $utf8)
  [System.IO.File]::WriteAllText((Join-Path $tmp "_rels\.rels"), $rels, $utf8)
  [System.IO.File]::WriteAllText((Join-Path $tmp "word\document.xml"), $docXml, $utf8)

  if (Test-Path $path) { Remove-Item $path -Force }
  Add-Type -AssemblyName System.IO.Compression
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Create)
  try {
    $relativeFiles = @("[Content_Types].xml", "_rels\.rels", "word\document.xml")
    foreach ($rel in $relativeFiles) {
      $source = Join-Path $tmp $rel
      $entryName = $rel -replace "\\", "/"
      $entry = $zip.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
      $outStream = $entry.Open()
      $inStream = [System.IO.File]::OpenRead($source)
      try { $inStream.CopyTo($outStream) } finally { $inStream.Close(); $outStream.Close() }
    }
  } finally {
    $zip.Dispose()
  }
  Remove-Item $tmp -Recurse -Force
}

$filesDir = "D:\Users\26533\Desktop\gamemagic\data\files"
New-Item -ItemType Directory -Path $filesDir -Force | Out-Null

New-Docx (Join-Path $filesDir "yingnang-sample-form.docx") `
  "影囊样本采集登记表" `
  @("用途：记录实验楼影囊样本的取用与归还情况。", "填写要求：取用前在值班室登记；样本必须用锡纸包裹，禁止直接接触皮肤。", "如发现样本自行移动，请立即上报，不要追赶。") `
  @("样本编号", "采集时间", "采集人", "存放柜号", "样本状态", "备注") `
  @(
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", "")
  ) `
  @("值班管理员签字：________________    日期：________________")

New-Docx (Join-Path $filesDir "anomaly-record.docx") `
  "校园异常事件登记表" `
  @("发现异常事件后，请在 24 小时内提交至学生会档案室。", "请勿单独前往现场；如遇钟楼方向传来多余钟声，请留在人多的地方。") `
  @("事件编号", "发生时间", "发生地点", "发现人", "事件概述", "处理结果") `
  @(
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", ""),
    @("", "", "", "", "", "")
  ) `
  @("上报人：________________    接收人：________________")

Get-ChildItem $filesDir -Filter "*.docx" | Select-Object Name, Length
