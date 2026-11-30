Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml
Add-Type -AssemblyName System.Windows.Forms

$script:currentPath = $null
$script:isDirty = $false
$script:isLoading = $false
$script:rtb = $null
$script:window = $null

function Set-DocumentDirty {
    if (-not $script:isLoading) {
        $script:isDirty = $true
        Update-WindowTitle
    }
}

function Update-WindowTitle {
    $name = if ($script:currentPath) { [System.IO.Path]::GetFileName($script:currentPath) } else { '未命名' }
    $marker = if ($script:isDirty) { ' *' } else { '' }
    $script:window.Title = "WRP-text - $name$marker"
}

function New-Document {
    $script:isLoading = $true
    $document = New-Object System.Windows.Documents.FlowDocument
    $document.PageWidth = 816
    $document.PageHeight = 1056
    $document.PagePadding = New-Object System.Windows.Thickness(72)
    $document.FontFamily = New-Object System.Windows.Media.FontFamily('等线')
    $document.FontSize = 16
    $document.Blocks.Add((New-Object System.Windows.Documents.Paragraph))
    $script:rtb.Document = $document
    $script:currentPath = $null
    $script:isDirty = $false
    $script:isLoading = $false
    Update-WindowTitle
    $script:rtb.Focus() | Out-Null
}

function Get-RtfText {
    $range = New-Object System.Windows.Documents.TextRange(
        $script:rtb.Document.ContentStart,
        $script:rtb.Document.ContentEnd
    )
    $stream = New-Object System.IO.MemoryStream
    $range.Save($stream, [System.Windows.DataFormats]::Rtf)
    $text = [System.Text.Encoding]::ASCII.GetString($stream.ToArray())
    $stream.Dispose()
    return $text
}

function Set-RtfText([string]$Text) {
    $bytes = [System.Text.Encoding]::ASCII.GetBytes($Text)
    $stream = New-Object System.IO.MemoryStream(,$bytes)
    try {
        $range = New-Object System.Windows.Documents.TextRange(
            $script:rtb.Document.ContentStart,
            $script:rtb.Document.ContentEnd
        )
        $range.Load($stream, [System.Windows.DataFormats]::Rtf)
    }
    finally { $stream.Dispose() }
}

function Open-Rtf([string]$Path) {
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        if ($bytes.Length -eq 3) { $bytes = [byte[]]@() }
        else { [byte[]]$bytes = $bytes[3..($bytes.Length - 1)] }
    }
    $range = New-Object System.Windows.Documents.TextRange(
        $script:rtb.Document.ContentStart,
        $script:rtb.Document.ContentEnd
    )
    $stream = New-Object System.IO.MemoryStream(,$bytes)
    try {
        $range.Load($stream, [System.Windows.DataFormats]::Rtf)
    }
    catch {
        $wpfError = $_.Exception.GetBaseException().Message
        $fallback = New-Object System.Windows.Forms.RichTextBox
        $fallbackStream = New-Object System.IO.MemoryStream(,$bytes)
        try {
            $fallback.LoadFile($fallbackStream, [System.Windows.Forms.RichTextBoxStreamType]::RichText)
            $normalizedRtf = $fallback.Rtf
        }
        catch {
            $richEditError = $_.Exception.GetBaseException().Message
            throw "无法读取此 RTF 文档。WPF: $wpfError；RichEdit: $richEditError"
        }
        finally {
            $fallbackStream.Dispose()
            $fallback.Dispose()
        }
        $document = New-Object System.Windows.Documents.FlowDocument
        $document.PageWidth = 816
        $document.PageHeight = 1056
        $document.PagePadding = New-Object System.Windows.Thickness(72)
        $document.FontSize = 16
        $script:rtb.Document = $document
        Set-RtfText $normalizedRtf
        [System.Windows.MessageBox]::Show(
            '此 RTF 文档已通过 Windows RichEdit 转换后打开，部分高级格式可能发生变化。',
            'WRP-text',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Warning
        ) | Out-Null
    }
    finally {
        $stream.Dispose()
    }
}

function Get-DocxXmlText([string]$Text) {
    return [System.Security.SecurityElement]::Escape($Text)
}

function Get-InlineRuns($Inline) {
    if ($Inline -is [System.Windows.Documents.Run]) {
        $run = $Inline
        $text = $run.Text
        if ([string]::IsNullOrEmpty($text)) { return }
        $properties = New-Object System.Collections.Generic.List[string]
        if ($run.FontWeight.ToOpenTypeWeight() -ge [System.Windows.FontWeights]::Bold.ToOpenTypeWeight()) { $properties.Add('<w:b/>') }
        if ($run.FontStyle -eq [System.Windows.FontStyles]::Italic) { $properties.Add('<w:i/>') }
        if ($run.TextDecorations -and $run.TextDecorations.Count -gt 0) { $properties.Add('<w:u w:val="single"/>') }
        if ($run.FontFamily -and $run.FontFamily.Source -ne '等线') {
            $font = Get-DocxXmlText $run.FontFamily.Source
            $properties.Add("<w:rFonts w:ascii=`"$font`" w:hAnsi=`"$font`"/>")
        }
        if ($run.Foreground -is [System.Windows.Media.SolidColorBrush]) {
            $color = $run.Foreground.Color
            if ($color.ToString() -ne '#FF000000') {
                $properties.Add(('<w:color w:val="{0}"/>' -f $color.ToString().Substring(3)))
            }
        }
        if ($run.FontSize -gt 0) {
            $halfPoints = [int][Math]::Round($run.FontSize * 1.5)
            $properties.Add("<w:sz w:val=`"$halfPoints`"/>")
        }
        $escaped = Get-DocxXmlText $text
        $xmlProperties = if ($properties.Count) { '<w:rPr>' + ($properties -join '') + '</w:rPr>' } else { '' }
        Write-Output ("<w:r>$xmlProperties<w:t xml:space=`"preserve`">$escaped</w:t></w:r>")
        return
    }
    if ($Inline -is [System.Windows.Documents.LineBreak]) {
        Write-Output '<w:r><w:br/></w:r>'
        return
    }
    if ($Inline -is [System.Windows.Documents.InlineUIContainer] -and
        $Inline.Child -is [System.Windows.Controls.Image] -and
        $Inline.Child.Source -is [System.Windows.Media.Imaging.BitmapSource]) {
        $image = $Inline.Child
        $bitmap = [System.Windows.Media.Imaging.BitmapSource]$image.Source
        $width = if ([double]::IsNaN($image.Width) -or $image.Width -le 0) { $bitmap.Width } else { $image.Width }
        $height = if ([double]::IsNaN($image.Height) -or $image.Height -le 0) { $bitmap.Height } else { $image.Height }
        $maxWidth = 640.0
        if ($width -gt $maxWidth) {
            $scale = $maxWidth / $width
            $width *= $scale
            $height *= $scale
        }
        $index = $script:docxImages.Count + 1
        $relationshipId = "rIdImage$index"
        $mediaPath = "word/media/image$index.png"
        $memory = New-Object System.IO.MemoryStream
        try {
            $encoder = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
            $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
            $encoder.Save($memory)
            $script:docxImages.Add([pscustomobject]@{
                RelationshipId = $relationshipId
                MediaPath = $mediaPath
                Bytes = $memory.ToArray()
                WidthEmu = [long][Math]::Round($width * 9525)
                HeightEmu = [long][Math]::Round($height * 9525)
                DrawingId = $index
            })
        }
        finally { $memory.Dispose() }
        $widthEmu = [long][Math]::Round($width * 9525)
        $heightEmu = [long][Math]::Round($height * 9525)
        Write-Output ('<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{0}" cy="{1}"/><wp:docPr id="{2}" name="Picture {2}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{2}" name="image{2}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{3}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{0}" cy="{1}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' -f $widthEmu, $heightEmu, $index, $relationshipId)
        return
    }
    if ($Inline -is [System.Windows.Documents.Span]) {
        foreach ($child in $Inline.Inlines) {
            Get-InlineRuns $child
        }
    }
}

function Get-DocxListNumberId($List) {
    switch ([string]$List.MarkerStyle) {
        'Decimal' { return 2 }
        'LowerLatin' { return 3 }
        'UpperLatin' { return 4 }
        'LowerRoman' { return 5 }
        'UpperRoman' { return 6 }
        default { return 1 }
    }
}

function ConvertTo-DocxTwips([double]$Value) {
    if ([double]::IsNaN($Value) -or [double]::IsInfinity($Value)) { return 0 }
    return [int][Math]::Round($Value * 15)
}

function Convert-ParagraphToDocxXml($Paragraph, [int]$NumberId = 0) {
    $properties = New-Object System.Text.StringBuilder
    if ($Paragraph.KeepTogether) { [void]$properties.Append('<w:keepLines/>') }
    if ($NumberId -gt 0) {
        [void]$properties.Append("<w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$NumberId`"/></w:numPr>")
    }

    $left = ConvertTo-DocxTwips $Paragraph.Margin.Left
    $right = ConvertTo-DocxTwips $Paragraph.Margin.Right
    $firstLine = ConvertTo-DocxTwips $Paragraph.TextIndent
    if ($left -gt 0 -or $right -gt 0 -or $firstLine -ne 0) {
        $indent = '<w:ind'
        if ($left -gt 0) { $indent += " w:left=`"$left`"" }
        if ($right -gt 0) { $indent += " w:right=`"$right`"" }
        if ($firstLine -gt 0) { $indent += " w:firstLine=`"$firstLine`"" }
        elseif ($firstLine -lt 0) { $indent += " w:hanging=`"$([Math]::Abs($firstLine))`"" }
        $indent += '/>'
        [void]$properties.Append($indent)
    }
    $alignment = switch ($Paragraph.TextAlignment) {
        'Center' { 'center' }
        'Right' { 'right' }
        'Justify' { 'both' }
        default { 'left' }
    }
    [void]$properties.Append("<w:jc w:val=`"$alignment`"/>")

    $content = New-Object System.Text.StringBuilder
    foreach ($inline in $Paragraph.Inlines) {
        foreach ($part in (Get-InlineRuns $inline)) { [void]$content.Append($part) }
    }
    return "<w:p><w:pPr>$($properties.ToString())</w:pPr>$($content.ToString())</w:p>"
}

function Convert-TableToDocxXml($Table) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($group in $Table.RowGroups) {
        foreach ($row in $group.Rows) { $rows.Add($row) }
    }
    $columnCount = 0
    foreach ($row in $rows) { $columnCount = [Math]::Max($columnCount, $row.Cells.Count) }
    if ($columnCount -eq 0) { return '<w:p/>' }

    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:color="B7C9D6"/><w:left w:val="single" w:sz="4" w:color="B7C9D6"/><w:bottom w:val="single" w:sz="4" w:color="B7C9D6"/><w:right w:val="single" w:sz="4" w:color="B7C9D6"/><w:insideH w:val="single" w:sz="4" w:color="B7C9D6"/><w:insideV w:val="single" w:sz="4" w:color="B7C9D6"/></w:tblBorders></w:tblPr><w:tblGrid>')
    for ($column = 0; $column -lt $columnCount; $column++) { [void]$xml.Append('<w:gridCol w:w="2880"/>') }
    [void]$xml.Append('</w:tblGrid>')
    foreach ($row in $rows) {
        [void]$xml.Append('<w:tr>')
        foreach ($cell in $row.Cells) {
            [void]$xml.Append('<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>')
            $hasParagraph = $false
            foreach ($block in $cell.Blocks) {
                if ($block -is [System.Windows.Documents.Paragraph]) {
                    [void]$xml.Append((Convert-ParagraphToDocxXml $block))
                    $hasParagraph = $true
                }
                elseif ($block -is [System.Windows.Documents.Table]) {
                    [void]$xml.Append((Convert-TableToDocxXml $block))
                }
            }
            if (-not $hasParagraph) { [void]$xml.Append('<w:p/>') }
            [void]$xml.Append('</w:tc>')
        }
        [void]$xml.Append('</w:tr>')
    }
    [void]$xml.Append('</w:tbl>')
    return $xml.ToString()
}

function Convert-BlockToDocxXml($Block, [int]$NumberId = 0) {
    if ($Block -is [System.Windows.Documents.Paragraph]) {
        return Convert-ParagraphToDocxXml $Block $NumberId
    }
    if ($Block -is [System.Windows.Documents.Table]) {
        return Convert-TableToDocxXml $Block
    }
    if ($Block -is [System.Windows.Documents.List]) {
        $listNumberId = Get-DocxListNumberId $Block
        $xml = New-Object System.Text.StringBuilder
        foreach ($item in $Block.ListItems) {
            foreach ($itemBlock in $item.Blocks) {
                [void]$xml.Append((Convert-BlockToDocxXml $itemBlock $listNumberId))
            }
        }
        return $xml.ToString()
    }
    return ''
}

function Convert-ToDocx([string]$Path) {
    $script:docxImages = New-Object System.Collections.Generic.List[object]
    $body = New-Object System.Text.StringBuilder
    foreach ($block in $script:rtb.Document.Blocks) {
        [void]$body.Append((Convert-BlockToDocxXml $block))
    }
    $pageWidth = ConvertTo-DocxTwips $script:rtb.Document.PageWidth
    $pageHeight = ConvertTo-DocxTwips $script:rtb.Document.PageHeight
    if ($pageWidth -le 0) { $pageWidth = 12240 }
    if ($pageHeight -le 0) { $pageHeight = 15840 }
    $pageMargins = $script:rtb.Document.PagePadding
    $top = ConvertTo-DocxTwips $pageMargins.Top
    $right = ConvertTo-DocxTwips $pageMargins.Right
    $bottom = ConvertTo-DocxTwips $pageMargins.Bottom
    $left = ConvertTo-DocxTwips $pageMargins.Left
    if ($top -le 0) { $top = 1080 }
    if ($right -le 0) { $right = 1080 }
    if ($bottom -le 0) { $bottom = 1080 }
    if ($left -le 0) { $left = 1080 }
    $documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' +
        $body.ToString() +
        "<w:sectPr><w:pgSz w:w=`"$pageWidth`" w:h=`"$pageHeight`"/><w:pgMar w:top=`"$top`" w:right=`"$right`" w:bottom=`"$bottom`" w:left=`"$left`" w:header=`"720`" w:footer=`"720`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'
    $rootRelationships = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    $numberFormats = @(
        @{ Id = 0; NumId = 1; Format = 'bullet'; Text = '•' },
        @{ Id = 1; NumId = 2; Format = 'decimal'; Text = '%1.' },
        @{ Id = 2; NumId = 3; Format = 'lowerLetter'; Text = '%1.' },
        @{ Id = 3; NumId = 4; Format = 'upperLetter'; Text = '%1.' },
        @{ Id = 4; NumId = 5; Format = 'lowerRoman'; Text = '%1.' },
        @{ Id = 5; NumId = 6; Format = 'upperRoman'; Text = '%1.' }
    )
    $numberingXml = New-Object System.Text.StringBuilder
    [void]$numberingXml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">')
    foreach ($format in $numberFormats) {
        [void]$numberingXml.Append(('<w:abstractNum w:abstractNumId="{0}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{1}"/><w:lvlText w:val="{2}"/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' -f $format.Id, $format.Format, $format.Text))
    }
    foreach ($format in $numberFormats) {
        [void]$numberingXml.Append(('<w:num w:numId="{0}"><w:abstractNumId w:val="{1}"/></w:num>' -f $format.NumId, $format.Id))
    }
    [void]$numberingXml.Append('</w:numbering>')

    $documentRelationships = New-Object System.Text.StringBuilder
    [void]$documentRelationships.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>')
    foreach ($image in $script:docxImages) {
        $target = [System.IO.Path]::GetFileName($image.MediaPath)
        [void]$documentRelationships.Append(('<Relationship Id="{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{1}"/>' -f $image.RelationshipId, $target))
    }
    [void]$documentRelationships.Append('</Relationships>')

    $entries = [ordered]@{
        '[Content_Types].xml' = $contentTypes
        '_rels/.rels' = $rootRelationships
        'word/document.xml' = $documentXml
        'word/_rels/document.xml.rels' = $documentRelationships.ToString()
        'word/numbering.xml' = $numberingXml.ToString()
    }
    $fileStream = [System.IO.File]::Create($Path)
    try {
        $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            foreach ($entryName in $entries.Keys) {
                $entry = $archive.CreateEntry($entryName)
                $entryStream = $entry.Open()
                try {
                    $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes([string]$entries[$entryName])
                    $entryStream.Write($bytes, 0, $bytes.Length)
                }
                finally { $entryStream.Dispose() }
            }
            foreach ($image in $script:docxImages) {
                $entry = $archive.CreateEntry($image.MediaPath)
                $entryStream = $entry.Open()
                try { $entryStream.Write($image.Bytes, 0, $image.Bytes.Length) }
                finally { $entryStream.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $fileStream.Dispose() }
}

function Convert-DocxTargetToPackagePath([string]$BasePart, [string]$Target) {
    if ($Target.StartsWith('/')) { return [System.Uri]::UnescapeDataString($Target.TrimStart('/')) }
    $baseUri = [System.Uri]::new([System.Uri]::new('http://package/'), $BasePart)
    $resolved = [System.Uri]::new($baseUri, $Target)
    return [System.Uri]::UnescapeDataString($resolved.AbsolutePath.TrimStart('/'))
}

function Read-DocxXmlPart($Archive, [string]$PartName) {
    $entry = $Archive.GetEntry($PartName)
    if (-not $entry) { return $null }
    $document = New-Object System.Xml.XmlDocument
    $document.XmlResolver = $null
    $stream = $entry.Open()
    try { $document.Load($stream) }
    finally { $stream.Dispose() }
    return $document
}

function Get-DocxRelationships($Archive, [string]$PartName) {
    $directory = [System.IO.Path]::GetDirectoryName($PartName).Replace('\', '/')
    $fileName = [System.IO.Path]::GetFileName($PartName)
    $relationshipPart = if ($directory) { "$directory/_rels/$fileName.rels" } else { "_rels/$fileName.rels" }
    $relationshipDocument = Read-DocxXmlPart $Archive $relationshipPart
    $relationships = @{}
    if (-not $relationshipDocument) { return $relationships }
    $relationshipNamespace = New-Object System.Xml.XmlNamespaceManager($relationshipDocument.NameTable)
    $relationshipNamespace.AddNamespace('rel', 'http://schemas.openxmlformats.org/package/2006/relationships')
    foreach ($relationship in $relationshipDocument.SelectNodes('/rel:Relationships/rel:Relationship', $relationshipNamespace)) {
        if ($relationship.GetAttribute('TargetMode') -eq 'External') { continue }
        $id = $relationship.GetAttribute('Id')
        $relationships[$id] = [pscustomobject]@{
            Type = $relationship.GetAttribute('Type')
            Path = Convert-DocxTargetToPackagePath $PartName $relationship.GetAttribute('Target')
        }
    }
    return $relationships
}

function Add-DocxRun([System.Windows.Documents.Paragraph]$Paragraph, [string]$Text, $RunProperties, [bool]$IsHyperlink = $false) {
    if ([string]::IsNullOrEmpty($Text)) { return }
    $run = New-Object System.Windows.Documents.Run($Text)
    if ($IsHyperlink) {
        $run.Foreground = [System.Windows.Media.Brushes]::Blue
        $run.TextDecorations = [System.Windows.TextDecorations]::Underline
    }
    if ($RunProperties) {
        $bold = $RunProperties.SelectSingleNode('./w:b', $script:docxNamespace)
        if ($bold -and $bold.GetAttribute('val', $script:docxNamespace.LookupNamespace('w')) -notin @('0', 'false', 'off')) {
            $run.FontWeight = [System.Windows.FontWeights]::Bold
        }
        $italic = $RunProperties.SelectSingleNode('./w:i', $script:docxNamespace)
        if ($italic -and $italic.GetAttribute('val', $script:docxNamespace.LookupNamespace('w')) -notin @('0', 'false', 'off')) {
            $run.FontStyle = [System.Windows.FontStyles]::Italic
        }
        $underline = $RunProperties.SelectSingleNode('./w:u', $script:docxNamespace)
        if ($underline -and $underline.GetAttribute('val', $script:docxNamespace.LookupNamespace('w')) -ne 'none') {
            $run.TextDecorations = [System.Windows.TextDecorations]::Underline
        }
        $fontNode = $RunProperties.SelectSingleNode('./w:rFonts', $script:docxNamespace)
        if ($fontNode) {
            $fontName = $fontNode.GetAttribute('eastAsia', $script:docxNamespace.LookupNamespace('w'))
            if (-not $fontName) { $fontName = $fontNode.GetAttribute('ascii', $script:docxNamespace.LookupNamespace('w')) }
            if (-not $fontName) { $fontName = $fontNode.GetAttribute('hAnsi', $script:docxNamespace.LookupNamespace('w')) }
            if ($fontName) { $run.FontFamily = New-Object System.Windows.Media.FontFamily($fontName) }
        }
        $sizeNode = $RunProperties.SelectSingleNode('./w:sz', $script:docxNamespace)
        if ($sizeNode) {
            $size = 0.0
            if ([double]::TryParse($sizeNode.GetAttribute('val', $script:docxNamespace.LookupNamespace('w')), [ref]$size) -and $size -gt 0) {
                $run.FontSize = $size / 2 * (96.0 / 72.0)
            }
        }
        $colorNode = $RunProperties.SelectSingleNode('./w:color', $script:docxNamespace)
        if ($colorNode) {
            $colorValue = $colorNode.GetAttribute('val', $script:docxNamespace.LookupNamespace('w'))
            if ($colorValue -match '^[0-9A-Fa-f]{6}$') {
                $run.Foreground = (New-Object System.Windows.Media.BrushConverter).ConvertFromString("#$colorValue")
            }
        }
        $highlightNode = $RunProperties.SelectSingleNode('./w:highlight', $script:docxNamespace)
        if ($highlightNode) {
            $highlightColor = $highlightNode.GetAttribute('val', $script:docxNamespace.LookupNamespace('w'))
            $highlightMap = @{ yellow = '#FFFF00'; green = '#00FF00'; cyan = '#00FFFF'; magenta = '#FF00FF'; blue = '#0000FF'; red = '#FF0000'; darkBlue = '#000080'; darkCyan = '#008080'; darkGreen = '#008000'; darkMagenta = '#800080'; darkRed = '#800000'; darkYellow = '#808000'; darkGray = '#808080'; lightGray = '#C0C0C0'; black = '#000000'; white = '#FFFFFF' }
            if ($highlightMap.ContainsKey($highlightColor)) {
                $run.Background = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($highlightMap[$highlightColor])
            }
        }
    }
    $Paragraph.Inlines.Add($run)
}

function Import-DocxImage($Drawing, $Archive, $Relationships) {
    $blip = $Drawing.SelectSingleNode('.//a:blip', $script:docxNamespace)
    if (-not $blip) { return $null }
    $relationshipId = $blip.GetAttribute('embed', $script:docxNamespace.LookupNamespace('r'))
    if (-not $relationshipId -or -not $Relationships.ContainsKey($relationshipId)) { return $null }
    $entry = $Archive.GetEntry($Relationships[$relationshipId].Path)
    if (-not $entry) { return $null }
    $stream = $entry.Open()
    $memory = New-Object System.IO.MemoryStream
    try {
        $stream.CopyTo($memory)
        $memory.Position = 0
        $bitmap = New-Object System.Windows.Media.Imaging.BitmapImage
        $bitmap.BeginInit()
        $bitmap.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bitmap.StreamSource = $memory
        $bitmap.EndInit()
        $bitmap.Freeze()
    }
    finally { $stream.Dispose(); $memory.Dispose() }

    $extent = $Drawing.SelectSingleNode('.//wp:extent', $script:docxNamespace)
    $width = $bitmap.Width
    $height = $bitmap.Height
    if ($extent) {
        $cx = 0.0
        $cy = 0.0
        if ([double]::TryParse($extent.GetAttribute('cx'), [ref]$cx) -and $cx -gt 0) { $width = $cx / 9525 }
        if ([double]::TryParse($extent.GetAttribute('cy'), [ref]$cy) -and $cy -gt 0) { $height = $cy / 9525 }
    }
    $image = New-Object System.Windows.Controls.Image
    $image.Source = $bitmap
    $image.Width = [Math]::Min($width, 640)
    $image.Height = $height * ($image.Width / $width)
    $image.Stretch = [System.Windows.Media.Stretch]::Uniform
    return (New-Object System.Windows.Documents.InlineUIContainer($image))
}

function Import-DocxParagraph($ParagraphNode, $Relationships, $Archive) {
    $paragraph = New-Object System.Windows.Documents.Paragraph
    $properties = $ParagraphNode.SelectSingleNode('./w:pPr', $script:docxNamespace)
    if ($properties) {
        $alignment = $properties.SelectSingleNode('./w:jc', $script:docxNamespace)
        if ($alignment) {
            switch ($alignment.GetAttribute('val', $script:docxNamespace.LookupNamespace('w'))) {
                'center' { $paragraph.TextAlignment = [System.Windows.TextAlignment]::Center }
                'right' { $paragraph.TextAlignment = [System.Windows.TextAlignment]::Right }
                'both' { $paragraph.TextAlignment = [System.Windows.TextAlignment]::Justify }
            }
        }
        $indent = $properties.SelectSingleNode('./w:ind', $script:docxNamespace)
        if ($indent) {
            foreach ($name in @('left', 'right')) {
                $value = 0.0
                if ([double]::TryParse($indent.GetAttribute($name, $script:docxNamespace.LookupNamespace('w')), [ref]$value)) {
                    if ($name -eq 'left') { $paragraph.Margin = New-Object System.Windows.Thickness(($value / 15), 0, $paragraph.Margin.Right, $paragraph.Margin.Bottom) }
                    else { $paragraph.Margin = New-Object System.Windows.Thickness($paragraph.Margin.Left, $paragraph.Margin.Top, ($value / 15), $paragraph.Margin.Bottom) }
                }
            }
            $firstLine = 0.0
            if ([double]::TryParse($indent.GetAttribute('firstLine', $script:docxNamespace.LookupNamespace('w')), [ref]$firstLine)) {
                $paragraph.TextIndent = $firstLine / 15
            }
            else {
                $hanging = 0.0
                if ([double]::TryParse($indent.GetAttribute('hanging', $script:docxNamespace.LookupNamespace('w')), [ref]$hanging)) {
                    $paragraph.TextIndent = -$hanging / 15
                }
            }
        }
        $style = $properties.SelectSingleNode('./w:pStyle', $script:docxNamespace)
        if ($style) {
            switch ($style.GetAttribute('val', $script:docxNamespace.LookupNamespace('w'))) {
                'Title' { $paragraph.FontSize = 36; $paragraph.FontWeight = [System.Windows.FontWeights]::Bold; $paragraph.Margin = New-Object System.Windows.Thickness(0, 0, 0, 18) }
                'Subtitle' { $paragraph.FontSize = 22; $paragraph.FontStyle = [System.Windows.FontStyles]::Italic }
                'Heading1' { $paragraph.FontSize = 28; $paragraph.FontWeight = [System.Windows.FontWeights]::Bold }
                'Heading2' { $paragraph.FontSize = 24; $paragraph.FontWeight = [System.Windows.FontWeights]::Bold }
                'Heading3' { $paragraph.FontSize = 20; $paragraph.FontWeight = [System.Windows.FontWeights]::Bold }
            }
        }
    }
    foreach ($node in $ParagraphNode.SelectNodes('.//w:r | .//w:drawing | .//w:pict', $script:docxNamespace)) {
        switch ($node.LocalName) {
            'r' {
                if ($node.SelectSingleNode('ancestor::w:del', $script:docxNamespace)) { continue }
                $runProperties = $node.SelectSingleNode('./w:rPr', $script:docxNamespace)
                $isHyperlink = $null -ne $node.SelectSingleNode('ancestor::w:hyperlink', $script:docxNamespace)
                foreach ($textNode in $node.SelectNodes('./w:t | ./w:tab | ./w:br | ./w:cr | ./w:noBreakHyphen | ./w:softHyphen', $script:docxNamespace)) {
                    switch ($textNode.LocalName) {
                        't' { Add-DocxRun $paragraph $textNode.InnerText $runProperties $isHyperlink }
                        'tab' { Add-DocxRun $paragraph '    ' $runProperties $isHyperlink }
                        'br' { $paragraph.Inlines.Add((New-Object System.Windows.Documents.LineBreak)) }
                        'cr' { $paragraph.Inlines.Add((New-Object System.Windows.Documents.LineBreak)) }
                        'noBreakHyphen' { Add-DocxRun $paragraph ([string][char]0x2011) $runProperties $isHyperlink }
                        'softHyphen' { Add-DocxRun $paragraph ([string][char]0x00AD) $runProperties $isHyperlink }
                    }
                }
            }
            'drawing' {
                $imageInline = Import-DocxImage $node $Archive $Relationships
                if ($imageInline) { $paragraph.Inlines.Add($imageInline) }
                else { Add-DocxRun $paragraph '[Image]' $null }
            }
            'pict' { Add-DocxRun $paragraph '[Image]' $null }
        }
    }
    return $paragraph
}

function Import-DocxTable($TableNode, $Relationships, $Archive) {
    $table = New-Object System.Windows.Documents.Table
    $table.CellSpacing = 0
    $table.BorderBrush = [System.Windows.Media.Brushes]::LightGray
    $table.BorderThickness = New-Object System.Windows.Thickness(0.5)
    $group = New-Object System.Windows.Documents.TableRowGroup
    foreach ($rowNode in $TableNode.SelectNodes('./w:tr', $script:docxNamespace)) {
        $row = New-Object System.Windows.Documents.TableRow
        foreach ($cellNode in $rowNode.SelectNodes('./w:tc', $script:docxNamespace)) {
            $cell = New-Object System.Windows.Documents.TableCell
            $cell.BorderBrush = [System.Windows.Media.Brushes]::LightGray
            $cell.BorderThickness = New-Object System.Windows.Thickness(0.5)
            $cell.Padding = New-Object System.Windows.Thickness(4)
            $cell.Blocks.Clear()
            foreach ($paragraphNode in $cellNode.SelectNodes('./w:p', $script:docxNamespace)) {
                $cell.Blocks.Add((Import-DocxParagraph $paragraphNode $Relationships $Archive))
            }
            if ($cell.Blocks.Count -eq 0) { $cell.Blocks.Add((New-Object System.Windows.Documents.Paragraph)) }
            $row.Cells.Add($cell)
        }
        $group.Rows.Add($row)
    }
    if ($group.Rows.Count -gt 0) { $table.RowGroups.Add($group) }
    $maxColumns = 0
    foreach ($row in $group.Rows) { $maxColumns = [Math]::Max($maxColumns, $row.Cells.Count) }
    for ($column = 0; $column -lt $maxColumns; $column++) {
        $table.Columns.Add((New-Object System.Windows.Documents.TableColumn))
    }
    return $table
}

function Get-DocxBodyBlockNodes($ParentNode, [string]$WordNamespace) {
    foreach ($child in $ParentNode.ChildNodes) {
        if ($child.NodeType -ne [System.Xml.XmlNodeType]::Element -or $child.LocalName -eq 'sectPr') { continue }
        if ($child.NamespaceURI -eq $WordNamespace -and $child.LocalName -in @('p', 'tbl')) {
            Write-Output $child
            continue
        }
        foreach ($nested in (Get-DocxBodyBlockNodes $child $WordNamespace)) {
            Write-Output $nested
        }
    }
}

function Import-Docx([string]$Path) {
    $fileStream = [System.IO.File]::Open(
        $Path,
        [System.IO.FileMode]::Open,
        [System.IO.FileAccess]::Read,
        [System.IO.FileShare]::ReadWrite
    )
    $archive = $null
    try {
        try {
            $archive = New-Object System.IO.Compression.ZipArchive(
                $fileStream,
                [System.IO.Compression.ZipArchiveMode]::Read,
                $false
            )
        }
        catch [System.IO.InvalidDataException] {
            throw "此文件不是可读取的 DOCX 文档（它可能已加密，或扩展名与实际格式不符）：$($_.Exception.Message)"
        }
        $rootRelationships = Read-DocxXmlPart $archive '_rels/.rels'
        $documentPart = 'word/document.xml'
        if ($rootRelationships) {
            $rootNs = New-Object System.Xml.XmlNamespaceManager($rootRelationships.NameTable)
            $rootNs.AddNamespace('rel', 'http://schemas.openxmlformats.org/package/2006/relationships')
            $mainRelationship = $null
            foreach ($candidate in $rootRelationships.SelectNodes('/rel:Relationships/rel:Relationship', $rootNs)) {
                if ($candidate.GetAttribute('Type') -match '/relationships/officeDocument$') {
                    $mainRelationship = $candidate
                    break
                }
            }
            if ($mainRelationship) { $documentPart = Convert-DocxTargetToPackagePath '' $mainRelationship.GetAttribute('Target') }
        }
        $xmlDocument = Read-DocxXmlPart $archive $documentPart
        if (-not $xmlDocument) { throw '该 DOCX 文件缺少主文档 XML。' }
        $script:docxNamespace = New-Object System.Xml.XmlNamespaceManager($xmlDocument.NameTable)
        $wordNamespace = $xmlDocument.DocumentElement.NamespaceURI
        if (-not $wordNamespace) { $wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' }
        $script:docxNamespace.AddNamespace('w', $wordNamespace)
        $script:docxNamespace.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $script:docxNamespace.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $script:docxNamespace.AddNamespace('wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing')
        $relationships = Get-DocxRelationships $archive $documentPart
        $numberFormats = @{}
        foreach ($relationshipId in $relationships.Keys) {
            if ($relationships[$relationshipId].Type -match '/numbering$') {
                $numberingDocument = Read-DocxXmlPart $archive $relationships[$relationshipId].Path
                if ($numberingDocument) {
                    $numNs = New-Object System.Xml.XmlNamespaceManager($numberingDocument.NameTable)
                    $numNs.AddNamespace('w', $numberingDocument.DocumentElement.NamespaceURI)
                    $abstractFormats = @{}
                    foreach ($abstract in $numberingDocument.SelectNodes('/w:numbering/w:abstractNum', $numNs)) {
                        $format = $abstract.SelectSingleNode('./w:lvl[@w:ilvl="0"]/w:numFmt', $numNs)
                        if ($format) { $abstractFormats[$abstract.GetAttribute('abstractNumId', $numNs.LookupNamespace('w'))] = $format.GetAttribute('val', $numNs.LookupNamespace('w')) }
                    }
                    foreach ($number in $numberingDocument.SelectNodes('/w:numbering/w:num', $numNs)) {
                        $abstractId = $number.SelectSingleNode('./w:abstractNumId', $numNs)
                        if ($abstractId) {
                            $abstractValue = $abstractId.GetAttribute('val', $numNs.LookupNamespace('w'))
                            if ($abstractFormats.ContainsKey($abstractValue)) {
                                $numberFormats[$number.GetAttribute('numId', $numNs.LookupNamespace('w'))] = $abstractFormats[$abstractValue]
                            }
                        }
                    }
                }
            }
        }

        $document = New-Object System.Windows.Documents.FlowDocument
        $document.PageWidth = 816
        $document.PageHeight = 1056
        $document.PagePadding = New-Object System.Windows.Thickness(72)
        $document.FontSize = 16
        $body = $null
        foreach ($child in $xmlDocument.DocumentElement.ChildNodes) {
            if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element -and $child.LocalName -eq 'body') {
                $body = $child
                break
            }
        }
        if (-not $body) { $body = $xmlDocument.SelectSingleNode("//*[local-name()='body']") }
        if ($body) {
            $wordNamespace = $body.NamespaceURI
            if ($wordNamespace) { $script:docxNamespace.AddNamespace('w', $wordNamespace) }
        }
        $sourceNode = if ($body) { $body } else { $xmlDocument.DocumentElement }
        $bodyBlocks = @(Get-DocxBodyBlockNodes $sourceNode $wordNamespace)
        if ($bodyBlocks.Count -eq 0) {
            throw "主文档部件 $documentPart 中没有可读取的段落或表格内容。"
        }
        $section = if ($body) { $body.SelectSingleNode('./w:sectPr', $script:docxNamespace) } else { $null }
        if ($section) {
            $pageSize = $section.SelectSingleNode('./w:pgSz', $script:docxNamespace)
            if ($pageSize) {
                $pageWidth = 0.0; $pageHeight = 0.0
                if ([double]::TryParse($pageSize.GetAttribute('w', $script:docxNamespace.LookupNamespace('w')), [ref]$pageWidth) -and $pageWidth -gt 0) { $document.PageWidth = $pageWidth / 15 }
                if ([double]::TryParse($pageSize.GetAttribute('h', $script:docxNamespace.LookupNamespace('w')), [ref]$pageHeight) -and $pageHeight -gt 0) { $document.PageHeight = $pageHeight / 15 }
            }
            $pageMargins = $section.SelectSingleNode('./w:pgMar', $script:docxNamespace)
            if ($pageMargins) {
                $margins = @(72, 72, 72, 72)
                $names = @('top', 'right', 'bottom', 'left')
                for ($index = 0; $index -lt $names.Length; $index++) {
                    $margin = 0.0
                    if ([double]::TryParse($pageMargins.GetAttribute($names[$index], $script:docxNamespace.LookupNamespace('w')), [ref]$margin)) {
                        $margins[$index] = $margin / 15
                    }
                }
                $document.PagePadding = New-Object System.Windows.Thickness($margins[3], $margins[0], $margins[1], $margins[2])
            }
        }
        $activeList = $null
        $activeListId = ''
        foreach ($child in $bodyBlocks) {
            switch ($child.LocalName) {
                'p' {
                    $numId = ''
                    $numIdNode = $child.SelectSingleNode('./w:pPr/w:numPr/w:numId', $script:docxNamespace)
                    if ($numIdNode) { $numId = $numIdNode.GetAttribute('val', $script:docxNamespace.LookupNamespace('w')) }
                    $paragraph = Import-DocxParagraph $child $relationships $archive
                    if ($numId -and $numberFormats.ContainsKey($numId)) {
                        if (-not $activeList -or $activeListId -ne $numId) {
                            $activeList = New-Object System.Windows.Documents.List
                            $format = $numberFormats[$numId]
                            switch ($format) {
                                'decimal' { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::Decimal }
                                'lowerLetter' { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::LowerLatin }
                                'upperLetter' { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::UpperLatin }
                                'lowerRoman' { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::LowerRoman }
                                'upperRoman' { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::UpperRoman }
                                default { $activeList.MarkerStyle = [System.Windows.TextMarkerStyle]::Disc }
                            }
                            $document.Blocks.Add($activeList)
                            $activeListId = $numId
                        }
                        $item = New-Object System.Windows.Documents.ListItem
                        $item.Blocks.Add($paragraph)
                        $activeList.ListItems.Add($item)
                    }
                    else {
                        $activeList = $null
                        $activeListId = ''
                        $document.Blocks.Add($paragraph)
                    }
                }
                'tbl' {
                    $activeList = $null
                    $activeListId = ''
                    $document.Blocks.Add((Import-DocxTable $child $relationships $archive))
                }
            }
        }
        if ($document.Blocks.Count -eq 0) { $document.Blocks.Add((New-Object System.Windows.Documents.Paragraph)) }
        $script:rtb.Document = $document
    }
    finally {
        if ($archive) { $archive.Dispose() }
        $fileStream.Dispose()
    }
}

function Open-Document([string]$Path) {
    $script:isLoading = $true
    try {
        $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
        switch ($extension) {
            '.rtf' { Open-Rtf $Path }
            '.wrp' {
                $content = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
                $prefix = "WRP-TEXT/1`n"
                if (-not $content.StartsWith($prefix)) { throw '这不是受支持的 WRP-text 文件。' }
                $rtf = [System.Text.Encoding]::ASCII.GetString(
                    [System.Convert]::FromBase64String($content.Substring($prefix.Length).Trim())
                )
                Set-RtfText $rtf
            }
            '.docx' { Import-Docx $Path }
            default { throw "不支持的文件格式：$extension" }
        }
        $script:currentPath = $Path
        $script:isDirty = $false
        Update-WindowTitle
    }
    finally { $script:isLoading = $false }
}

function Save-Document([string]$Path) {
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    switch ($extension) {
        '.rtf' {
            $range = New-Object System.Windows.Documents.TextRange(
                $script:rtb.Document.ContentStart,
                $script:rtb.Document.ContentEnd
            )
            $stream = [System.IO.File]::Create($Path)
            try { $range.Save($stream, [System.Windows.DataFormats]::Rtf) }
            finally { $stream.Dispose() }
        }
        '.wrp' {
            $rtf = Get-RtfText
            $encoded = [System.Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes($rtf))
            [System.IO.File]::WriteAllText($Path, "WRP-TEXT/1`n$encoded", (New-Object System.Text.UTF8Encoding($false)))
        }
        '.docx' { Convert-ToDocx $Path }
        default { throw "不支持的文件格式：$extension" }
    }
    $script:currentPath = $Path
    $script:isDirty = $false
    Update-WindowTitle
}

function Save-As {
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Title = '保存 WRP-text 文档'
    $dialog.Filter = 'WRP-text 文档 (*.wrp)|*.wrp|Word 文档 (*.docx)|*.docx|RTF 文档 (*.rtf)|*.rtf'
    $dialog.FilterIndex = 1
    $dialog.DefaultExt = '.wrp'
    $dialog.AddExtension = $false
    $dialog.FileName = if ($script:currentPath) { [System.IO.Path]::GetFileNameWithoutExtension($script:currentPath) } else { '未命名' }
    if ($dialog.ShowDialog($script:window) -ne $true) { return $false }
    $path = $dialog.FileName
    $extension = [System.IO.Path]::GetExtension($path)
    if (-not $extension) {
        $extension = switch ($dialog.FilterIndex) { 2 { '.docx' } 3 { '.rtf' } default { '.wrp' } }
        $path += $extension
    }
    Save-Document $path
    return $true
}

function Confirm-PendingChanges {
    if (-not $script:isDirty) { return $true }
    $choice = [System.Windows.MessageBox]::Show(
        '文档有未保存的更改。是否先选择格式并保存？',
        'WRP-text',
        [System.Windows.MessageBoxButton]::YesNoCancel,
        [System.Windows.MessageBoxImage]::Warning
    )
    if ($choice -eq [System.Windows.MessageBoxResult]::No) { return $true }
    if ($choice -eq [System.Windows.MessageBoxResult]::Cancel) { return $false }
    try { return (Save-As) }
    catch {
        [System.Windows.MessageBox]::Show("保存失败：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null
        return $false
    }
}

function Request-NewDocument {
    if (Confirm-PendingChanges) { New-Document }
}

function Open-Dialog {
    if (-not (Confirm-PendingChanges)) { return }
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = '打开文档'
    $dialog.Filter = '支持的文档 (*.docx;*.rtf;*.wrp)|*.docx;*.rtf;*.wrp|Word 文档 (*.docx)|*.docx|RTF 文档 (*.rtf)|*.rtf|WRP-text 文档 (*.wrp)|*.wrp'
    if ($dialog.ShowDialog($script:window) -eq $true) {
        try { Open-Document $dialog.FileName }
        catch { [System.Windows.MessageBox]::Show("无法打开文档：`n$($_.Exception.GetBaseException().Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
    }
}

function Execute-EditCommand([string]$Command) {
    $selection = $script:rtb.Selection
    switch ($Command) {
        'Bold' { [System.Windows.Documents.EditingCommands]::ToggleBold.Execute($null, $script:rtb) }
        'Italic' { [System.Windows.Documents.EditingCommands]::ToggleItalic.Execute($null, $script:rtb) }
        'Underline' { [System.Windows.Documents.EditingCommands]::ToggleUnderline.Execute($null, $script:rtb) }
        'AlignLeft' { $selection.ApplyPropertyValue([System.Windows.Documents.Paragraph]::TextAlignmentProperty, [System.Windows.TextAlignment]::Left) }
        'AlignCenter' { $selection.ApplyPropertyValue([System.Windows.Documents.Paragraph]::TextAlignmentProperty, [System.Windows.TextAlignment]::Center) }
        'AlignRight' { $selection.ApplyPropertyValue([System.Windows.Documents.Paragraph]::TextAlignmentProperty, [System.Windows.TextAlignment]::Right) }
        'Bullets' { [System.Windows.Documents.EditingCommands]::ToggleBullets.Execute($null, $script:rtb) }
    }
    $script:rtb.Focus() | Out-Null
}

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="WRP-text" Width="1100" Height="820" MinWidth="760" MinHeight="560"
        WindowStartupLocation="CenterScreen" Background="#F3F4F6">
  <DockPanel>
    <Menu DockPanel.Dock="Top" Background="#FFFFFF">
      <MenuItem Header="文件(_F)">
        <MenuItem Header="新建(_N)" Name="NewMenu"/>
        <MenuItem Header="打开(_O)..." Name="OpenMenu"/>
        <Separator/>
        <MenuItem Header="保存(_S)" Name="SaveMenu"/>
        <MenuItem Header="另存为..." Name="SaveAsMenu"/>
        <Separator/>
        <MenuItem Header="退出" Name="ExitMenu"/>
      </MenuItem>
      <MenuItem Header="编辑(_E)">
          <MenuItem Header="撤销" Name="UndoMenu"/>
          <MenuItem Header="重做" Name="RedoMenu"/>
        <Separator/>
          <MenuItem Header="剪切" Name="CutMenu"/>
          <MenuItem Header="复制" Name="CopyMenu"/>
          <MenuItem Header="粘贴" Name="PasteMenu"/>
      </MenuItem>
      <MenuItem Header="格式(_M)">
        <MenuItem Header="加粗" Name="BoldMenu"/>
        <MenuItem Header="斜体" Name="ItalicMenu"/>
        <MenuItem Header="下划线" Name="UnderlineMenu"/>
        <Separator/>
        <MenuItem Header="项目符号" Name="BulletsMenu"/>
      </MenuItem>
      <MenuItem Header="帮助(_H)">
        <MenuItem Header="关于 WRP-text" Name="AboutMenu"/>
      </MenuItem>
    </Menu>
    <Border DockPanel.Dock="Top" Background="White" BorderBrush="#D9DDE3" BorderThickness="0,1,0,1" Padding="8">
      <WrapPanel VerticalAlignment="Center">
        <Button Name="NewButton" Content="新建" Padding="12,5" Margin="2"/>
        <Button Name="OpenButton" Content="打开" Padding="12,5" Margin="2"/>
        <Button Name="SaveButton" Content="保存" Padding="12,5" Margin="2"/>
        <Separator Width="1" Margin="8,2" Background="#D0D0D0"/>
        <ComboBox Name="FontBox" Width="145" Height="28" Margin="2" IsEditable="True" Text="等线"/>
        <ComboBox Name="SizeBox" Width="62" Height="28" Margin="2" IsEditable="True" Text="12"/>
        <Button Name="BoldButton" Content="B" FontWeight="Bold" Padding="11,4" Margin="2" ToolTip="加粗 (Ctrl+B)"/>
        <Button Name="ItalicButton" Content="I" FontStyle="Italic" Padding="11,4" Margin="2" ToolTip="斜体 (Ctrl+I)"/>
        <Button Name="UnderlineButton" Content="U" Padding="11,4" Margin="2" ToolTip="下划线 (Ctrl+U)"/>
        <Separator Width="1" Margin="8,2" Background="#D0D0D0"/>
        <Button Name="LeftButton" Content="左对齐" Padding="9,4" Margin="2"/>
        <Button Name="CenterButton" Content="居中" Padding="9,4" Margin="2"/>
        <Button Name="RightButton" Content="右对齐" Padding="9,4" Margin="2"/>
        <Button Name="BulletsButton" Content="• 列表" Padding="9,4" Margin="2"/>
      </WrapPanel>
    </Border>
    <Border Background="#E9EBEF" Padding="22">
      <ScrollViewer HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto">
        <RichTextBox Name="Editor" Width="816" MinHeight="1056" HorizontalAlignment="Center"
                     Background="White" BorderBrush="#D0D3D8" BorderThickness="1"
                     Padding="0" VerticalScrollBarVisibility="Hidden" AcceptsTab="True"
                     FontFamily="等线" FontSize="16" SpellCheck.IsEnabled="True"/>
      </ScrollViewer>
    </Border>
    <StatusBar DockPanel.Dock="Bottom" Background="White">
      <StatusBarItem><TextBlock Text="WRP-text 文档编辑器"/></StatusBarItem>
      <Separator/>
      <StatusBarItem><TextBlock Text="支持：.docx  ·  .rtf  ·  .wrp"/></StatusBarItem>
      <StatusBarItem HorizontalAlignment="Right"><TextBlock Text="Ctrl+S 保存  |  Ctrl+O 打开"/></StatusBarItem>
    </StatusBar>
  </DockPanel>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader([xml]$xaml)
$script:window = [Windows.Markup.XamlReader]::Load($reader)
$iconPath = Join-Path $PSScriptRoot 'WRP-text.ico'
if (Test-Path -LiteralPath $iconPath) {
    $iconUri = [System.Uri]::new($iconPath)
    $iconDecoder = [System.Windows.Media.Imaging.IconBitmapDecoder]::new(
        $iconUri,
        [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat,
        [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    )
    $script:window.Icon = $iconDecoder.Frames[0]
}
$script:rtb = $script:window.FindName('Editor')
$script:rtb.Document.PageWidth = 816
$script:rtb.Document.PageHeight = 1056
$script:rtb.Document.PagePadding = New-Object System.Windows.Thickness(72)
$script:rtb.Document.FontFamily = New-Object System.Windows.Media.FontFamily('等线')
$script:rtb.Document.FontSize = 16
$script:rtb.Document.Blocks.Add((New-Object System.Windows.Documents.Paragraph))
$script:rtb.Add_TextChanged({ Set-DocumentDirty })

$script:fontBox = $script:window.FindName('FontBox')
foreach ($fontName in @('等线', '宋体', '黑体', '微软雅黑', '仿宋', '楷体', 'Arial', 'Calibri', 'Times New Roman')) {
    [void]$script:fontBox.Items.Add($fontName)
}
$script:fontBox.Add_SelectionChanged({
    if ($script:fontBox.SelectedItem) {
        $script:rtb.Selection.ApplyPropertyValue([System.Windows.Documents.TextElement]::FontFamilyProperty,
            (New-Object System.Windows.Media.FontFamily([string]$script:fontBox.SelectedItem)))
        $script:rtb.Focus() | Out-Null
    }
})
$script:fontBox.Add_KeyDown({
    if ($_.Key -eq [System.Windows.Input.Key]::Enter -and $script:fontBox.Text) {
        $script:rtb.Selection.ApplyPropertyValue([System.Windows.Documents.TextElement]::FontFamilyProperty,
            (New-Object System.Windows.Media.FontFamily($script:fontBox.Text)))
        $script:rtb.Focus() | Out-Null
    }
})
$script:sizeBox = $script:window.FindName('SizeBox')
foreach ($size in @(8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72)) {
    [void]$script:sizeBox.Items.Add([string]$size)
}
$script:sizeBox.Add_SelectionChanged({
    $fontSize = 0.0
    if ([double]::TryParse([string]$script:sizeBox.SelectedItem, [ref]$fontSize) -and $fontSize -gt 0 -and $fontSize -le 200) {
        $script:rtb.Selection.ApplyPropertyValue([System.Windows.Documents.TextElement]::FontSizeProperty, $fontSize * (96.0 / 72.0))
        $script:rtb.Focus() | Out-Null
    }
})
$script:sizeBox.Add_KeyDown({
    if ($_.Key -eq [System.Windows.Input.Key]::Enter) {
        $fontSize = 0.0
        if ([double]::TryParse($script:sizeBox.Text, [ref]$fontSize) -and $fontSize -gt 0 -and $fontSize -le 200) {
            $script:rtb.Selection.ApplyPropertyValue([System.Windows.Documents.TextElement]::FontSizeProperty, $fontSize * (96.0 / 72.0))
            $script:rtb.Focus() | Out-Null
        }
    }
})

$script:window.FindName('NewButton').Add_Click({ Request-NewDocument })
$script:window.FindName('NewMenu').Add_Click({ Request-NewDocument })
$script:window.FindName('OpenButton').Add_Click({ Open-Dialog })
$script:window.FindName('OpenMenu').Add_Click({ Open-Dialog })
$script:window.FindName('SaveButton').Add_Click({
    try {
        if ($script:currentPath) { Save-Document $script:currentPath }
        else { [void](Save-As) }
    }
    catch { [System.Windows.MessageBox]::Show("保存失败：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
})
$script:window.FindName('SaveMenu').Add_Click({
    try {
        if ($script:currentPath) { Save-Document $script:currentPath }
        else { [void](Save-As) }
    }
    catch { [System.Windows.MessageBox]::Show("保存失败：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
})
$script:window.FindName('SaveAsMenu').Add_Click({
    try { [void](Save-As) }
    catch { [System.Windows.MessageBox]::Show("保存失败：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
})
$script:window.FindName('ExitMenu').Add_Click({ $script:window.Close() })
$script:window.FindName('BoldButton').Add_Click({ Execute-EditCommand 'Bold'; Set-DocumentDirty })
$script:window.FindName('ItalicButton').Add_Click({ Execute-EditCommand 'Italic'; Set-DocumentDirty })
$script:window.FindName('UnderlineButton').Add_Click({ Execute-EditCommand 'Underline'; Set-DocumentDirty })
$script:window.FindName('LeftButton').Add_Click({ Execute-EditCommand 'AlignLeft'; Set-DocumentDirty })
$script:window.FindName('CenterButton').Add_Click({ Execute-EditCommand 'AlignCenter'; Set-DocumentDirty })
$script:window.FindName('RightButton').Add_Click({ Execute-EditCommand 'AlignRight'; Set-DocumentDirty })
$script:window.FindName('BulletsButton').Add_Click({ Execute-EditCommand 'Bullets'; Set-DocumentDirty })
$script:window.FindName('BoldMenu').Add_Click({ Execute-EditCommand 'Bold'; Set-DocumentDirty })
$script:window.FindName('ItalicMenu').Add_Click({ Execute-EditCommand 'Italic'; Set-DocumentDirty })
$script:window.FindName('UnderlineMenu').Add_Click({ Execute-EditCommand 'Underline'; Set-DocumentDirty })
$script:window.FindName('BulletsMenu').Add_Click({ Execute-EditCommand 'Bullets'; Set-DocumentDirty })
$script:window.FindName('AboutMenu').Add_Click({
    [System.Windows.MessageBox]::Show("WRP-text`n本地文档编辑器，支持 DOCX、RTF 与私有 WRP 格式。", '关于 WRP-text', 'OK', 'Information') | Out-Null
})
$script:window.FindName('UndoMenu').Add_Click({ $script:rtb.Undo() })
$script:window.FindName('RedoMenu').Add_Click({ $script:rtb.Redo() })
$script:window.FindName('CutMenu').Add_Click({ $script:rtb.Cut() })
$script:window.FindName('CopyMenu').Add_Click({ $script:rtb.Copy() })
$script:window.FindName('PasteMenu').Add_Click({ $script:rtb.Paste() })
$script:window.Add_PreviewKeyDown({
    $control = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
    if (-not $control) { return }
    switch ($_.Key) {
        'N' { Request-NewDocument; $_.Handled = $true }
        'O' { Open-Dialog; $_.Handled = $true }
        'S' {
            try {
                if ($script:currentPath) { Save-Document $script:currentPath } else { [void](Save-As) }
            }
            catch { [System.Windows.MessageBox]::Show("保存失败：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
            $_.Handled = $true
        }
    }
})
$script:window.Add_Closing({
    param($sender, $eventArgs)
    if (-not (Confirm-PendingChanges)) { $eventArgs.Cancel = $true }
})

New-Document
if ($args.Count -gt 0 -and (Test-Path -LiteralPath $args[0])) {
    try { Open-Document ([System.IO.Path]::GetFullPath($args[0])) }
    catch { [System.Windows.MessageBox]::Show("无法打开文档：`n$($_.Exception.Message)", 'WRP-text', 'OK', 'Error') | Out-Null }
}
$script:window.ShowDialog() | Out-Null
