param([string]$ProbeFilter = '*')

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression

$probeDirectory = Join-Path $PSScriptRoot '../fixtures/docx/probes'
$utf8 = [System.Text.UTF8Encoding]::new($false)

function Write-Probe($name, $documentXml, $extraParts) {
    if ($name -notlike $ProbeFilter) { return }
    $path = Join-Path $probeDirectory $name
    $stream = [System.IO.File]::Create($path)
    try {
        $archive = [System.IO.Compression.ZipArchive]::new($stream, 'Create', $true)
        try {
            $parts = @{
                '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="html" ContentType="text/html; charset=windows-1252"/><Default Extension="txt" ContentType="text/plain"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'
                '_rels/.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
                'word/document.xml' = $documentXml
            }
            foreach ($part in $extraParts.GetEnumerator()) { $parts[$part.Key] = $part.Value }
            foreach ($part in ($parts.GetEnumerator() | Sort-Object Key)) {
                $entry = $archive.CreateEntry($part.Key)
                $encoding = if ($part.Key -eq 'word/chunk.html') { [System.Text.Encoding]::Latin1 } else { $utf8 }
                $writer = [System.IO.StreamWriter]::new($entry.Open(), $encoding)
                try { $writer.Write($part.Value) } finally { $writer.Dispose() }
            }
        } finally { $archive.Dispose() }
    } finally { $stream.Dispose() }
}

$prefix = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>'
$suffix = '<w:sectPr/></w:body></w:document>'

Write-Probe 'shared-hyperlink-carriage-return.docx' ($prefix + '<w:p><w:r><w:t>Before</w:t></w:r><w:hyperlink r:id="rId2"><w:r><w:t>First</w:t><w:cr/><w:t>Second</w:t></w:r></w:hyperlink><w:r><w:t>After</w:t></w:r></w:p>' + $suffix) @{
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>'
}

Write-Probe 'shared-repeated-highlight-stories.docx' ($prefix + '<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Repeated</w:t></w:r><w:r><w:t xml:space="preserve"> plain </w:t></w:r><w:r><w:rPr><w:highlight w:val="green"/></w:rPr><w:t>Repeated</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>Second page</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>') @{
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>'
    'word/header1.xml' = '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:rPr><w:highlight w:val="cyan"/></w:rPr><w:t>Repeated header</w:t></w:r></w:p></w:hdr>'
}

Write-Probe 'shared-altchunk-charset.docx' ($prefix + '<w:p><w:r><w:t>Before chunk</w:t></w:r></w:p><w:altChunk r:id="rId2"/><w:p><w:r><w:t>After chunk</w:t></w:r></w:p>' + $suffix) @{
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="chunk.html"/></Relationships>'
    'word/chunk.html' = '<html><head><meta charset="windows-1252"></head><body><p>Café from chunk</p><table><tr><td rowspan="2">Tall cell</td><td>First row</td></tr><tr><td>Second row</td></tr></table></body></html>'
}

Write-Probe 'shared-altchunk-table-cell-html.docx' ($prefix + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:altChunk r:id="rId2"/><w:p><w:r><w:t>After</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' + $suffix) @{
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="chunk.html"/></Relationships>'
    'word/chunk.html' = '<html><body><p>Imported cell</p></body></html>'
}

Write-Probe 'shared-altchunk-table-cell-text.docx' ($prefix + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:altChunk r:id="rId2"/><w:p><w:r><w:t>After</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' + $suffix) @{
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="chunk.txt"/></Relationships>'
    'word/chunk.txt' = 'Imported cell'
}

Write-Probe 'shared-line-number-continuous-sections.docx' ($prefix + '<w:p><w:pPr><w:sectPr><w:lnNumType w:countBy="1"/></w:sectPr></w:pPr><w:r><w:t>First section</w:t></w:r></w:p><w:p><w:r><w:t>Second section</w:t></w:r></w:p><w:sectPr><w:lnNumType w:countBy="1" w:restart="continuous"/></w:sectPr></w:body></w:document>') @{}

Write-Probe 'shared-text-space-boundaries.docx' ($prefix + '<w:p><w:r><w:t xml:space="preserve">Preserved source words keep  two and    four spaces </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">  across styled runs</w:t></w:r><w:r><w:t xml:space="preserve"> for a neutral exporter comparison paragraph.</w:t></w:r></w:p><w:p><w:r><w:t>  DefaultEdges  </w:t></w:r><w:r><w:t xml:space="preserve">   Three spaces follow the first word while unpreserved edge padding is ignored for this neutral paragraph.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Distinct separators include a nonbreaking&#xA0;space and a narrow&#x202F;space plus an explicit</w:t><w:tab/><w:t xml:space="preserve">tab before these final neutral words.</w:t></w:r></w:p>' + $suffix) @{}

$pageSpecificLinks = @'
<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:bookmarkStart w:id="1" w:name="FirstChapter"/><w:r><w:t>First chapter</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
<w:p><w:r><w:t xml:space="preserve">Forward page: </w:t></w:r><w:fldSimple w:instr=" PAGEREF SecondChapter \h "><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>
<w:p><w:pPr><w:pStyle w:val="Chapter"/><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="2" w:name="SecondChapter"/><w:r><w:t>Second chapter</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>
<w:p><w:r><w:t xml:space="preserve">Backward page: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE</w:instrText></w:r><w:r><w:instrText xml:space="preserve">REF FirstChapter \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>99</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
<w:p><w:hyperlink w:anchor="FirstChapter"><w:r><w:t>Back to the first chapter</w:t></w:r></w:hyperlink></w:p>
<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>
'@
Write-Probe 'shared-page-specific-header-links.docx' ($prefix + $pageSpecificLinks + '</w:body></w:document>') @{
    '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'
    'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>'
    'word/styles.xml' = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Visible Heading"/></w:style></w:styles>'
    'word/header1.xml' = '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t xml:space="preserve">Chapter: </w:t></w:r><w:fldSimple w:instr=" STYLEREF &quot;Visible Heading&quot; "><w:r><w:t>First chapter</w:t></w:r></w:fldSimple></w:p></w:hdr>'
}

$repeatedParagraphs = @'
<w:p><w:r><w:t>Before the plain occurrence</w:t></w:r></w:p>
<w:p><w:r><w:t>Repeated passage</w:t></w:r></w:p>
<w:p><w:r><w:t>Before the highlighted occurrence</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Repeated passage</w:t></w:r></w:p>
<w:p><w:r><w:t>Before the shaded occurrence</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:shd w:val="clear" w:fill="00FF00"/></w:rPr><w:t>Repeated passage</w:t></w:r></w:p>
<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell passage</w:t></w:r></w:p><w:p><w:r><w:t>Selected cell context</w:t></w:r></w:p><w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Cell passage</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page context</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Repeated passage</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Lower bound</w:t></w:r></w:p>
<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:rPr><w:shd w:val="clear" w:fill="00FF00"/></w:rPr><w:t>Repeated passage</w:t></w:r></w:p>
<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Upper bound</w:t></w:r></w:p>
<w:p><w:r><w:t>Context</w:t></w:r></w:p>
<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Repeated</w:t></w:r></w:p>
<w:p><w:r><w:t>Context</w:t></w:r></w:p>
<w:p><w:r><w:t>Repeated</w:t></w:r></w:p>
'@
Write-Probe 'shared-repeated-paragraph-highlights.docx' ($prefix + $repeatedParagraphs + $suffix) @{}

$underlineRows = foreach ($underlineStyle in @('single', 'thick', 'double', 'dotted', 'dash', 'wave')) {
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/><w:u w:val="' + $underlineStyle + '" w:color="FF0000"/></w:rPr><w:t xml:space="preserve">' + $underlineStyle + ' words  across spaces</w:t></w:r><w:r><w:t xml:space="preserve"> plain gap </w:t></w:r><w:r><w:rPr><w:u w:val="' + $underlineStyle + '" w:color="0000FF"/></w:rPr><w:t>blue</w:t></w:r></w:p>'
}
$borderedUnderline = '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/><w:u w:val="wave" w:color="FF0000"/><w:bdr w:val="single" w:color="0000FF" w:sz="12"/></w:rPr><w:t>Bordered waves stay with their words</w:t></w:r></w:p>'
$continuedUnderline = '<w:p><w:r><w:rPr><w:u w:val="double" w:color="008000"/></w:rPr><w:t>Before page break</w:t><w:br w:type="page"/><w:t>After page break</w:t></w:r></w:p>'
$underlinedFields = '<w:p><w:r><w:t xml:space="preserve">Underlined fields: </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/><w:u w:val="double" w:color="FF0000"/></w:rPr><w:t>99</w:t></w:r></w:fldSimple><w:r><w:t>,</w:t></w:r><w:fldSimple w:instr=" PAGEREF UnderlineTarget \h "><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/><w:u w:val="dash" w:color="0000FF"/></w:rPr><w:t>99</w:t></w:r></w:fldSimple></w:p>'
$underlineTarget = '<w:p><w:bookmarkStart w:id="1" w:name="UnderlineTarget"/><w:r><w:t>Underline target</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
Write-Probe 'shared-underline-styles.docx' ($prefix + ($underlineRows -join '') + $borderedUnderline + $underlinedFields + $continuedUnderline + $underlineTarget + $suffix) @{}

$referenceFields = @'
<w:p><w:bookmarkStart w:id="1" w:name="EarlierTarget"/><w:r><w:t>Earlier target</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
<w:p><w:fldSimple w:instr=" REF EarlierTarget \h "><w:r><w:t>Earlier target</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> after linked reference</w:t></w:r></w:p>
<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE</w:instrText></w:r><w:r><w:instrText xml:space="preserve">REF LaterTarget </w:instrText></w:r><w:r><w:instrText xml:space="preserve">\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>99</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> after linked page reference</w:t></w:r></w:p>
<w:p><w:fldSimple w:instr=" REF EarlierTarget "><w:r><w:t>Unlinked cached reference</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:t xml:space="preserve">Locked page reference: </w:t></w:r><w:fldSimple w:instr=" PAGEREF LaterTarget " w:fldLock="true"><w:r><w:t>77</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:t xml:space="preserve">Relative page reference: </w:t></w:r><w:fldSimple w:instr=" PAGEREF LaterTarget \p "><w:r><w:t>on page 2</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:t xml:space="preserve">Suppressed destination: </w:t></w:r><w:fldSimple w:instr=" PAGEREF HiddenTarget "><w:r><w:rPr><w:b/></w:rPr><w:t>Hidden</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Cached</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:t xml:space="preserve">Skipped compatibility destination: </w:t></w:r><w:fldSimple w:instr=" PAGEREF UnselectedCompatibilityTarget "><w:r><w:rPr><w:b/></w:rPr><w:t>UnselectedCached</w:t></w:r></w:fldSimple></w:p>
<w:p><w:r><w:t xml:space="preserve">Selected compatibility destination: </w:t></w:r><w:fldSimple w:instr=" PAGEREF SelectedCompatibilityTarget "><w:r><w:t>FallbackSaved</w:t></w:r></w:fldSimple></w:p>
<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="2" w:name="LaterTarget"/><w:r><w:t>Later target</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>
<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:bookmarkStart w:id="3" w:name="HiddenTarget"/><w:r><w:t>Suppressed target text</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:probe="urn:unsupported-probe-extension">
<mc:Choice Requires="probe"><w:p><w:bookmarkStart w:id="4" w:name="UnselectedCompatibilityTarget"/><w:r><w:t>Unselected branch target</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p></mc:Choice>
<mc:Fallback><mc:AlternateContent><mc:Choice Requires="probe"><w:p><w:r><w:t>Skipped nested branch</w:t></w:r></w:p></mc:Choice>
<mc:Fallback><w:p><w:bookmarkStart w:id="5" w:name="SelectedCompatibilityTarget"/><w:r><w:t>Selected fallback target</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p></mc:Fallback>
</mc:AlternateContent></mc:Fallback></mc:AlternateContent>
'@
Write-Probe 'shared-reference-field-hyperlinks.docx' ($prefix + $referenceFields + $suffix) @{}

Write-Probe 'shared-locked-page-fields.docx' ($prefix + '<w:p><w:r><w:t>Locked simple: </w:t></w:r><w:fldSimple w:instr=" PAGE " w:fldLock="true"><w:r><w:t>Saved</w:t></w:r><w:r><w:t>Simple</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:t>Locked complex: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r><w:r><w:instrText xml:space="preserve"> PA</w:instrText></w:r><w:r><w:instrText xml:space="preserve">GE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Saved</w:t></w:r><w:r><w:t>Complex</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p><w:r><w:t>Unlocked control: </w:t></w:r><w:fldSimple w:instr=" PAGE " w:fldLock="false"><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page control: </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>98</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' + $suffix) @{}
