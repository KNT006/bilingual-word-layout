# Render a DOCX using Windows desktop Word and Python 3 with PyMuPDF.
# Each run has its own directory. The returned object includes Directory, PDF and Pages.
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position=0)][Alias('InputPath')][string]$InputDocx,
    [Parameter(Mandatory, Position=1)][Alias('OutputDir')][string]$OutDir,
    [string]$Python = 'python',
    [ValidateRange(72, 300)][int]$Dpi = 144
)

$ErrorActionPreference = 'Stop'
$source = (Get-Item -LiteralPath $InputDocx).FullName
if ([IO.Path]::GetExtension($source) -ine '.docx') {
    throw 'Pass a generated .docx document to render.'
}

# A QA copy uses embedded styles. An attached template may live on a network
# share, so remove that link in the copy before Word opens it.
$preflight = @'
import re, shutil, sys, zipfile
from pathlib import PurePosixPath
from xml.dom import minidom
from xml.etree import ElementTree as ET
try:
    import pymupdf
except ImportError:
    sys.exit('Install PyMuPDF in the selected Python environment: python -m pip install pymupdf')
w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
dynamic = re.compile(r'^\s*(INCLUDETEXT|INCLUDEPICTURE|DDEAUTO|DDE|LINK|DATABASE|RD)\b', re.I)
def check(code, part):
    if dynamic.match(code):
        sys.exit('External-data field requires a self-contained QA copy: ' + part)

changed = {}
attachments = {}
with zipfile.ZipFile(sys.argv[1]) as package:
    for name in package.namelist():
        if name.endswith('.rels'):
            rels = minidom.parseString(package.read(name))
            for rel in rels.getElementsByTagNameNS('*', 'Relationship'):
                if rel.getAttribute('TargetMode') != 'External':
                    continue
                kind = rel.getAttribute('Type').rsplit('/', 1)[-1]
                if kind == 'attachedTemplate':
                    path = PurePosixPath(name)
                    owner = str(path.parent.parent / path.name[:-5])
                    attachments.setdefault(owner, set()).add(rel.getAttribute('Id'))
                    rel.parentNode.removeChild(rel)
                    changed[name] = rels.toxml(encoding='utf-8')
                elif kind != 'hyperlink':
                    sys.exit('Word QA requires a self-contained DOCX. External resource relationship in ' + name)
        elif name.startswith('word/') and name.endswith('.xml'):
            data = package.read(name)
            if b'instrText' not in data and b'fldSimple' not in data:
                continue
            stack = []
            for node in ET.fromstring(data).iter():
                if node.tag == w + 'fldSimple':
                    check(node.get(w + 'instr', ''), name)
                elif node.tag == w + 'fldChar':
                    role = node.get(w + 'fldCharType')
                    if role == 'begin':
                        stack.append([])
                    elif stack and role in ('separate', 'end'):
                        parts = stack[-1] if role == 'separate' else stack.pop()
                        if parts is not None:
                            check(''.join(parts), name)
                        if role == 'separate':
                            stack[-1] = None
                elif node.tag == w + 'instrText' and stack and stack[-1] is not None:
                    stack[-1].append(node.text or '')
    for owner, ids in attachments.items():
        settings = minidom.parseString(package.read(owner))
        for node in settings.getElementsByTagNameNS('*', 'attachedTemplate'):
            if any(a.localName == 'id' and a.value in ids for a in node.attributes.values()):
                node.parentNode.removeChild(node)
        changed[owner] = settings.toxml(encoding='utf-8')
    if changed:
        with zipfile.ZipFile(sys.argv[2], 'x') as copy:
            for entry in package.infolist():
                copy.writestr(entry, changed[entry.filename] if entry.filename in changed else package.read(entry))
        print('Word QA uses embedded styles. External template attachment omitted from the preview copy.')
    else:
        shutil.copyfile(sys.argv[1], sys.argv[2])
'@
$root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
$runDir = Join-Path $root ('word-' + [Guid]::NewGuid().ToString('N'))
$null = [IO.Directory]::CreateDirectory($runDir)
$workingCopy = Join-Path $runDir 'working.docx'
$pdf = Join-Path $runDir 'render.pdf'
$word = $null
$doc = $null
$savedOptions = @{}
try {
    $notice = & $Python -c $preflight $source $workingCopy
    if ($LASTEXITCODE -ne 0) { throw 'DOCX render preflight failed. See the message above.' }
    if ($notice) { Write-Warning $notice }
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    foreach ($name in 'UpdateLinksAtOpen', 'UpdateLinksAtPrint', 'UpdateFieldsAtPrint') {
        $savedOptions[$name] = $word.Options.$name
        $word.Options.$name = $false
    }
    # ConfirmConversions, ReadOnly, AddToRecentFiles
    $doc = $word.Documents.Open($workingCopy, $false, $true, $false)
    $doc.ExportAsFixedFormat($pdf, 17)  # wdExportFormatPDF
} catch {
    throw "Word could not render the DOCX. Check that desktop Word is installed and can open the document. $($_.Exception.Message)"
} finally {
    try {
        if ($null -ne $doc) { $doc.Close(0) }
    } finally {
        if ($null -ne $word) {
            try {
                foreach ($name in $savedOptions.Keys) { $word.Options.$name = $savedOptions[$name] }
            } finally { $word.Quit(0) }
        }
        if ([IO.File]::Exists($workingCopy)) { [IO.File]::Delete($workingCopy) }
    }
}

$raster = @'
import pathlib, sys, pymupdf
pdf = pathlib.Path(sys.argv[1])
with pymupdf.open(pdf) as doc:
    if len(doc) == 0:
        sys.exit('Word exported a zero-page PDF.')
    for i, page in enumerate(doc, 1):
        page.get_pixmap(dpi=int(sys.argv[2]), alpha=False).save(pdf.parent / f'page-{i}.png')
    print(len(doc))
'@
$count = & $Python -c $raster $pdf $Dpi
if ($LASTEXITCODE -ne 0) { throw "PDF rasterization failed. Inspect $pdf." }
[pscustomobject]@{ Directory = $runDir; PDF = $pdf; Pages = [int]$count; DPI = $Dpi }
