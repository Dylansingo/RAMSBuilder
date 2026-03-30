const fs = require('fs');
const path = require('path');
const os = require('os');
const { execFile } = require('child_process');

function generateRAMSPack({ jobDetails, selectedRAs, templatesPath, outputPath, onProgress }) {
  return new Promise(async (resolve, reject) => {
    const root = path.resolve(templatesPath);
    const outFile = path.resolve(outputPath);
    const configPath = path.join(root, 'templates.json');
    const config = JSON.parse(fs.readFileSync(configPath, 'utf-8'));

    const msPath = path.join(root, config.methodStatement.filename);
    if (!fs.existsSync(msPath)) {
      return reject(new Error('Method Statement not found: ' + msPath));
    }

    const sortedRAs = config.riskAssessments
      .filter((ra) => selectedRAs.includes(ra.id))
      .sort((a, b) => a.order - b.order);

    const raFiles = [];
    for (const ra of sortedRAs) {
      const raPath = path.join(root, ra.filename);
      if (!fs.existsSync(raPath)) {
        return reject(new Error('Risk Assessment not found: ' + raPath));
      }
      raFiles.push(raPath);
    }

    if (onProgress) onProgress('Merging documents with Word...');

    const script = buildPowerShellScript({
      msPath,
      raFiles,
      raDisplayNames: sortedRAs.map((ra) => ra.displayName),
      outputPath: outFile,
      jobNumber: jobDetails.jobNumber || '',
      siteName: jobDetails.siteName || '',
      client: jobDetails.client || '',
      workDate: jobDetails.workDate || '',
      msDisplayName: config.methodStatement.displayName || '',
    });

    const scriptPath = path.join(os.tmpdir(), 'rams-merge-' + Date.now() + '.ps1');
    fs.writeFileSync(scriptPath, script, 'utf-8');

    const systemRoot = process.env.SystemRoot || 'C:\\Windows';
    const ps64 = path.join(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    const ps32 = path.join(systemRoot, 'SysWOW64', 'WindowsPowerShell', 'v1.0', 'powershell.exe');

    const args = ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', scriptPath];
    const opts = { timeout: 300000, windowsHide: true };

    function comMismatchMessage(text) {
      return /80040154|REGDB_E_CLASSNOTREG|Class not registered|NoCOMClassIdentified/i.test(text || '');
    }

    function finishCleanup() {
      try {
        fs.unlinkSync(scriptPath);
      } catch (_) {}
    }

    function runWithPowerShell(exePath, alreadyRetried) {
      execFile(exePath, args, opts, (err, stdout, stderr) => {
        const detail = [stderr, stdout, err && err.message].filter(Boolean).join('\n').trim();

        if (!err) {
          finishCleanup();
          if (onProgress) onProgress('RAMS pack saved successfully.');
          resolve();
          return;
        }

        const try32 =
          !alreadyRetried &&
          exePath === ps64 &&
          fs.existsSync(ps32) &&
          comMismatchMessage(detail);

        if (try32) {
          if (onProgress) {
            onProgress('Retrying with 32-bit PowerShell (32-bit Microsoft Word)...');
          }
          runWithPowerShell(ps32, true);
          return;
        }

        finishCleanup();
        let msg = detail || 'Word merge failed.';
        if (comMismatchMessage(detail)) {
          msg +=
            '\n\nMicrosoft Word desktop may be missing, or you have 32-bit Word while the first attempt used 64-bit PowerShell. ' +
            'Install/repair Office, or ensure Word (desktop) is installed — Word Online only is not enough.';
        }
        reject(new Error(msg));
      });
    }

    runWithPowerShell(ps64, false);
  });
}

function psEscape(str) {
  return str.replace(/'/g, "''");
}

function buildPowerShellScript(params) {
  var NL = '`r`n';

  var raFilesArray = params.raFiles.map(function (f) { return "'" + psEscape(f) + "'"; }).join(', ');
  var raDisplayArray = params.raDisplayNames.map(function (n) { return "'" + psEscape(n) + "'"; }).join(', ');

  var docsList = '1.  ' + psEscape(params.msDisplayName) + NL;
  params.raDisplayNames.forEach(function (name, i) {
    docsList += (i + 2) + '.  ' + psEscape(name) + NL;
  });

  var lines = [];
  lines.push('$ErrorActionPreference = "Stop"');
  lines.push('$word = $null');
  lines.push('');
  lines.push('try {');
  lines.push('    $word = New-Object -ComObject Word.Application');
  lines.push('    $word.Visible = $false');
  lines.push('    $word.DisplayAlerts = 0');
  lines.push('');
  lines.push("    $doc = $word.Documents.Open('" + psEscape(params.msPath) + "')");
  lines.push('');
  lines.push('    # Move insertion to after the last table when story ends inside a cell (prevents pasted RA text stacking in one cell)');
  lines.push('    function Move-ToAppendPoint {');
  lines.push('        param([object]$d, [object]$w)');
  lines.push('        $d.Activate()');
  lines.push('        $d.ActiveWindow.View.SeekView = 0');
  lines.push('        $r = $d.Content');
  lines.push('        $r.Collapse(0)');
  lines.push('        $inTbl = $r.Information(12)');
  lines.push('        if ($inTbl) {');
  lines.push('            try {');
  lines.push('                $tb = $r.Tables.Item(1)');
  lines.push('                $p = $tb.Range.Duplicate');
  lines.push('                $p.Collapse(0)');
  lines.push('                $p.MoveEnd(1, 1)');
  lines.push('                $p.Select()');
  lines.push('            } catch {');
  lines.push('                $j = 0');
  lines.push('                while ($j -lt 20) {');
  lines.push('                    $x = $d.Content');
  lines.push('                    $x.Collapse(0)');
  lines.push('                    if (-not $x.Information(12)) { break }');
  lines.push('                    $x.InsertParagraphAfter()');
  lines.push('                    $j++');
  lines.push('                }');
  lines.push('                $d.Content.Collapse(0)');
  lines.push('                $d.Content.Select()');
  lines.push('            }');
  lines.push('        } else {');
  lines.push('            $r.Select()');
  lines.push('        }');
  lines.push('    }');
  lines.push('');
  lines.push('    $raFiles = @(' + raFilesArray + ')');
  lines.push('    $raDisplayNames = @(' + raDisplayArray + ')');
  lines.push('');
  lines.push('    foreach ($raFile in $raFiles) {');
  lines.push('');
  lines.push('        # Open RA read-only for section + header/footer copy');
  lines.push('        $raDoc = $word.Documents.Open($raFile, $false, $true)');
  lines.push('        $raSec = $raDoc.Sections.Item(1)');
  lines.push('');
  lines.push('        Move-ToAppendPoint $doc $word');
  lines.push('        $sel = $word.Selection');
  lines.push('        $sel.InsertBreak(2)');
  lines.push('');
  lines.push('        $secIdx = $doc.Sections.Count');
  lines.push('        $newSec = $doc.Sections.Item($secIdx)');
  lines.push('        for ($t = 1; $t -le 3; $t++) {');
  lines.push('            try { $newSec.Headers.Item($t).LinkToPrevious = $false } catch {}');
  lines.push('            try { $newSec.Footers.Item($t).LinkToPrevious = $false } catch {}');
  lines.push('        }');
  lines.push('');
  lines.push('        $newSec.PageSetup.TopMargin = $raSec.PageSetup.TopMargin');
  lines.push('        $newSec.PageSetup.BottomMargin = $raSec.PageSetup.BottomMargin');
  lines.push('        $newSec.PageSetup.LeftMargin = $raSec.PageSetup.LeftMargin');
  lines.push('        $newSec.PageSetup.RightMargin = $raSec.PageSetup.RightMargin');
  lines.push('        $newSec.PageSetup.Orientation = $raSec.PageSetup.Orientation');
  lines.push('');
  lines.push('        try {');
  lines.push('            $raSec.Headers.Item(1).Range.Copy()');
  lines.push('            $newSec.Headers.Item(1).Range.Paste()');
  lines.push('        } catch {}');
  lines.push('        try {');
  lines.push('            $raSec.Footers.Item(1).Range.Copy()');
  lines.push('            $newSec.Footers.Item(1).Range.Paste()');
  lines.push('        } catch {}');
  lines.push('        try {');
  lines.push('            $newSec.PageSetup.DifferentFirstPageHeaderFooter = $raSec.PageSetup.DifferentFirstPageHeaderFooter');
  lines.push('            if ($raSec.PageSetup.DifferentFirstPageHeaderFooter) {');
  lines.push('                $raSec.Headers.Item(2).Range.Copy()');
  lines.push('                $newSec.Headers.Item(2).Range.Paste()');
  lines.push('                $raSec.Footers.Item(2).Range.Copy()');
  lines.push('                $newSec.Footers.Item(2).Range.Paste()');
  lines.push('            }');
  lines.push('        } catch {}');
  lines.push('');
  lines.push('        # Paste RA body — anchor outside any table at doc end (same overlap fix as section break)');
  lines.push('        $raDoc.Content.Copy()');
  lines.push('        Move-ToAppendPoint $doc $word');
  lines.push('        $sel = $word.Selection');
  lines.push('        # 16 = wdFormatOriginalFormatting');
  lines.push('        $sel.PasteAndFormat(16)');
  lines.push('        $raDoc.Close([ref]0)');
  lines.push('    }');
  lines.push('');
  lines.push('    # --- Add unified sign-off page ---');
  lines.push('    Move-ToAppendPoint $doc $word');
  lines.push('    $sel = $word.Selection');
  lines.push('    $sel.InsertBreak(2)');
  lines.push('');
  lines.push('    $secIdx = $doc.Sections.Count');
  lines.push('    $sec = $doc.Sections.Item($secIdx)');
  lines.push('    for ($t = 1; $t -le 3; $t++) {');
  lines.push('        try { $sec.Headers.Item($t).LinkToPrevious = $false } catch {}');
  lines.push('        try { $sec.Footers.Item($t).LinkToPrevious = $false } catch {}');
  lines.push('    }');
  lines.push('    try { $sec.Headers.Item(1).Range.Delete() } catch {}');
  lines.push('    try { $sec.Footers.Item(1).Range.Delete() } catch {}');
  lines.push('    try { $sec.Headers.Item(2).Range.Delete() } catch {}');
  lines.push('    try { $sec.Footers.Item(2).Range.Delete() } catch {}');
  lines.push('');
  lines.push('    $range = $doc.Content');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Name = "Calibri"');
  lines.push('    $range.Font.Size = 16');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("RAMS DOCUMENT SIGN-OFF' + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Size = 1');
  lines.push('    $range.InsertAfter("' + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Size = 11');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("Job Number: ")');
  lines.push('    $range.Collapse(0)');
  lines.push('    $range.Font.Bold = $false');
  lines.push('    $range.InsertAfter("' + psEscape(params.jobNumber) + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("Site Name: ")');
  lines.push('    $range.Collapse(0)');
  lines.push('    $range.Font.Bold = $false');
  lines.push('    $range.InsertAfter("' + psEscape(params.siteName) + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("Client: ")');
  lines.push('    $range.Collapse(0)');
  lines.push('    $range.Font.Bold = $false');
  lines.push('    $range.InsertAfter("' + psEscape(params.client) + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("Work Date: ")');
  lines.push('    $range.Collapse(0)');
  lines.push('    $range.Font.Bold = $false');
  lines.push('    $range.InsertAfter("' + psEscape(params.workDate) + NL + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Size = 11');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("Documents Included in This RAMS Pack:' + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('    $range.Font.Bold = $false');
  lines.push('    $range.Font.Size = 10');
  lines.push('    $range.InsertAfter("' + docsList + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.InsertAfter("' + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $range.Font.Bold = $true');
  lines.push('    $range.Font.Size = 10');
  lines.push('    $range.Font.Color = 0');
  lines.push('    $range.InsertAfter("I confirm that I have read and understood the above RAMS documentation.' + NL + NL + '")');
  lines.push('    $range.Collapse(0)');
  lines.push('');
  lines.push('    $numRows = 13');
  lines.push('    $numCols = 4');
  lines.push('    $tableRange = $range');
  lines.push('    $table = $doc.Tables.Add($tableRange, $numRows, $numCols)');
  lines.push('    $table.Borders.Enable = $true');
  lines.push('    $table.AllowAutoFit = $true');
  lines.push('    # 2 = wdPreferredWidthPercent (3 = points — 100 pts was ~1.4in and crushed the table)');
  lines.push('    $table.PreferredWidthType = 2');
  lines.push('    $table.PreferredWidth = 100');
  lines.push('');
  lines.push('    $table.Columns.Item(1).PreferredWidthType = 2');
  lines.push('    $table.Columns.Item(1).PreferredWidth = 28');
  lines.push('    $table.Columns.Item(2).PreferredWidthType = 2');
  lines.push('    $table.Columns.Item(2).PreferredWidth = 32');
  lines.push('    $table.Columns.Item(3).PreferredWidthType = 2');
  lines.push('    $table.Columns.Item(3).PreferredWidth = 20');
  lines.push('    $table.Columns.Item(4).PreferredWidthType = 2');
  lines.push('    $table.Columns.Item(4).PreferredWidth = 20');
  lines.push('');
  lines.push('    $headers = @("Print Name", "Signature", "Date", "Company")');
  lines.push('    for ($c = 1; $c -le $numCols; $c++) {');
  lines.push('        $cell = $table.Cell(1, $c)');
  lines.push('        $cell.Range.Text = $headers[$c - 1]');
  lines.push('        $cell.Range.Font.Bold = $true');
  lines.push('        $cell.Range.Font.Size = 10');
  lines.push('        $cell.Range.Font.Name = "Calibri"');
  lines.push('        $cell.Range.Font.Color = 0');
  lines.push('        $cell.Shading.BackgroundPatternColor = 15987699');
  lines.push('    }');
  lines.push('');
  lines.push('    for ($r = 2; $r -le $numRows; $r++) {');
  lines.push('        $table.Rows.Item($r).Height = 28');
  lines.push('        $table.Rows.Item($r).HeightRule = 1');
  lines.push('    }');
  lines.push('');
  lines.push('    try { $doc.Fields.Update() | Out-Null } catch {}');
  lines.push('    try { $doc.Repaginate() } catch {}');
  lines.push("    $doc.SaveAs([ref]'" + psEscape(params.outputPath) + "', [ref]16)");
  lines.push('    $doc.Close([ref]0)');
  lines.push('');
  lines.push('} finally {');
  lines.push('    if ($word) {');
  lines.push('        $word.Quit()');
  lines.push('        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}');
  lines.push('    }');
  lines.push('    [System.GC]::Collect()');
  lines.push('    [System.GC]::WaitForPendingFinalizers()');
  lines.push('}');

  return lines.join('\r\n');
}

module.exports = { generateRAMSPack };
