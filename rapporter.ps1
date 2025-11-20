# === Paths ===
$templatePath = "C:\Skabeloner\Facetsyndrom.docx"
$outputPath   = "Skrivebord"

# === Helper: ISO week using .NET Calendar.GetWeekOfYear ===
function Get-ISOWeekNumber {
    param ([datetime]$date)
    $ci = [System.Globalization.CultureInfo]::GetCultureInfo("da-DK")
    $calendar = $ci.Calendar
    return $calendar.GetWeekOfYear($date, [System.Globalization.CalendarWeekRule]::FirstFourDayWeek, [System.DayOfWeek]::Monday)
}

# === Helper: Find & replace literal placeholder text in document ===
function Replace-Text {
    param($doc, $findText, $replaceText)
    $range = $doc.Content
    $range.Find.ClearFormatting()
    $range.Find.Replacement.ClearFormatting()
    $range.Find.MatchWildcards = $false
    $range.Find.MatchCase = $false
    $range.Find.MatchWholeWord = $false
    $range.Find.Wrap = 0

    # Primary: search literal (with braces)
    $found = $range.Find.Execute($findText, $false, $false, $false, $false, $false,
        $true, 0, $false, $replaceText, 2)

    # Fallback: if not found and the placeholder is braced, try without braces
    if (-not $found -and $findText -match '^{.*}$') {
        $plain = $findText.Trim('{}')
        $range = $doc.Content
        $range.Find.Execute($plain, $false, $false, $false, $false, $false,
            $true, 0, $false, $replaceText, 2) | Out-Null
    }
}

# === Start Word once, reuse across loop ===
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true

    while ($true) {
        # --- PROMPTS & VALIDATION (before opening any document) ---
        $name = Read-Host "Indtast patientens navn"
        $birthDate = Read-Host "Indtast fødselsdato (f.eks. 240489)"
        $dateInput = Read-Host "Indtast konsultationsdato (f.eks. 060625)"

        # Validate filename chars immediately
        $invalidCharsPattern = '[\\\/:*?"<>|]'
        if ($name -match $invalidCharsPattern) {
            Write-Host "❌ Navn indeholder ugyldige tegn ( \ / : * ? "" < > | ) — prøv igen."
            continue
        }
        if ($birthDate -match $invalidCharsPattern) {
            Write-Host "❌ Fødselsdato indeholder ugyldige tegn — prøv igen."
            continue
        }

        # TYPE prompt (r/m)
        do {
            $typeInput = Read-Host "Indtast type (r = Røntgen, m = Muskelinfiltrationer)"
            $typeInput = ($typeInput -as [string]).Trim().ToLower()
        } while (-not ($typeInput -in @('r','m')))
        $typeText = if ($typeInput -eq 'r') { "Røntgen" } else { "Muskelinfiltrationer" }

        # CODE prompt (c/t/l)
        do {
            $codeInput = Read-Host "Indtast lokalisation (c = nakke, t = ryg, l = lænd)"
            $codeInput = ($codeInput -as [string]).Trim().ToLower()
        } while (-not ($codeInput -in @('c','t','l')))

        switch ($codeInput) {
            'c' {
                $codeValue = "L01"
                $explanationValue = "Stivhed/låsning mellem flere led i nakke med omkring liggende muskelinfiltrationer."
            }
            't' {
                $codeValue = "L02"
                $explanationValue = "Stivhed/låsning mellem flere led i ryg med omkring liggende muskelinfiltrationer."
            }
            'l' {
                $codeValue = "L03"
                $explanationValue = "Stivhed/låsning mellem den nederste lændehvirvel og korsbenet med omkring liggende muskelinfiltrationer."
            }
        }

        # Parse date
        try {
            $dateObj = [datetime]::ParseExact($dateInput, "ddMMyy", $null)
        } catch {
            Write-Host "❌ Forkert datoformat. Brug ddMMyy (f.eks. 230525)."
            continue
        }

        # === Business rules mapping (startOffsetDays & treatmentWeek1) ===
        $weekdayRules = @{
            0 = @{ startOffsetDays = 7; treatmentTextWeek1 = "2 behandlinger" }   # Sunday
            1 = @{ startOffsetDays = 0; treatmentTextWeek1 = "1 behandling" }     # Monday
            2 = @{ startOffsetDays = 0; treatmentTextWeek1 = "1 behandling" }     # Tuesday
            3 = @{ startOffsetDays = 0; treatmentTextWeek1 = "1 behandling" }     # Wednesday
            4 = @{ startOffsetDays = 7; treatmentTextWeek1 = "2 behandlinger" }   # Thursday
            5 = @{ startOffsetDays = 7; treatmentTextWeek1 = "2 behandlinger" }   # Friday
            6 = @{ startOffsetDays = 7; treatmentTextWeek1 = "2 behandlinger" }   # Saturday
        }

        # Determine scheduled start date and week
        $inputWeekday = [int]$dateObj.DayOfWeek
        $rule = if ($weekdayRules.ContainsKey($inputWeekday)) { $weekdayRules[$inputWeekday] } else { @{ startOffsetDays = 7; treatmentTextWeek1 = "2 behandlinger" } }
        $startDate = $dateObj.AddDays($rule.startOffsetDays)
        $startWeek = Get-ISOWeekNumber $startDate
        $formattedDate = $dateObj.ToString("dd. MMMM yyyy", [System.Globalization.CultureInfo]::GetCultureInfo("da-DK"))

        # Treatment texts and week2 formatting (manual line break)
        $treatmentWeek1 = $rule.treatmentTextWeek1
        if ($treatmentWeek1 -eq "1 behandling") {
            $manualLineBreak = [char]11
            $treatmentWeek2 = "1 behandling" + $manualLineBreak + "1 behandling inkl evaluering."
        } else {
            $treatmentWeek2 = "1 behandling inkl evaluering."
        }

        # === Build filename (checked earlier for invalid chars) ===
        $safeName = $name.Trim()
        $safeBirth = $birthDate.Trim()
        $outputFileName = "$safeName $safeBirth rapport.docx"
        $outputFile = Join-Path $outputPath $outputFileName

        # If exists ask before overwrite
        $shouldSave = $true
        if (Test-Path $outputFile) {
            $overwrite = Read-Host "⚠️ Filen '$outputFileName' findes allerede. Vil du overskrive den? (j/n)"
            if (($overwrite -as [string]).Trim().ToLower() -ne "j") {
                Write-Host "❌ Gemning afbrudt. Dokumentet blev ikke gemt."
                $shouldSave = $false
            }
        }

        # If user chose not to save, skip document creation (loop restarts)
        if (-not $shouldSave) {
            Write-Host "`n--- Klar til næste patient ---`n"
            continue
        }

        # === Open template, replace and save (doc-level try/finally ensures doc closed) ===
        $doc = $null
        try {
            # Open template read-only (safer for templates)
            $doc = $word.Documents.Open($templatePath, $false, $true)

            # Replace placeholders
            Replace-Text $doc "{NAME}" $name
            Replace-Text $doc "{DATE}" $formattedDate
            Replace-Text $doc "{BORN}" $birthDate
            Replace-Text $doc "{TYPE}" $typeText
            Replace-Text $doc "{CODE}" $codeValue
            Replace-Text $doc "{EXPLANATION}" $explanationValue
            Replace-Text $doc "{TREAMENTSWEEK1}" $treatmentWeek1
            Replace-Text $doc "{TREAMENTSWEEK2}" $treatmentWeek2

            for ($i = 0; $i -lt 5; $i++) {
                $ph = "{WEEK$($i + 1)}"
                $replacement = "Uge " + ($startWeek + $i)
                Replace-Text $doc $ph $replacement
            }

            # Save as new file
            $doc.SaveAs($outputFile, 16)
            Write-Host "`n✅ Dokument gemt: $outputFile"
            Start-Process -FilePath $outputFile
        }
        catch {
            Write-Host "❌ Fejl under dokumentbehandling: $_"
        }
        finally {
            if ($doc) {
                try { $doc.Close($false) } catch {}
                try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
                $doc = $null
            }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }

        Write-Host "`n--- Klar til næste patient ---`n"
        # loop continues automatically
    } # end while
}
catch {
    Write-Host "❌ Kritisk fejl: $_"
}
finally {
    # Ensure Word is quit & COM released when script ends or Ctrl+C
    if ($word) {
        try { $word.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}
        $word = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
