# PSScriptAnalyzer settings for Quiz-Maker.ps1.
# Build-Exe.cmd runs it. To run it by hand:
#   Invoke-ScriptAnalyzer -Path .\src\Quiz-Maker.ps1 -Settings .\PSScriptAnalyzerSettings.psd1
@{
    Severity     = @('Error', 'Warning')
    ExcludeRules = @(
        # Private GUI helpers inside one script, not exported cmdlets, so
        # -WhatIf/-Confirm support and singular nouns add nothing here.
        'PSUseShouldProcessForStateChangingFunctions',
        'PSUseSingularNouns',
        # WPF event handlers take ($sender, $e) whether they use them or not.
        'PSReviewUnusedParameter',
        # The script is split into parts in src\parts. A variable set in one part and used in another
        # ($ui, $CoreScript...) looks unused to this rule, which reads each file on its own.
        'PSUseDeclaredVarsMoreThanAssignments'
    )
}
