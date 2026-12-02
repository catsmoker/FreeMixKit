@{
    # PSScriptAnalyzer settings for FreeMixKit.
    #
    # Severity is Error + Warning: style-only Information rules are noise on a
    # single-file WPF script. The exclusions below are architectural, each with
    # the reason it does not apply to this project; nothing is excluded to hide
    # a finding that could be fixed.
    Severity     = @('Error', 'Warning')
    ExcludeRules = @(
        # $global:sync is the only safe channel to the UI thread: a scriptblock
        # created in a background runspace deadlocks Dispatcher.Invoke, so the
        # window state deliberately lives in one synchronized global hashtable.
        'PSAvoidGlobalVars',
        # Empty catches are used for cosmetic failures (title-bar theming,
        # optional log colouring) and are commented where they appear. Every
        # operation that changes system state reports its failure instead.
        'PSAvoidUsingEmptyCatchBlock',
        # Modules are imperative by design and have their own confirmation
        # dialogs and risk metadata; ShouldProcess would duplicate that layer.
        'PSUseShouldProcessForStateChangingFunctions',
        # Write-Host is the console fallback when no window exists and the test
        # harness's report output. Inside the GUI everything goes through Write-Log.
        'PSAvoidUsingWriteHost',
        # The Fmk-prefixed verb set (Build-, Apply-, Toggle-, Read-) is the
        # documented internal convention across the whole codebase.
        'PSUseSingularNouns',
        'PSUseApprovedVerbs',
        # `irm <url> | iex` is the product's distribution model. The code that
        # does this is the documented one-liner, not dynamic input.
        'PSAvoidUsingInvokeExpression',
        # Sources are concatenated into one script; a variable assigned in one
        # section is consumed by another, which the per-file rule cannot see.
        'PSUseDeclaredVarsMoreThanAssignments',
        # Section collectors share one parameter shape (IsAdmin) so they can be
        # invoked uniformly; not every section currently uses it.
        'PSReviewUnusedParameter',
        # 1.1.1.1 is a deliberate connectivity probe, not a remote target.
        'PSAvoidUsingComputerNameHardcoded'
    )
}
