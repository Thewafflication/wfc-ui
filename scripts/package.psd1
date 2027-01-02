# What scripts/Build-Package.ps1 packs: patterns of `git ls-files`.
@{
    Name = 'wfc-ui'
    Folder = 'wfcui'
    About = 'Docking panels, toolbars, a property grid and a terminal for Visual Basic 6 programs: source files for WFC'
    Tags = 'docking,toolbar,ui,wfc,vb6'
    License = 'GPL-3.0-only'
    Files = @(
        'Wfc*.cls'
        'Wfc*.frm'
        'example'
        'README.md'
        'LICENSE'
        'VERSION'
    )
}
