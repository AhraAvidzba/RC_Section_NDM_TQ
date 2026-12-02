function Export-AllVba([object]$Book, [string]$Path) {
    $writer = New-Object IO.StreamWriter($Path, $false, (New-Object Text.UTF8Encoding($true)))
    try {
        $writer.WriteLine('VBA PROJECT EXPORT')
        $writer.WriteLine("Workbook: $($Book.Name)")
        $writer.WriteLine("Date: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
        foreach ($component in $Book.VBProject.VBComponents) {
            $module = $component.CodeModule
            $writer.WriteLine(('=' * 100))
            $writer.WriteLine("COMPONENT: $($component.Name)")
            $writer.WriteLine("TYPE: $($component.Type)")
            $writer.WriteLine("LINES: $($module.CountOfLines)")
            $writer.WriteLine(('=' * 100))
            if ($module.CountOfLines) { $writer.WriteLine($module.Lines(1, $module.CountOfLines)) }
        }
    } finally { $writer.Dispose() }
}
