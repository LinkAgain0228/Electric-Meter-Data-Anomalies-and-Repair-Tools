
$search_paths = @(
    "C:\Python*\python.exe",
    "C:\Program Files\Python*\python.exe",
    "C:\Program Files (x86)\Python*\python.exe",
    "C:\Users\admin\AppData\Local\Programs\Python*\python.exe"
)

foreach ($path in $search_paths) {
    $found = Get-ChildItem -Path $path -ErrorAction SilentlyContinue
    if ($found) {
        Write-Output $found.FullName
        exit 0 # Exit after first match
    }
}

Write-Output "Python not found in common locations."
exit 1
