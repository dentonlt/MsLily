# Build exe and place in ../
# Remove existing .exe if it exists

# Get basename of our (most likely) Go file ...
$firstMatch = Get-ChildItem *.go
$fn = $firstMatch.Name.SubString(0, $firstMatch.Name.IndexOf("."))

# kill it if running ...
$process = Get-Process | Where-Object -Property ProcessName -like $fn | Select-Object Id
if ($process.Count -ne 0) {
    Write-Output "Trying to stop process ${process.Id} ..."
    Stop-Process $process.Id
}

Write-Output "Calling build $fn ..."
go build "$fn.go"
if ($LASTEXITCODE -ne 0) {
    Write-Output "Build failed. Exiting."
    exit $LASTEXITCODE
}

# remove existing file (if there)
if (Test-Path -Path "..\$fn.exe") {

    Write-Output "Removing old binary .."
    Remove-Item "..\$fn.exe"
    if ($LASTEXITCODE -ne 0) {
        Write-Output "Failed to remove old binary. Exiting."
        exit $LASTEXITCODE
    }
}

# place new file
Write-Output "Placing new binary .."
Move-Item ".\$fn.exe" "..\$fn.exe"
if ($LASTEXITCODE -ne 0) {
    Write-Output "Unknown error placing binary. Exiting."
    exit $LASTEXITCODE
}

# cannot start process here ... dunno why, but it won't be public to Word.

Write-Output "Done!"


