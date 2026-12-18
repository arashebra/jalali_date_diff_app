# Release checklist

- [ ] Create/activate `venv` and install `requirements.txt`.
- [ ] Run the app and test with `.xlsx` and `.xlsm` sample workbooks.
- [ ] Build `dist/JalaliDateDiff.exe` using `build_exe.bat`.
- [ ] Test the EXE on a Windows machine without Python.
- [ ] Install Inno Setup 6 and run `build_installer.bat`.
- [ ] Test `installer_output/JalaliDateDiff-Setup.exe` on a clean Windows machine.
- [ ] Create a GitHub Release with tag `vX.Y.Z`.
- [ ] Upload only the tested installer as a Release asset.
