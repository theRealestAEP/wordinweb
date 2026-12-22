# Checks the XOR fixtures, which msoffcrypto-tool does not read, with
# LibreOffice's ww8 filter, an implementation independent of packages/core:
# each must open with "Password1" and give the text of the file it came from.
# soffice runs a Basic macro in a new profile, so no other LibreOffice may run:
#
#   python3 packages/core/test/fixtures/encryption/check-fixtures-libreoffice.py
import os
import subprocess
import tempfile

here = os.path.dirname(os.path.abspath(__file__))
SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"

# Opens $DXW_IN (with the password $DXW_PW when it is set) and writes its text to $DXW_OUT.
MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
Sub DumpText
  Dim args(1) As New com.sun.star.beans.PropertyValue
  args(0).Name = "Hidden" : args(0).Value = True
  args(1).Name = "Password" : args(1).Value = Environ("DXW_PW")
  doc = StarDesktop.loadComponentFromURL(ConvertToURL(Environ("DXW_IN")), "_blank", 0, args())
  n = FreeFile
  Open Environ("DXW_OUT") For Output As #n
  If IsNull(doc) Then
    Print #n, "NOT OPENED"
  Else
    Print #n, doc.getText().getString()
    doc.close(True)
  End If
  Close #n
End Sub
</script:module>
"""


def soffice(profile, *args, env=None):
    subprocess.run([SOFFICE, f"-env:UserInstallation=file://{profile}", "--headless", "--norestore", *args], env=env, check=True, timeout=120)


def text(profile, path, password):
    out = os.path.join(profile, "out.txt")
    env = {**os.environ, "DXW_IN": path, "DXW_PW": password, "DXW_OUT": out}
    soffice(profile, "vnd.sun.star.script:Standard.Module1.DumpText?language=Basic&location=application", env=env)
    with open(out, encoding="utf-8", errors="replace") as f:
        return f.read()


with tempfile.TemporaryDirectory() as profile:
    soffice(profile, "--terminate_after_init")
    with open(os.path.join(profile, "user", "basic", "Standard", "Module1.xba"), "w") as f:
        f.write(MACRO)
    for name, plain in [("xor.doc", "plain.doc"), ("word95-xor.doc", os.path.join("..", "doc", "word95-000114.doc"))]:
        expected = text(profile, os.path.join(here, plain), "")
        assert expected.strip() and expected.strip() != "NOT OPENED", plain
        assert text(profile, os.path.join(here, name), "wrong") .strip() == "NOT OPENED", name
        assert text(profile, os.path.join(here, name), "Password1") == expected, name
        print(name, "ok:", len(expected), "characters")
