#!/usr/bin/env python3
"""
Macro Payload Generator (SAFE)
- Produces a harmless VBA module that shows a MessageBox and logs a timestamp.
- Intended for awareness training ONLY. No obfuscation, no external calls.

Usage:
  python3 gen_macro.py --out macro.bas --label "Training Demo"
"""
import argparse, pathlib

TEMPLATE = r'''Attribute VB_Name = "TrainingModule"
Option Explicit

' *** TRAINING ONLY — DO NOT USE FOR MALICIOUS PURPOSES ***
' This macro displays a harmless message and stores a timestamp.

Sub AutoOpen()
    Call TrainingNotice
End Sub

Sub Document_Open()
    Call TrainingNotice
End Sub

Sub TrainingNotice()
    Dim ts As String
    ts = Now
    MsgBox "This is a TRAINING macro: " & "{LABEL}" & vbCrLf & "Timestamp: " & ts, vbInformation, "Training Demo"
    ActiveDocument.Variables("TrainingTimestamp").Value = ts
End Sub
'''

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="macro.bas")
    ap.add_argument("--label", default="Security Awareness")
    a = ap.parse_args()
    code = TEMPLATE.replace("{LABEL}", a.label)
    pathlib.Path(a.out).write_text(code, encoding="utf-8")
    print(f"[✓] Wrote harmless training macro: {a.out}")

if __name__ == "__main__":
    main()
