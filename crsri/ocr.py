"""Best-effort local text recognition for the pixels in anonymous submissions.

The Windows inbox OCR API works without an account, network access, or an
extra runtime installation. This check never substitutes for review of images,
indirect clues, and unrecognized text by the supervising AI.
"""
from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

from PIL import Image, ImageOps


# Use Windows PowerShell 5.1 explicitly. PowerShell Core cannot load the WinRT
# projection. The command is fixed: no source names or manuscript text in code.
RECOGNIZE = r"""
$ErrorActionPreference='Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null = [Windows.Storage.Streams.IRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$methods = [System.WindowsRuntimeSystemExtensions].GetMethods()
$async = $methods | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation§1' } | Select-Object -First 1
function Wait-OcrOperation($activity, $type) {
    $task=$async.MakeGenericMethod($type).Invoke($null,@($activity))
    return $task.GetAwaiter().GetResult()
}
$engines=@()
foreach ($language in [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages) {
    if ($language.LanguageTag -match '^(zh|en)(-|$)') {
        $engine=[Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
        if ($engine) { $engines+=$engine }
    }
}
if ($engines.Count -eq 0) { throw 'No installed Chinese or English OCR recognizer' }
Get-ChildItem -LiteralPath $env:CRSRI_LOCAL_OCR -File -Filter '*.png' | Sort-Object Name | ForEach-Object {
    $stream=$bitmap=$null
    $result=@{name=$_.Name; text=@(); error=$false}
    try {
        $item=Wait-OcrOperation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($_.FullName)) ([Windows.Storage.StorageFile])
        $stream=Wait-OcrOperation ($item.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder=Wait-OcrOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap=Wait-OcrOperation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        foreach ($engine in $engines) {
            $recognized=Wait-OcrOperation ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
            $result.text+=$recognized.Text
        }
    } catch { $result.error=$true }
    finally {
        if ($bitmap) { $bitmap.Dispose() }
        if ($stream) { $stream.Dispose() }
    }
    ConvertTo-Json -Compress -InputObject $result
}
""".replace("§",chr(96))


def simplify(value):
    line=unicodedata.normalize("NFKC",value).casefold()
    return "".join(c for c in line if c.isalnum())


def pixels(files,terms):
    sources=[(k,v) for k,v in files.items() if k.startswith("word/media/")]
    if not sources:
        return [],0,0
    if sys.platform!="win32":
        return [],0,len(sources)
    powershell=Path(os.environ.get("SystemRoot",r"C:\Windows"))/"System32"/"WindowsPowerShell"/"v1.0"/"powershell.exe"
    if not powershell.is_file():
        return [],0,len(sources)
    words={simplify(t) for t in terms if len(simplify(t))>=2}
    successes=0
    hits=[]
    for start in range(0,len(sources),24):
        with tempfile.TemporaryDirectory(prefix="crsri-ocr-") as name:
            jobs={}
            for i,(part,blob) in enumerate(sources[start:start+24]):
                try:
                    with Image.open(io.BytesIO(blob)) as original:
                        image=ImageOps.exif_transpose(original)
                        # Temporary PNGs contain visible pixels only. Never edit the original.
                        rgba=image.convert("RGBA")
                        layer=Image.new("RGB",image.size,"white")
                        layer.paste(rgba,mask=rgba.getchannel("A"))
                        ratio=min(2.0,2600/max(image.size))
                        if ratio>1.15 or ratio<1:
                            layer=layer.resize(tuple(max(1,round(v*ratio)) for v in image.size),Image.Resampling.LANCZOS)
                        filename=f"{i:04}.png"
                        layer.save(Path(name)/filename,"PNG")
                        jobs[filename]=part
                except (Image.DecompressionBombError,OSError,ValueError,OverflowError,SyntaxError):
                    continue
            if not jobs:
                continue
            try:
                run=subprocess.run([str(powershell),"-NoProfile","-NoLogo","-NonInteractive","-Command",RECOGNIZE],
                        env=dict(os.environ,CRSRI_LOCAL_OCR=name),stdin=subprocess.DEVNULL,capture_output=True,
                        text=True,encoding="utf-8-sig",timeout=35+8*len(jobs),creationflags=subprocess.CREATE_NO_WINDOW)
                if run.returncode:
                    continue
                for line in run.stdout.splitlines():
                    row=json.loads(line)
                    if row["error"] or row["name"] not in jobs or not row["text"]:
                        continue
                    part=jobs.pop(row["name"])
                    successes+=1
                    recognized=[simplify(raw) for raw in row["text"]]
                    if any(word in raw for raw in recognized for word in words):
                        hits.append(part)
            except (OSError,subprocess.TimeoutExpired,UnicodeError,ValueError,KeyError,TypeError):
                continue
    return hits,successes,len(sources)-successes
