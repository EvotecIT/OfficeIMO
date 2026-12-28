#!/usr/bin/env python3
"""Extract the Gaussian sequence of the AV1 specification text, never reference implementation code."""
import argparse
import hashlib
import html
import pathlib
import re

# https://aomediacodec.github.io/av1-spec/
SPEC_SHA='acf58a3fdb82a85e25aa7fe19b8fe2a5ccc02884d0e852f2fc9b05ba7aa49609'

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--spec-html',required=True,type=pathlib.Path);p.add_argument('--output-dir',required=True,type=pathlib.Path)
    a=p.parse_args();raw=a.spec_html.read_bytes()
    if hashlib.sha256(raw).hexdigest()!=SPEC_SHA: raise ValueError('Unexpected specification text')
    text=html.unescape(re.sub(r'<[^>]+>','',raw.decode()))
    values=[int(x) for x in re.findall(r'-?\d+',re.search(r'Gaussian_Sequence\[\s*2048\s*\]\s*=\s*\{(.*?)\}',text,re.S).group(1))]
    if len(values)!=2048 or any(not -2048<=x<=2047 or x%4 for x in values): raise ValueError('Unexpected Gaussian sequence')
    code='// Generated numeric facts: AV1 1.0.0 Errata 1, Gaussian_Sequence.\n// Regenerate with GenerateGrainTable.py and the pinned specification page.\nnamespace OfficeIMO.Drawing;\n\ninternal static partial class OfficeAv1FilmGrain {\n    private static readonly short[] GaussianSequence={\n'
    code+=''.join('        '+','.join(map(str,values[i:i+16]))+',\n' for i in range(0,2048,16))
    (a.output_dir/'OfficeAv1FilmGrain.Generated.cs').write_text(code+'    };\n}\n')
