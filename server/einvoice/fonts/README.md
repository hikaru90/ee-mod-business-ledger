# Fonts for invoice PDFs

Inter 4.1 (Regular, SemiBold), © The Inter Project Authors, SIL Open Font License 1.1 (`OFL.txt`; no
reserved font name). Source: <https://github.com/rsms/inter/releases/tag/v4.1>, `extras/ttf/`.

Cut down to Latin (incl. Vietnamese), Greek and Cyrillic with fonttools 4.60.1, once per weight:

```sh
pyftsubset Inter-Regular.ttf --no-hinting --layout-features=kern,mark,mkmk,ccmp,tnum \
  --unicodes=U+0020-007E,U+00A0-024F,U+0259,U+02BB-02DD,U+0300-0304,U+0306-030C,U+0326-0328,U+0370-03FF,U+0400-045F,U+0490-0491,U+1E00-1EFF,U+2010-2027,U+202F,U+2030-203A,U+2044,U+2070-2079,U+2080-2089,U+20A0-20BF,U+2116,U+2122,U+2126,U+2190-2193,U+2212,U+2215,U+221A,U+2248,U+2260,U+2264-2265,U+2713
```

`pdf.ts` refuses a character these files do not contain instead of printing an empty box.
