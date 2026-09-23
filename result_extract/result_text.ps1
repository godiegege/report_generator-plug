# result_extract/result_text.ps1
# 结果识别的本机文字提取（Windows PowerShell 5.1，仅用 .NET 自带组件，不依赖 Office）。
# 由 modArkFileText 释放到临时目录后以隐藏窗口执行：
#   powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File result_text.ps1 -Source <文件> -Output <输出>
# 支持 PDF（文字层；FlateDecode、对象流、ToUnicode/WinAnsi 字体、表单 XObject）与 DOCX
# （正文、页眉页脚、表格按 Tab/换行排列）。输出文件为 UTF-16：成功以 "OK:" 开头，
# 失败以 "ERR:" 开头并跟错误代码。只读源文件，不写入源文件所在目录。
# 修改后须运行 python tools/build_result_text_script_module.py 重新生成 modArkResultTextScript.bas。
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Output
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
$script:Latin1 = [Text.Encoding]::GetEncoding(28591)
$script:WinAnsi = [Text.Encoding]::GetEncoding(1252)
$script:Clock = [Diagnostics.Stopwatch]::StartNew()
$TimeLimitSeconds = 120

function Write-Result([string]$text) {
    [IO.File]::WriteAllText($Output, $text, [Text.Encoding]::Unicode)
}

function Stop-Extract([string]$code) {
    throw ('EXTRACT:' + $code)
}

function Assert-Time {
    if ($script:Clock.Elapsed.TotalSeconds -gt $TimeLimitSeconds) { Stop-Extract 'TIMEOUT' }
}

# ---------------------------------------------------------------- PDF 对象层

function Expand-Flate([byte[]]$data) {
    if ($data.Length -lt 3) { return [byte[]]@() }
    $packed = New-Object IO.MemoryStream(, $data)
    $packed.Position = 2   # 跳过 zlib 头
    $inflater = New-Object IO.Compression.DeflateStream($packed, [IO.Compression.CompressionMode]::Decompress)
    $buffer = New-Object IO.MemoryStream
    try {
        $inflater.CopyTo($buffer)
    } catch {
        # 流尾部校验和缺失或截断时保留已解出的部分。
    }
    $inflater.Dispose()
    return $buffer.ToArray()
}

# 在字典文本的最外层查找键，返回值文本（引用、名称、数字、数组、字典或字符串）。
function Get-Entry([string]$dict, [string]$key) {
    if ($null -eq $dict) { return $null }
    $depth = 0
    $i = 0
    $n = $dict.Length
    while ($i -lt $n) {
        $ch = $dict[$i]
        if ($ch -eq '(') { $i = Skip-Literal $dict $i; continue }
        if ($ch -eq '<' -and $i + 1 -lt $n -and $dict[$i + 1] -eq '<') { $depth++; $i += 2; continue }
        if ($ch -eq '>' -and $i + 1 -lt $n -and $dict[$i + 1] -eq '>') { $depth--; $i += 2; continue }
        if ($ch -eq '[') { $depth++; $i++; continue }
        if ($ch -eq ']') { $depth--; $i++; continue }
        if ($ch -eq '/' -and $depth -eq 1) {
            $j = $i + 1
            while ($j -lt $n -and '/<>[]() '.IndexOf($dict[$j]) -lt 0 -and -not [char]::IsWhiteSpace($dict[$j])) { $j++ }
            $name = $dict.Substring($i + 1, $j - $i - 1)
            if ($name -eq $key) { return Read-Value $dict $j }
            # 值紧随键之后；跳过值，避免把名称值误当作键。
            $value = Read-Value $dict $j
            if ($null -ne $value) {
                $k = $j
                while ($k -lt $n -and [char]::IsWhiteSpace($dict[$k])) { $k++ }
                $i = $k + $value.Length
                continue
            }
            $i = $j
            continue
        }
        $i++
    }
    return $null
}

function Skip-Literal([string]$text, [int]$start) {
    $level = 0
    $i = $start
    while ($i -lt $text.Length) {
        $ch = $text[$i]
        if ($ch -eq '\') { $i += 2; continue }
        if ($ch -eq '(') { $level++ }
        elseif ($ch -eq ')') { $level--; if ($level -eq 0) { return $i + 1 } }
        $i++
    }
    return $text.Length
}

function Read-Value([string]$text, [int]$start) {
    $i = $start
    $n = $text.Length
    while ($i -lt $n -and [char]::IsWhiteSpace($text[$i])) { $i++ }
    if ($i -ge $n) { return $null }
    $ch = $text[$i]
    if ($ch -eq '<' -and $i + 1 -lt $n -and $text[$i + 1] -eq '<') {
        $depth = 0
        $j = $i
        while ($j -lt $n) {
            if ($text[$j] -eq '(') { $j = Skip-Literal $text $j; continue }
            if ($j + 1 -lt $n -and $text[$j] -eq '<' -and $text[$j + 1] -eq '<') { $depth++; $j += 2; continue }
            if ($j + 1 -lt $n -and $text[$j] -eq '>' -and $text[$j + 1] -eq '>') {
                $depth--; $j += 2
                if ($depth -eq 0) { return $text.Substring($i, $j - $i) }
                continue
            }
            $j++
        }
        return $text.Substring($i)
    }
    if ($ch -eq '[') {
        $depth = 0
        $j = $i
        while ($j -lt $n) {
            if ($text[$j] -eq '(') { $j = Skip-Literal $text $j; continue }
            if ($text[$j] -eq '[') { $depth++ }
            elseif ($text[$j] -eq ']') { $depth--; if ($depth -eq 0) { return $text.Substring($i, $j - $i + 1) } }
            $j++
        }
        return $text.Substring($i)
    }
    if ($ch -eq '(') { return $text.Substring($i, (Skip-Literal $text $i) - $i) }
    if ($ch -eq '<') {
        $j = $text.IndexOf('>', $i)
        if ($j -lt 0) { return $text.Substring($i) }
        return $text.Substring($i, $j - $i + 1)
    }
    $m = [regex]::Match($text.Substring($i, [Math]::Min(64, $n - $i)), '^(\d+\s+\d+\s+R\b|/[^\s/<>\[\]()]*|[+-]?[\d.]+|true|false|null)')
    if ($m.Success) { return $m.Value }
    return $null
}

function Get-RefNumber([string]$value) {
    if ($null -eq $value) { return -1 }
    $m = [regex]::Match($value, '^\s*(\d+)\s+\d+\s+R')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return -1
}

# 值为引用时取被引用对象的字典文本，否则原样返回。
function Resolve-Value([string]$value) {
    $num = Get-RefNumber $value
    if ($num -lt 0) { return $value }
    if ($script:Objects.ContainsKey($num)) { return $script:Objects[$num].Dict }
    return $null
}

function Get-StreamBytes([int]$num) {
    if (-not $script:Objects.ContainsKey($num)) { return $null }
    $obj = $script:Objects[$num]
    if ($null -eq $obj.Data) { return $null }
    if ($null -ne $obj.Decoded) { return $obj.Decoded }
    $data = $script:Latin1.GetBytes($obj.Data)
    $filter = Get-Entry $obj.Dict 'Filter'
    if ($null -ne $filter) {
        if ($filter -match 'FlateDecode|/Fl\b') {
            $data = Expand-Flate $data
        }
        if ($filter -match 'DCTDecode|JPXDecode|CCITT|JBIG2|LZW|ASCII85|RunLength') {
            $data = [byte[]]@()
        }
    }
    $obj.Decoded = $data
    return $data
}

function Get-StreamText([int]$num) {
    $data = Get-StreamBytes $num
    if ($null -eq $data) { return '' }
    return $script:Latin1.GetString($data)
}

function Read-PdfObjects([string]$raw) {
    $script:Objects = @{}
    $pattern = [regex]'(?<![0-9])(\d+)\s+(\d+)\s+obj\b'
    foreach ($m in $pattern.Matches($raw)) {
        Assert-Time
        $num = [int]$m.Groups[1].Value
        $start = $m.Index + $m.Length
        $endObj = $raw.IndexOf('endobj', $start, [StringComparison]::Ordinal)
        if ($endObj -lt 0) { $endObj = $raw.Length }
        $streamAt = $raw.IndexOf('stream', $start, [StringComparison]::Ordinal)
        $dict = $null
        $data = $null
        if ($streamAt -ge 0 -and $streamAt -lt $endObj) {
            $dict = $raw.Substring($start, $streamAt - $start)
            $dataStart = $streamAt + 6
            if ($raw[$dataStart] -eq "`r") { $dataStart++ }
            if ($raw[$dataStart] -eq "`n") { $dataStart++ }
            $length = -1
            $lengthValue = Get-Entry $dict 'Length'
            if ($null -ne $lengthValue) {
                $ref = Get-RefNumber $lengthValue
                if ($ref -ge 0) {
                    $lm = [regex]::Match($raw, '(?<![0-9])' + $ref + '\s+\d+\s+obj\s*(\d+)')
                    if ($lm.Success) { $length = [int]$lm.Groups[1].Value }
                } elseif ($lengthValue -match '^\d+$') {
                    $length = [int]$lengthValue
                }
            }
            $endStream = -1
            if ($length -ge 0 -and $dataStart + $length -le $raw.Length) {
                $probe = $raw.IndexOf('endstream', $dataStart + $length, [StringComparison]::Ordinal)
                if ($probe -ge 0 -and $probe - ($dataStart + $length) -le 4) { $endStream = $dataStart + $length }
            }
            if ($endStream -lt 0) {
                $endStream = $raw.IndexOf('endstream', $dataStart, [StringComparison]::Ordinal)
                if ($endStream -lt 0) { $endStream = $raw.Length }
                while ($endStream -gt $dataStart -and ($raw[$endStream - 1] -eq "`n" -or $raw[$endStream - 1] -eq "`r")) { $endStream-- }
            }
            $data = $raw.Substring($dataStart, $endStream - $dataStart)
            $endObj = $raw.IndexOf('endobj', $dataStart + $data.Length, [StringComparison]::Ordinal)
            if ($endObj -lt 0) { $endObj = $raw.Length }
        } else {
            $dict = $raw.Substring($start, $endObj - $start)
        }
        $script:Objects[$num] = @{ Dict = $dict.Trim(); Data = $data; Decoded = $null }
    }
    # 对象流（PDF 1.5+）里的对象：只补充未单独定义的对象。
    foreach ($num in @($script:Objects.Keys)) {
        $obj = $script:Objects[$num]
        if ($null -eq $obj.Data -or $obj.Dict -notmatch '/Type\s*/ObjStm') { continue }
        $text = Get-StreamText $num
        $count = [int](Get-Entry $obj.Dict 'N')
        $first = [int](Get-Entry $obj.Dict 'First')
        $header = [regex]::Matches($text.Substring(0, [Math]::Min($first, $text.Length)), '\d+')
        for ($k = 0; $k -lt $count -and 2 * $k + 1 -lt $header.Count; $k++) {
            $inner = [int]$header[2 * $k].Value
            $offset = $first + [int]$header[2 * $k + 1].Value
            $next = $text.Length
            if (2 * $k + 3 -lt $header.Count) { $next = $first + [int]$header[2 * $k + 3].Value }
            if (-not $script:Objects.ContainsKey($inner) -and $offset -lt $text.Length) {
                $script:Objects[$inner] = @{ Dict = $text.Substring($offset, $next - $offset).Trim(); Data = $null; Decoded = $null }
            }
        }
    }
}

# ---------------------------------------------------------------- 页面与字体

function Get-Pages {
    $pages = New-Object Collections.ArrayList
    $catalog = $null
    foreach ($num in ($script:Objects.Keys | Sort-Object)) {
        if ($script:Objects[$num].Dict -match '/Type\s*/Catalog') { $catalog = $script:Objects[$num].Dict }
    }
    if ($null -ne $catalog) {
        $root = Get-RefNumber (Get-Entry $catalog 'Pages')
        if ($root -ge 0) { Add-PageNode $pages $root $null 0 }
    }
    if ($pages.Count -eq 0) {
        foreach ($num in ($script:Objects.Keys | Sort-Object)) {
            $dict = $script:Objects[$num].Dict
            if ($dict -match '/Type\s*/Page(?![s\w])') {
                [void]$pages.Add(@{ Dict = $dict; Resources = (Resolve-Value (Get-Entry $dict 'Resources')) })
            }
        }
    }
    return , $pages
}

function Add-PageNode($pages, [int]$num, $inherited, [int]$depth) {
    if ($depth -gt 32 -or -not $script:Objects.ContainsKey($num)) { return }
    $dict = $script:Objects[$num].Dict
    $resources = Resolve-Value (Get-Entry $dict 'Resources')
    if ($null -eq $resources) { $resources = $inherited }
    $kids = Get-Entry $dict 'Kids'
    if ($null -ne $kids) {
        foreach ($m in [regex]::Matches($kids, '(\d+)\s+\d+\s+R')) {
            Add-PageNode $pages ([int]$m.Groups[1].Value) $resources ($depth + 1)
        }
    } else {
        [void]$pages.Add(@{ Dict = $dict; Resources = $resources })
    }
}

function Get-DictEntries([string]$dict) {
    $entries = [ordered]@{}
    if ($null -eq $dict) { return $entries }
    foreach ($m in [regex]::Matches($dict, '/([^\s/<>\[\]()]+)\s*(\d+\s+\d+\s+R|<<)')) {
        $name = $m.Groups[1].Value
        if (-not $entries.Contains($name)) {
            $entries[$name] = Get-Entry $dict $name
        }
    }
    return $entries
}

function Get-Font([string]$fontValue) {
    $key = $fontValue
    if ($script:FontCache.ContainsKey($key)) { return $script:FontCache[$key] }
    $dict = Resolve-Value $fontValue
    $font = @{ Map = @{}; Bytes = 1; Simple = $true; Glyphs = @{}; DefaultGlyph = 500.0 }
    if ($null -ne $dict) {
        if ($dict -match '/Subtype\s*/Type0') {
            $font.Bytes = 2
            $font.Simple = $false
            $font.DefaultGlyph = 1000.0
            $descendants = Resolve-Value (Get-Entry $dict 'DescendantFonts')
            if ($null -ne $descendants) {
                $cid = $descendants
                $ref = [regex]::Match($descendants, '(\d+)\s+\d+\s+R')
                if ($ref.Success) { $cid = Resolve-Value $ref.Value }
                $dw = Get-Entry $cid 'DW'
                if ($null -ne $dw) { $font.DefaultGlyph = [double]$dw }
                Read-CidWidths (Resolve-Value (Get-Entry $cid 'W')) $font
            }
        } else {
            $firstChar = Get-Entry $dict 'FirstChar'
            $widths = Resolve-Value (Get-Entry $dict 'Widths')
            if ($null -ne $firstChar -and $null -ne $widths) {
                $code = [int]$firstChar
                foreach ($m in [regex]::Matches($widths, '[+-]?(?:\d+\.?\d*|\.\d+)')) {
                    $font.Glyphs[$code] = [double]$m.Value
                    $code++
                }
            }
        }
        $toUnicode = Get-RefNumber (Get-Entry $dict 'ToUnicode')
        if ($toUnicode -ge 0) { Read-CMap (Get-StreamText $toUnicode) $font }
    }
    $script:FontCache[$key] = $font
    return $font
}

# CID 字体宽度表：c [w1 w2 ...] 或 cfirst clast w，单位为千分之一字号。
function Read-CidWidths([string]$w, $font) {
    if ($null -eq $w) { return }
    $tokens = @([regex]::Matches($w, '\[|\]|[+-]?(?:\d+\.?\d*|\.\d+)') | ForEach-Object { $_.Value })
    $i = 0
    if ($tokens.Count -gt 0 -and $tokens[0] -eq '[') { $i = 1 }
    while ($i -lt $tokens.Count) {
        if ($tokens[$i] -eq ']') { break }
        $first = [int][double]$tokens[$i]
        if ($i + 1 -ge $tokens.Count) { break }
        if ($tokens[$i + 1] -eq '[') {
            $i += 2
            $code = $first
            while ($i -lt $tokens.Count -and $tokens[$i] -ne ']') {
                $font.Glyphs[$code] = [double]$tokens[$i]
                $code++
                $i++
            }
            $i++
        } else {
            if ($i + 2 -ge $tokens.Count) { break }
            $last = [int][double]$tokens[$i + 1]
            $width = [double]$tokens[$i + 2]
            if ($last - $first -le 65535) {
                for ($code = $first; $code -le $last; $code++) { $font.Glyphs[$code] = $width }
            }
            $i += 3
        }
    }
}

function ConvertFrom-Utf16Hex([string]$hex) {
    $hex = $hex -replace '[^0-9A-Fa-f]', ''
    $sb = New-Object Text.StringBuilder
    for ($i = 0; $i + 3 -lt $hex.Length; $i += 4) {
        [void]$sb.Append([char][Convert]::ToInt32($hex.Substring($i, 4), 16))
    }
    if ($hex.Length -eq 2) { [void]$sb.Append([char][Convert]::ToInt32($hex, 16)) }
    return $sb.ToString()
}

function Read-CMap([string]$cmap, $font) {
    $space = [regex]::Match($cmap, 'begincodespacerange\s*<([0-9A-Fa-f]+)>')
    if ($space.Success) { $font.Bytes = [Math]::Max(1, [int]($space.Groups[1].Value.Length / 2)) }
    $font.Simple = ($font.Bytes -eq 1)
    foreach ($block in [regex]::Matches($cmap, 'beginbfchar(.*?)endbfchar', 'Singleline')) {
        foreach ($m in [regex]::Matches($block.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>')) {
            $font.Map[[Convert]::ToInt32($m.Groups[1].Value, 16)] = ConvertFrom-Utf16Hex $m.Groups[2].Value
        }
    }
    foreach ($block in [regex]::Matches($cmap, 'beginbfrange(.*?)endbfrange', 'Singleline')) {
        $body = $block.Groups[1].Value
        foreach ($m in [regex]::Matches($body, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]*>|\[[^\]]*\])')) {
            $low = [Convert]::ToInt32($m.Groups[1].Value, 16)
            $high = [Convert]::ToInt32($m.Groups[2].Value, 16)
            if ($high - $low -gt 65535) { continue }
            $target = $m.Groups[3].Value
            if ($target.StartsWith('[')) {
                $items = [regex]::Matches($target, '<([0-9A-Fa-f]*)>')
                for ($c = $low; $c -le $high -and $c - $low -lt $items.Count; $c++) {
                    $font.Map[$c] = ConvertFrom-Utf16Hex $items[$c - $low].Groups[1].Value
                }
            } else {
                $baseText = ConvertFrom-Utf16Hex $target
                if ($baseText.Length -eq 0) { continue }
                $prefix = $baseText.Substring(0, $baseText.Length - 1)
                $last = [int][char]$baseText[$baseText.Length - 1]
                for ($c = $low; $c -le $high; $c++) {
                    $font.Map[$c] = $prefix + [char]($last + $c - $low)
                }
            }
        }
    }
}

# ---------------------------------------------------------------- 内容流

function ConvertFrom-PdfString([string]$token) {
    if ($token.StartsWith('<')) {
        $hex = $token.Substring(1, $token.Length - 2) -replace '[^0-9A-Fa-f]', ''
        if ($hex.Length % 2 -eq 1) { $hex += '0' }
        $bytes = New-Object byte[] ($hex.Length / 2)
        for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($hex.Substring(2 * $i, 2), 16) }
        return , $bytes
    }
    $body = $token.Substring(1, $token.Length - 2)
    $out = New-Object Collections.Generic.List[byte]
    $i = 0
    while ($i -lt $body.Length) {
        $ch = $body[$i]
        if ($ch -ne '\') { $out.Add([byte][int]$ch); $i++; continue }
        $i++
        if ($i -ge $body.Length) { break }
        $e = $body[$i]
        switch -CaseSensitive ($e) {
            'n' { $out.Add(10); $i++ }
            'r' { $out.Add(13); $i++ }
            't' { $out.Add(9); $i++ }
            'b' { $out.Add(8); $i++ }
            'f' { $out.Add(12); $i++ }
            "`r" { $i++; if ($i -lt $body.Length -and $body[$i] -eq "`n") { $i++ } }
            "`n" { $i++ }
            default {
                if ($e -ge '0' -and $e -le '7') {
                    $oct = [regex]::Match($body.Substring($i, [Math]::Min(3, $body.Length - $i)), '^[0-7]{1,3}').Value
                    $out.Add([byte]([Convert]::ToInt32($oct, 8) -band 255))
                    $i += $oct.Length
                } else {
                    $out.Add([byte][int]$e); $i++
                }
            }
        }
    }
    return , $out.ToArray()
}

# 按字体解码显示字符串：返回文字与以字号为单位的前移量（按字体宽度表，缺省按半字宽估算）。
function Read-FontString([byte[]]$bytes, $font) {
    if ($null -eq $font) {
        $plain = $script:WinAnsi.GetString($bytes)
        return @{ Text = $plain; Ems = 0.5 * $plain.Length }
    }
    $sb = New-Object Text.StringBuilder
    $ems = 0.0
    $step = $font.Bytes
    for ($i = 0; $i + $step - 1 -lt $bytes.Length; $i += $step) {
        $code = 0
        for ($k = 0; $k -lt $step; $k++) { $code = $code * 256 + $bytes[$i + $k] }
        if ($font.Glyphs.ContainsKey($code)) { $ems += $font.Glyphs[$code] / 1000.0 } else { $ems += $font.DefaultGlyph / 1000.0 }
        if ($font.Map.ContainsKey($code)) {
            [void]$sb.Append($font.Map[$code])
        } elseif ($font.Simple) {
            [void]$sb.Append($script:WinAnsi.GetString($bytes, $i, 1))
        }
    }
    return @{ Text = $sb.ToString(); Ems = $ems }
}

$script:TokenPattern = [regex]('\((?:\\[\s\S]|[^\\()]|\((?:\\[\s\S]|[^\\()])*\))*\)' +
    '|<<|>>|<[0-9A-Fa-f\s]*>|\[|\]|/[^\s/<>\[\]()%{}]*|[+-]?(?:\d+\.?\d*|\.\d+)' +
    '|%[^\r\n]*|[A-Za-z''"*][A-Za-z0-9*''"]*')

function Get-Number($operands, [int]$fromEnd) {
    $value = 0.0
    [void][double]::TryParse([string]$operands[$operands.Count - $fromEnd],
        [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$value)
    return $value
}

# 矩阵按 PDF 约定为 [a b c d e f]；返回 m1 × m2。
function Join-Matrix([double[]]$m1, [double[]]$m2) {
    return [double[]]@(
        ($m1[0] * $m2[0] + $m1[1] * $m2[2]), ($m1[0] * $m2[1] + $m1[1] * $m2[3]),
        ($m1[2] * $m2[0] + $m1[3] * $m2[2]), ($m1[2] * $m2[1] + $m1[3] * $m2[3]),
        ($m1[4] * $m2[0] + $m1[5] * $m2[2] + $m2[4]), ($m1[4] * $m2[1] + $m1[5] * $m2[3] + $m2[5]))
}

function New-Matrix($operands) {
    return [double[]]@((Get-Number $operands 6), (Get-Number $operands 5), (Get-Number $operands 4),
        (Get-Number $operands 3), (Get-Number $operands 2), (Get-Number $operands 1))
}

function Test-StringToken([string]$token) {
    return $token.StartsWith('(') -or ($token.StartsWith('<') -and -not $token.StartsWith('<<'))
}

# 解释内容流，把每段显示文字连同页面坐标、估算宽度记入 $state.Runs。
function Add-ContentText([string]$content, [string]$resources, $state, [int]$depth, [double[]]$baseCtm) {
    if ($depth -gt 4) { return }
    $fonts = Get-DictEntries (Resolve-Value (Get-Entry $resources 'Font'))
    $xobjects = Get-DictEntries (Resolve-Value (Get-Entry $resources 'XObject'))
    $operands = New-Object Collections.ArrayList
    $stack = New-Object Collections.Stack
    $ctm = $baseCtm
    $tm = [double[]]@(1, 0, 0, 1, 0, 0)
    $tlm = $tm
    $font = $null
    $fontSize = 10.0
    $leading = 0.0
    $charSpacing = 0.0
    $wordSpacing = 0.0
    $horizontalScale = 1.0
    $skipUntilEI = $false
    foreach ($m in $script:TokenPattern.Matches($content)) {
        $token = $m.Value
        if ($skipUntilEI) { if ($token -eq 'EI') { $skipUntilEI = $false }; continue }
        $first = $token[0]
        if ($first -eq '%') { continue }
        $isOperator = ($first -match "[A-Za-z'`"*]") -and $token -ne 'true' -and $token -ne 'false' -and $token -ne 'null'
        if (-not $isOperator) { [void]$operands.Add($token); continue }
        $shown = $null
        $ems = 0.0
        switch -CaseSensitive ($token) {
            'q' { $stack.Push($ctm) }
            'Q' { if ($stack.Count -gt 0) { $ctm = $stack.Pop() } }
            'cm' { if ($operands.Count -ge 6) { $ctm = Join-Matrix (New-Matrix $operands) $ctm } }
            'BT' { $tm = [double[]]@(1, 0, 0, 1, 0, 0); $tlm = $tm }
            'Tf' {
                if ($operands.Count -ge 2) {
                    $name = ([string]$operands[$operands.Count - 2]).TrimStart('/')
                    if ($fonts.Contains($name)) { $font = Get-Font $fonts[$name] } else { $font = $null }
                    $fontSize = Get-Number $operands 1
                }
            }
            'TL' { if ($operands.Count -ge 1) { $leading = Get-Number $operands 1 } }
            'Tc' { if ($operands.Count -ge 1) { $charSpacing = Get-Number $operands 1 } }
            'Tw' { if ($operands.Count -ge 1) { $wordSpacing = Get-Number $operands 1 } }
            'Tz' { if ($operands.Count -ge 1) { $horizontalScale = (Get-Number $operands 1) / 100.0 } }
            { $_ -eq 'Td' -or $_ -eq 'TD' } {
                if ($operands.Count -ge 2) {
                    $ty = Get-Number $operands 1
                    if ($token -eq 'TD') { $leading = -$ty }
                    $tlm = Join-Matrix ([double[]]@(1, 0, 0, 1, (Get-Number $operands 2), $ty)) $tlm
                    $tm = $tlm
                }
            }
            'Tm' { if ($operands.Count -ge 6) { $tlm = New-Matrix $operands; $tm = $tlm } }
            'T*' { $tlm = Join-Matrix ([double[]]@(1, 0, 0, 1, 0, -$leading)) $tlm; $tm = $tlm }
            { $_ -eq 'Tj' -or $_ -eq "'" -or $_ -eq '"' } {
                if ($token -eq '"' -and $operands.Count -ge 3) {
                    $wordSpacing = Get-Number $operands 3
                    $charSpacing = Get-Number $operands 2
                }
                if ($token -ne 'Tj') { $tlm = Join-Matrix ([double[]]@(1, 0, 0, 1, 0, -$leading)) $tlm; $tm = $tlm }
                if ($operands.Count -ge 1 -and (Test-StringToken ([string]$operands[$operands.Count - 1]))) {
                    $decoded = Read-FontString (ConvertFrom-PdfString ([string]$operands[$operands.Count - 1])) $font
                    $shown = $decoded.Text
                    $ems = $decoded.Ems
                }
            }
            'TJ' {
                $piece = New-Object Text.StringBuilder
                $ems = 0.0
                foreach ($op in $operands) {
                    $s = [string]$op
                    if (Test-StringToken $s) {
                        $decoded = Read-FontString (ConvertFrom-PdfString $s) $font
                        [void]$piece.Append($decoded.Text)
                        $ems += $decoded.Ems
                    } elseif ($s -match '^[+-]?[\d.]+$') {
                        $ems -= [double]$s / 1000.0
                        if ([double]$s -lt -250) { [void]$piece.Append(' ') }
                    }
                }
                $shown = $piece.ToString()
            }
            'Do' {
                if ($operands.Count -ge 1) {
                    $name = ([string]$operands[$operands.Count - 1]).TrimStart('/')
                    if ($xobjects.Contains($name)) {
                        $ref = Get-RefNumber $xobjects[$name]
                        if ($ref -ge 0 -and $script:Objects.ContainsKey($ref) -and
                            $script:Objects[$ref].Dict -match '/Subtype\s*/Form') {
                            $formDict = $script:Objects[$ref].Dict
                            $formResources = Resolve-Value (Get-Entry $formDict 'Resources')
                            if ($null -eq $formResources) { $formResources = $resources }
                            $formCtm = $ctm
                            $matrix = Get-Entry $formDict 'Matrix'
                            if ($null -ne $matrix) {
                                $nums = @([regex]::Matches($matrix, '[+-]?(?:\d+\.?\d*|\.\d+)') | ForEach-Object { [double]$_.Value })
                                if ($nums.Count -eq 6) { $formCtm = Join-Matrix ([double[]]$nums) $ctm }
                            }
                            Add-ContentText (Get-StreamText $ref) $formResources $state ($depth + 1) $formCtm
                        }
                    }
                }
            }
            'ID' { $skipUntilEI = $true }
        }
        if ($null -ne $shown -and $shown.Length -gt 0) {
            $device = Join-Matrix $tm $ctm
            $size = $fontSize * [Math]::Sqrt([Math]::Abs($device[2] * $device[2] + $device[3] * $device[3]))
            if ($size -lt 0.5) { $size = 0.5 }
            $spaces = @($shown.ToCharArray() | Where-Object { $_ -eq ' ' }).Count
            # 文字空间内的前移量：字宽 × 字号 + 字符/单词间距，再乘水平缩放。
            $advance = ($ems * $fontSize + $charSpacing * $shown.Length + $wordSpacing * $spaces) * $horizontalScale
            $xScale = [Math]::Sqrt([Math]::Abs($device[0] * $device[0] + $device[1] * $device[1]))
            [void]$state.Runs.Add(@{ X = $device[4]; Y = $device[5]; Size = $size
                End = $device[4] + $advance * $xScale; Text = $shown })
            # 文字显示后沿当前方向前移，后续未重新定位的文字接在其后。
            $tm = [double[]]@($tm[0], $tm[1], $tm[2], $tm[3], ($tm[4] + $advance * $tm[0]), ($tm[5] + $advance * $tm[1]))
        }
        $operands.Clear()
        Assert-Time
    }
}

# 按坐标重排：纵坐标相近的文字归为一行，行内按横坐标排序；间距大于约一个字宽记为 Tab
# （表格单元格），小间距记为空格，字距调整造成的拆分直接拼接。
function Format-Runs($runs) {
    $sorted = @($runs | Sort-Object @{ Expression = { -$_.Y } }, @{ Expression = { $_.X } })
    $lines = New-Object Collections.ArrayList
    $current = $null
    foreach ($run in $sorted) {
        if ($null -ne $current -and [Math]::Abs($current.Y - $run.Y) -le 0.4 * [Math]::Max($current.Size, $run.Size)) {
            [void]$current.Runs.Add($run)
        } else {
            $current = @{ Y = $run.Y; Size = $run.Size; Runs = (New-Object Collections.ArrayList) }
            [void]$current.Runs.Add($run)
            [void]$lines.Add($current)
        }
    }
    $sb = New-Object Text.StringBuilder
    foreach ($line in $lines) {
        $previous = $null
        foreach ($run in @($line.Runs | Sort-Object @{ Expression = { $_.X } })) {
            if ($null -ne $previous) {
                $gap = $run.X - $previous.End
                # 大幅重叠说明前移量估计失真（字宽表缺失或不准），按单元格分隔处理。
                if ($gap -gt 1.2 * $run.Size -or $gap -lt -0.3 * $run.Size) {
                    [void]$sb.Append("`t")
                } elseif ($gap -gt 0.25 * $run.Size -and -not $previous.Text.EndsWith(' ') -and -not $run.Text.StartsWith(' ')) {
                    [void]$sb.Append(' ')
                }
            }
            [void]$sb.Append($run.Text)
            $previous = $run
        }
        [void]$sb.Append("`n")
    }
    return $sb.ToString()
}

function Get-PdfText([string]$path) {
    $bytes = [IO.File]::ReadAllBytes($path)
    $raw = $script:Latin1.GetString($bytes)
    $head = $raw.IndexOf('%PDF-', [StringComparison]::Ordinal)
    if ($head -lt 0 -or $head -gt 1024) { Stop-Extract 'NOT_PDF' }
    if ($raw -match 'trailer[\s\S]{0,400}?/Encrypt\s' -or $raw -match '/Type\s*/XRef[^>]*/Encrypt\s') { Stop-Extract 'ENCRYPTED' }
    Read-PdfObjects $raw
    $script:FontCache = @{}
    $pages = Get-Pages
    $all = New-Object Text.StringBuilder
    $pageNumber = 0
    foreach ($page in $pages) {
        $pageNumber++
        $state = @{ Runs = (New-Object Collections.ArrayList) }
        $contents = Get-Entry $page.Dict 'Contents'
        $content = New-Object Text.StringBuilder
        if ($null -ne $contents) {
            foreach ($m in [regex]::Matches($contents, '(\d+)\s+\d+\s+R')) {
                [void]$content.Append((Get-StreamText ([int]$m.Groups[1].Value))).Append("`n")
            }
        }
        Add-ContentText $content.ToString() $page.Resources $state 0 ([double[]]@(1, 0, 0, 1, 0, 0))
        [void]$all.Append('[Page ').Append($pageNumber).Append(']').Append("`n")
        [void]$all.Append((Format-Runs $state.Runs))
    }
    return $all.ToString()
}

# ---------------------------------------------------------------- DOCX

function Add-WordNode($node, $sb, [bool]$inCell) {
    foreach ($child in $node.ChildNodes) {
        switch ($child.LocalName) {
            't' { [void]$sb.Append($child.InnerText) }
            'tab' { [void]$sb.Append("`t") }
            { $_ -eq 'br' -or $_ -eq 'cr' } { [void]$sb.Append($(if ($inCell) { ' ' } else { "`n" })) }
            'p' {
                Add-WordNode $child $sb $inCell
                [void]$sb.Append($(if ($inCell) { ' ' } else { "`n" }))
            }
            'tc' {
                $cell = New-Object Text.StringBuilder
                Add-WordNode $child $cell $true
                [void]$sb.Append($cell.ToString().Trim()).Append("`t")
            }
            'tr' { Add-WordNode $child $sb $false; [void]$sb.Append("`n") }
            { $_ -eq 'instrText' -or $_ -eq 'delText' } { }
            default { Add-WordNode $child $sb $inCell }
        }
    }
}

function Get-DocxText([string]$path) {
    Add-Type -AssemblyName System.IO.Compression
    $stream = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    try {
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Read)
        $parts = @($zip.Entries | Where-Object { $_.FullName -match '^word/(header\d*|document|footer\d*)\.xml$' } |
            Sort-Object { if ($_.FullName -match 'header') { 0 } elseif ($_.FullName -match 'document') { 1 } else { 2 } }, FullName)
        if ($parts.Count -eq 0) { Stop-Extract 'NOT_DOCX' }
        $sb = New-Object Text.StringBuilder
        foreach ($entry in $parts) {
            $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            $xml = New-Object Xml.XmlDocument
            $xml.XmlResolver = $null
            $xml.LoadXml($reader.ReadToEnd())
            $reader.Dispose()
            Add-WordNode $xml.DocumentElement $sb $false
            [void]$sb.Append("`n")
        }
        $zip.Dispose()
        return $sb.ToString()
    } finally {
        $stream.Dispose()
    }
}

# ---------------------------------------------------------------- 入口

try {
    switch ([IO.Path]::GetExtension($Source).ToLowerInvariant()) {
        '.pdf' { $text = Get-PdfText $Source }
        '.docx' { $text = Get-DocxText $Source }
        default { Stop-Extract 'UNSUPPORTED' }
    }
    Write-Result ('OK:' + $text)
    exit 0
} catch {
    $message = $_.Exception.Message
    if ($message -like 'EXTRACT:*') { $message = $message.Substring(8) } else { $message = 'FAILED ' + $message }
    Write-Result ('ERR:' + $message)
    exit 4
}
