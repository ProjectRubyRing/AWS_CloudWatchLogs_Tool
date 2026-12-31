Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$jst = Resolve-CwlTimeZone 'JST'; $utc = [TimeZoneInfo]::Utc
function Convert-Time { param([string]$Text, $Zone = $utc, [string]$Unit = 'Auto', [string]$Format)
    $p = New-Object Cwl.TimestampParser $Zone, ([Cwl.EpochUnit]$Unit), $Format; [long]$t = 0; $k = [Cwl.TsKind]::None; [string]$w = $null
    if ($p.TryParse($Text, [ref]$t, [ref]$k, [ref]$w)) { return [pscustomobject]@{ Iso = (New-Object DateTime $t).ToString('yyyy-MM-ddTHH:mm:ss.fffffff'); Kind = "$k"; Ticks = $t } }
    return [pscustomobject]@{ Iso = $null; Kind = 'Failed'; Reason = $w } }

Describe '日時の解析' {
    $cases = @(
        @('2026-12-26T01:00:00Z', '2026-12-26T01:00:00.0000000', 'WithZone'), @('2026-12-26T10:00:00.123+09:00', '2026-12-26T01:00:00.1230000', 'WithZone'), @('2026-12-26T10:00:00+0900', '2026-12-26T01:00:00.0000000', 'WithZone'), @('2026-12-26 10:00:00.123456 JST', '2026-12-26T01:00:00.1234560', 'WithZone'),
        @('2026-12-26 01:00:00.123', '2026-12-26T01:00:00.1230000', 'WithoutZone'), @('2026-12-26 01:00:00,123', '2026-12-26T01:00:00.1230000', 'WithoutZone'), @('2026/12/26 1:02:03', '2026-12-26T01:02:03.0000000', 'WithoutZone'), @('2026-12-26 01:00:00.123456789', '2026-12-26T01:00:00.1234567', 'WithoutZone'),
        @('1798246800', '2026-12-26T01:00:00.0000000', 'Epoch'), @('1798246800123', '2026-12-26T01:00:00.1230000', 'Epoch'), @('1798246800123456', '2026-12-26T01:00:00.1234560', 'Epoch'), @('1798246800123456789', '2026-12-26T01:00:00.1234567', 'Epoch'), @('1798246800.5', '2026-12-26T01:00:00.5000000', 'Epoch'),
        @('20261226010203', '2026-12-26T01:02:03.0000000', 'WithoutZone'), @('2026年12月26日 1時2分3秒', '2026-12-26T01:02:03.0000000', 'WithoutZone'), @('令和8年12月26日 10:00:00', '2026-12-26T10:00:00.0000000', 'WithoutZone'), @('2026/12/26 午後 3:04:05', '2026-12-26T15:04:05.0000000', 'WithoutZone'), @('2026/12/26(土) 10:00', '2026-12-26T10:00:00.0000000', 'WithoutZone'),
        @('26/Dec/2026:10:00:00 +0900', '2026-12-26T01:00:00.0000000', 'WithZone'), @('Sat, 26 Dec 2026 01:00:00 GMT', '2026-12-26T01:00:00.0000000', 'WithZone'), @('Dec 26, 2026 1:00:00 PM', '2026-12-26T13:00:00.0000000', 'WithoutZone')
    )
    foreach ($c in $cases) { It "「$($c[0])」" { $r = Convert-Time $c[0]; Assert-Equal $c[1] $r.Iso; Assert-Equal $c[2] $r.Kind }.GetNewClosure() }
    It 'タイムゾーン情報のない日時だけが、入力タイムゾーンの影響を受ける' { Assert-Equal '2026-12-26T01:00:00.0000000' (Convert-Time '2026-12-26 10:00:00' $jst).Iso; Assert-Equal '2026-12-26T10:00:00.0000000' (Convert-Time '2026-12-26T10:00:00Z' $jst).Iso; Assert-Equal '2026-12-26T01:00:00.0000000' (Convert-Time '1798246800' $jst).Iso }
    foreach ($c in @('', '空'), @('2026-02-30 00:00:00', '存在しない'), @('2026-12-26 25:00:00', '存在しない'), @('9999-12-31 24:00:00', '存在しない'), @('1.79825E+12', '指数表記'), @('12/26/2026 01:00:00', '順序'), @('10:00:00', '日付'), @('abc', '解釈できません'), @('2026-12-26 10:00:00 EST', '解釈できません')) { It "不正な値「$($c[0])」は理由を示して失敗する" { $r = Convert-Time $c[0]; Assert-Equal 'Failed' $r.Kind; Assert-Match $c[1] $r.Reason }.GetNewClosure() }
    It '書式を指定して解析できる' { Assert-Equal '2026-12-26T01:02:03.0000000' (Convert-Time '12/26/2026 01:02:03' $utc 'Auto' 'MM/dd/yyyy HH:mm:ss').Iso; Assert-Match '書式' (Convert-Time '2026-12-26' $utc 'Auto' 'MM/dd/yyyy').Reason }
    It '書式指定の二重引用符内にある z をタイムゾーン指定と誤認しない' {
        $r = Convert-Time '2026-12-26 10:00:00z' $jst 'Auto' 'yyyy-MM-dd HH:mm:ss"z"'
        Assert-Equal 'WithoutZone' $r.Kind
        Assert-Equal '2026-12-26T01:00:00.0000000' $r.Iso
    }
    It '範囲外または不完全なタイムゾーンオフセットを拒否する' {
        foreach ($bad in '2026-12-26T10:00:00+14:30', '2026-12-26T10:00:00-15:00', '2026-12-26T10:00:00+09:', '2026-12-26T10:00:00+09:5') {
            Assert-Equal 'Failed' (Convert-Time $bad).Kind $bad
        }
    }
    It 'Epoch の単位を指定できる' { Assert-Equal '2026-12-26T01:00:00.0000000' (Convert-Time '1798246800' $utc 'Seconds').Iso; Assert-Equal '1970-01-21T19:30:46.8000000' (Convert-Time '1798246800' $utc 'Milliseconds').Iso }
    It '夏時間: 存在しない時刻は失敗、重複する時刻は標準時とする' {
        $ny = Resolve-CwlTimeZone 'America/New_York'; Assert-Match '存在しない時刻' (Convert-Time '2026-03-08 02:30:00' $ny).Reason; Assert-Equal '2026-11-01T06:30:00.0000000' (Convert-Time '2026-11-01 01:30:00' $ny).Iso; Assert-Equal '2026-07-01T16:00:00.0000000' (Convert-Time '2026-07-01 12:00:00' $ny).Iso
    }
}

Describe '条件の日時とタイムゾーン' {
    It 'オフセットのない指定は表示タイムゾーンの時刻とみなす' { Assert-Equal (Get-Ticks '2026-12-26T00:00:00Z') (ConvertTo-CwlTicks -Text '2026-12-26 09:00:00' -Zone $jst); Assert-Equal (Get-Ticks '2026-12-26T00:00:00Z') (ConvertTo-CwlTicks -Text '2026-12-26T00:00:00Z' -Zone $jst) }
    It '日付だけの終了指定は、その日の最後の瞬間まで' { Assert-Equal ((Get-Ticks '2026-12-26T15:00:00Z') - 1) (ConvertTo-CwlTicks -Text '2026-12-26' -Zone $jst -End) }
    It '最大日付 9999-12-31 の終了指定で桁あふれしない' { Assert-True ((ConvertTo-CwlTicks -Text '9999-12-31' -Zone $utc -End) -gt 0) }
    It '時刻の指定' { Assert-Equal ([TimeSpan]'22:30:00').Ticks (ConvertTo-CwlTimeOfDay '22:30'); Assert-Equal ([TimeSpan]::TicksPerDay) (ConvertTo-CwlTimeOfDay '24:00'); Assert-Throws { ConvertTo-CwlTimeOfDay '25:00' } '存在しない'; Assert-Throws { ConvertTo-CwlTimeOfDay 'x' } '解釈できません' }
    It '分が 60 以上のオフセットは時に繰り上げずに拒否する' { Assert-Throws { Resolve-CwlTimeZone '+08:60' } '認識できません' }
    It 'タイムゾーンの別名' { foreach ($z in 'JST', 'Asia/Tokyo', 'Tokyo Standard Time') { Assert-Equal 'Tokyo Standard Time' (Resolve-CwlTimeZone $z).Id }; Assert-Equal 330 (Resolve-CwlTimeZone '+05:30').BaseUtcOffset.TotalMinutes; Assert-Throws { Resolve-CwlTimeZone 'Nowhere' } '認識できません' }
}

Describe '集計区間' {
    $c = New-Object Cwl.DisplayClock $jst
    It '表示タイムゾーンの区切りにそろえる (1 日単位は JST の 0 時)' { Assert-Equal (Get-Ticks '2026-12-26T00:00:00+09:00') $c.BucketStart((Get-Ticks '2026-12-26T08:59:59+09:00'), [TimeSpan]::TicksPerDay) }
    It 'ログのない区間も 0 件として作る' { $s = [Cwl.TimeSeriesAnalyzer]::Create((Get-Ticks '2026-12-26T01:00:30Z'), (Get-Ticks '2026-12-26T01:04:10Z'), [TimeSpan]::TicksPerMinute, 200, 1000, $c); Assert-Equal 5 $s.Buckets.Count; Assert-True $s.Buckets[0].Partial; Assert-True (-not $s.Buckets[1].Partial) }
    It '期間に応じた間隔を提案する' { Assert-Equal '30 秒' ([Cwl.TimeSeriesAnalyzer]::IntervalName([Cwl.TimeSeriesAnalyzer]::Suggest([TimeSpan]::TicksPerHour, 200))); Assert-Equal '1 時間' ([Cwl.TimeSeriesAnalyzer]::IntervalName([Cwl.TimeSeriesAnalyzer]::Suggest([TimeSpan]::TicksPerDay * 7, 200))) }
    It '区間数の上限を超える指定は粗くする' { $s = [Cwl.TimeSeriesAnalyzer]::Create(0, [TimeSpan]::TicksPerDay, [TimeSpan]::TicksPerSecond, 200, 1000, $c); Assert-True $s.Coarsened; Assert-True ($s.Buckets.Count -le 1001) }
    It '最初の区間が 1 秒だけでも、両端を含む実際の区間数を上限以内に収める' {
        $from = Get-Ticks '2026-12-26T01:00:59Z'
        $to = Get-Ticks '2026-12-26T01:10:00Z'
        $s = [Cwl.TimeSeriesAnalyzer]::Create($from, $to, [TimeSpan]::TicksPerMinute, 200, 10, $c)
        Assert-True $s.Coarsened
        Assert-True ($s.Buckets.Count -le 10)
        Assert-True ($s.Buckets[0].Start -le $from -and $s.Buckets[$s.Buckets.Count - 1].End -gt $to)
    }
    It '夏時間の切り替え当日の途中からでも、日単位の区間は現地の午前 0 時で区切る' {
        $ny = New-Object Cwl.DisplayClock (Resolve-CwlTimeZone 'America/New_York')
        foreach ($case in @('2026-03-08', 23), @('2026-11-01', 25)) {
            $t = Get-Ticks "$($case[0])T16:00:00Z"
            $s = [Cwl.TimeSeriesAnalyzer]::Create($t, $t, [TimeSpan]::TicksPerDay, 200, 10000, $ny)
            Assert-Equal "$($case[0]) 00:00" $ny.Format($s.Buckets[0].Start, 'yyyy-MM-dd HH:mm')
            Assert-Equal $case[1] (($s.Buckets[0].End - $s.Buckets[0].Start) / [TimeSpan]::TicksPerHour)
        }
    }
    It '夏時間の切り替えを挟む 15 分以内の時刻は、参照順にかかわらず現地時刻がずれない' {
        $ny = New-Object Cwl.DisplayClock (Resolve-CwlTimeZone 'America/New_York')
        $after = Get-Ticks '2026-11-01T06:01:00Z'
        $before = Get-Ticks '2026-11-01T05:59:30Z'
        Assert-Equal '2026-11-01 01:01:00' $ny.Format($after, 'yyyy-MM-dd HH:mm:ss')
        Assert-Equal '2026-11-01 01:59:30' $ny.Format($before, 'yyyy-MM-dd HH:mm:ss')
        $ny2 = New-Object Cwl.DisplayClock (Resolve-CwlTimeZone 'America/New_York')
        Assert-Equal '2026-11-01 01:59:30' $ny2.Format($before, 'yyyy-MM-dd HH:mm:ss')
        Assert-Equal '2026-11-01 01:01:00' $ny2.Format($after, 'yyyy-MM-dd HH:mm:ss')
        Assert-Equal ([TimeSpan]::FromHours(-5).Ticks) $ny.OffsetAt($after)
        Assert-Equal ([TimeSpan]::FromHours(-4).Ticks) $ny.OffsetAt($before)
    }
    It '夏時間の切り替えをまたいでも区間が重複・逆行しない' {
        $ny = New-Object Cwl.DisplayClock (Resolve-CwlTimeZone 'America/New_York')
        foreach ($d in @('2026-03-07T00:00:00Z', '2026-03-10T00:00:00Z'), @('2026-10-31T00:00:00Z', '2026-11-03T00:00:00Z')) { foreach ($i in [TimeSpan]::TicksPerHour, ([TimeSpan]::TicksPerDay)) { $s = [Cwl.TimeSeriesAnalyzer]::Create((Get-Ticks $d[0]), (Get-Ticks $d[1]), $i, 200, 10000, $ny); for ($k = 1; $k -lt $s.Buckets.Count; $k++) { Assert-Equal $s.Buckets[$k - 1].End $s.Buckets[$k].Start; Assert-True ($s.Buckets[$k].End -gt $s.Buckets[$k].Start) } } }
    }
}
Describe '日付だけの終了指定と日本語の日時' {
    It '和暦・曜日・ドット区切りの終了日は当日の末尾まで含め、時刻を指定した場合は延長しない' {
        $end = (Get-Ticks '2026-12-26T15:00:00Z') - 1
        foreach ($d in '令和8年12月26日', '2026/12/26(土)', '2026.12.26') {
            $s = New-CwlSession (Get-CwlConfig -Override @{ time = @{ end = $d; endInclusive = $false } })
            $f = New-CwlFilterSpec $s
            Assert-Equal $end $f.EndUtc $d
            Assert-True $f.EndInclusive
            Assert-Equal (Get-Ticks '2026-12-25T15:00:00Z') (ConvertTo-CwlTicks "$d 00:00:00" $jst -End)
        }
    }
    It '最大日付も表示タイムゾーンの当日末尾まで含める' {
        Assert-Equal ([DateTime]::MaxValue.Ticks) (ConvertTo-CwlTicks '9999-12-31' $utc -End)
        Assert-Equal ([DateTime]::MaxValue.Ticks - 9 * [TimeSpan]::TicksPerHour) (ConvertTo-CwlTicks '9999-12-31' $jst -End)
    }
    It '日本語の全角数字を読み取り、不正な日は例外を出さず日時不明にする' {
        Assert-Equal '2026-12-26T01:02:03.0000000' (Convert-Time '２０２６年１２月２６日 １時２分３秒').Iso
        Assert-Equal 'Failed' (Convert-Time '２０２６年２月３１日').Kind
    }
}
Describe '全角の時刻指定' {
    It '時差・時刻・年月日を半角と同じ値に変換する' {
        Assert-Equal 330 (Resolve-CwlTimeZone '+０５：３０').BaseUtcOffset.TotalMinutes
        Assert-Equal (ConvertTo-CwlTimeOfDay '01:02:03.123') (ConvertTo-CwlTimeOfDay '０１：０２：０３.１２３')
        Assert-Equal (ConvertTo-CwlTicks '2026-12-26' $jst -End) (ConvertTo-CwlTicks '２０２６１２２６' $jst -End)
    }
}
Complete-Tests
