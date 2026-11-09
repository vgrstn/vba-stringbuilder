# vba-stringbuilder
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
![Platform](https://img.shields.io/badge/Platform-VBA%20(Excel%2C%20Access%2C%20Word%2C%20Outlook%2C%20PowerPoint)-blue)
![Rubberduck](https://img.shields.io/badge/Rubberduck-Ready-orange)

StringBuilder Class for efficient string building — appends into a pre-allocated buffer via the `Mid$` statement rather than the `&` operator, avoiding the O(n²) cost of repeated string concatenation.

> [!IMPORTANT]
> **Interface change (2026-11-09):** `Append` now takes **one** value (`ByRef value As Variant`, about twice as fast). The former `Append` with any number of arguments is now **`AppendAll`**. Code that calls `.Append a, b, c` has to become `.AppendAll a, b, c`.

---

## 📦 Features

- **Constant time per append** — writes directly into the buffer with `Mid$`; no allocation per call as long as the buffer is large enough
- **Exponential buffer growth** — doubles from 1024 characters up to 2^30; total reallocations for n characters: O(log n)
- **Fast single `Append`** — one value as a `Variant` by reference, so a `String` variable is passed without a copy
- **Multi-argument `AppendAll`** — `ParamArray` accepts any number of arguments in one call
- **Automatic conversion** — numbers, dates and Booleans are converted to strings as VBA does
- **Non-destructive peek** — `Peek` returns the current content without clearing the count
- **Destructive flush** — `Flush` returns the content and resets the count to zero without shrinking the buffer
- **`Mid` like VBA** — the `Mid` property Get and Let behave exactly like the `VBA.Mid$` function and the `Mid$` statement
- **Trim tail** — `Shorten` reduces the logical length by a number of characters without touching the buffer
- Pure VBA, zero dependencies, Rubberduck-friendly annotations

---

## 📁 Files

| File | Type | Description |
|---|---|---|
| `StringBuilder.cls` | Class | StringBuilder class with [Rubberduck](https://rubberduckvba.com/) annotations |
| `StringBuilder_WithAttributes.cls` | Class | Ready-to-import version with VB attributes baked in — no Rubberduck required |

Import `StringBuilder_WithAttributes.cls` if you are not using Rubberduck.

---

## 🚀 Quick Start

```vb
' Typical pattern — With New avoids declaring a named variable
With New StringBuilder
    .AppendAll "Hello", ", ", "world"   ' several values in one call
    .Append "!"                         ' one value: the fastest call
    Debug.Print .Count                  ' -> 13
    Debug.Print .Peek                   ' -> Hello, world!  (non-destructive)
    Dim s As String
    s = .Flush                          ' -> Hello, world!  (resets count, keeps buffer)
    Debug.Print .Count                  ' -> 0
End With

' Building a CSV row
Dim sb As New StringBuilder
Dim v As Variant
For Each v In Array("alpha", "beta", "gamma")
    If sb.Count > 0 Then sb.Append ","
    sb.Append v
Next
Debug.Print sb.Flush    ' -> alpha,beta,gamma

' In-place overwrite via Mid property
sb.Append "Hello world"
sb.Mid(7) = "VBA  "    ' overwrite 5 chars starting at position 7
Debug.Print sb.Flush    ' -> Hello VBA

' Trim trailing separator
sb.Append "one|two|three|"
sb.Shorten              ' remove last character (default cut = 1)
Debug.Print sb.Flush    ' -> one|two|three
```

---

## ⚙️ Public Interface

| Member | Description |
|---|---|
| `Append(value)` | Appends one value, converted to a string. `value` is a `Variant` passed by reference, so a `String` variable is not copied. |
| `AppendAll(values...)` | Appends any number of values, converted to strings (`ParamArray`). |
| `Count As Long` | Returns the number of characters currently in the buffer (the logical length, not the allocated capacity). |
| `Flush() As String` | Returns `Left$(Container, Count)` and resets `Count` to zero. The buffer capacity is retained. |
| `Peek() As String` | Returns `Left$(Container, Count)` without changing `Count`. Non-destructive. |
| `Clear()` | Reinitialises the object: resets `Count` to zero and shrinks the buffer back to 1 024 characters. |
| `Shorten([cut = 1])` | Decreases `Count` by `cut`. If `cut ≥ Count`, `Count` is set to zero. A negative `cut` raises error 5. |
| `Mid(Start [, Length]) As String` | Returns a part of the string, exactly like `VBA.Mid$`. |
| `Mid(Start [, Length]) = RHS` | Overwrites characters without changing the length of the string, exactly like the `Mid$` statement. |

Both `Append` and `AppendAll` convert values as VBA does: a number or date by the regional settings; `Null` raises error 94, an object without a default member that returns a value error 450, and an array error 13. Empty strings are skipped. Above 2^30 characters the buffer can't double any more (a `Long` can't hold 2^31) and Append raises error 6.

---

## ⏱️ Performance

Building one string from n pieces of 10 characters, µs per piece:

| Method | n = 100 | 1,000 | 10,000 | 100,000 |
|---|---|---|---|---|
| `Append` | 0.14 | 0.15 | 0.15 | 0.15 |
| `AppendAll`, one piece per call | 0.30 | 0.32 | 0.33 | 0.32 |
| `AppendAll`, five pieces per call | 0.15 | 0.16 | 0.15 | 0.16 |
| `s = s & piece` | 0.05 | 0.14 | 1.85 | minutes |
| `VBA.Join` of a new String array | 0.07 | 0.07 | 0.07 | 0.09 |
| `VBA.Join`, array grows by doubling | 0.09 | 0.08 | 0.08 | 0.11 |

- **StringBuilder takes the same time per piece at any length.** `&` copies the whole string for every piece; from about 1,000 pieces of 10 characters StringBuilder is faster, and with 100,000 pieces `&` would take minutes.
- **Most of the time is the call itself:** `Append` is about twice as fast as `AppendAll` with one piece, and `AppendAll` with five pieces per call is as fast as `Append` per piece.
- **`VBA.Join` over a String array is about twice as fast for short pieces**, when the pieces can be collected first. Most of its time is assigning the pieces to the array, not the `Join`. For pieces of 1,000 characters `Append` is faster (1.38 against 1.92 µs).

### Why `ByRef value As Variant`

Measured per call with a piece of 10 characters:

| Parameter of `Append` | µs |
|---|---|
| `ByRef value As String` | 0.10 — but a variable of another type gives the compile error "ByRef argument type mismatch" |
| **`ByRef value As Variant`** | **0.14** — a `String` variable is passed by reference without a copy; any type works |
| `ByVal value As Variant` | 0.21 |
| `ByVal value As String` | 8.0 — the copy of the string on the way in is slow |
| `ParamArray` (`AppendAll`) | 0.31 |

The `ByRef` is deliberate (`'@Ignore ParameterCanBeByVal`); `Append` never changes the caller's variable.

---

## 🧠 How it works

Every `s = s & t` in VBA allocates a new BSTR of length `Len(s) + Len(t)`, copies both halves into it, and frees the old one. Over n appends of length 1 this copies 1 + 2 + 3 + … + n = O(n²) characters total.

`StringBuilder` pre-allocates a `Container As String` buffer and writes new content into it with the `Mid$` statement:

```vb
Mid$(this.Container, this.Count + 1) = value
this.Count = this.Count + ValueLength
```

`Mid$` used as a **statement** writes directly into the BSTR's character data without changing the string's length header or triggering a reallocation. `this.Count` is the logical length — the number of characters actually written — while `Len(this.Container)` is the allocated capacity, which grows separately and is always ≥ `this.Count`.

---

## 🧠 Implementation notes

### `Mid$` statement — in-place write

VBA exposes `Mid$` in two distinct roles:

- **Function** — `Mid$(str, start, length)` returns a substring; allocates a new string.
- **Statement** — `Mid$(str, start[, length]) = value` writes into `str`'s existing BSTR buffer without changing `Len(str)` or reallocating.

`StringBuilder` uses only the statement form when appending. VBA copies `Min(Len(value), Len(this.Container) - this.Count)` characters, so `ExtendContainer` is called before every write that would overflow. An empty value is skipped: `Mid$` can't start beyond a full container (error 5).

### `Append` and `AppendAll` — conversion without a copy

```vb
Public Sub Append(ByRef value As Variant)
    Dim ValueLength As Long: ValueLength = Len(value)
    If ValueLength > 0 Then
        If Len(this.Container) < (this.Count + ValueLength) Then
            ExtendContainer this.Count + ValueLength
        End If
        Mid$(this.Container, this.Count + 1) = value
        this.Count = this.Count + ValueLength
    End If
End Sub
```

`Len` and the `Mid$` statement convert the value to a string themselves. `AppendAll` does the same for every element of its `ParamArray`. An earlier version first copied every argument to a `String` variable (`Dim Arg As String: Arg = args(i)`); that copy took two thirds of the time.

### Buffer growth — exponential doubling

```vb
Private Sub ExtendContainer(ByVal TargetLength As Long)
    Const GrowthFactor As Double = 2
    Dim Length As Long: Length = Len(this.Container)
    Do
        Length = GrowthFactor * Length
    Loop Until Length >= TargetLength
    this.Container = this.Container & VBA.Space$(Length - Len(this.Container))
End Sub
```

The loop doubles `Length` until it covers `TargetLength`; one very large append can jump several doublings at once. Growth sequence starting from 1 024: 1 024 → 2 048 → 4 096 → … → 1 073 741 824 (2^30). Total characters copied across all extensions: 1 024 + 2 048 + … + n/2 < 2n — so growing the buffer costs O(1) amortised per append.

### `Flush` vs `Peek` vs `Clear`

`Flush` and `Peek` both return a copy via `Left$` — one allocation of `Count` characters; `Flush` then resets `Count`. `Flush` keeps the buffer at its grown size, so the next string reuses it. `Clear` calls `Class_Initialize`, which allocates a fresh 1 024-character buffer and releases the larger one.

### `Shorten` — trim without touching the buffer

`Shorten` decreases `this.Count` (default: 1); the buffer bytes are untouched and are overwritten by the next `Append`. A negative number raises error 5 — it would otherwise lengthen the string with characters of the buffer that are not part of it.

```vb
For Each item In collection
    sb.AppendAll item, separator
Next
sb.Shorten Len(separator)   ' remove the final separator
```

### `Mid` property — exactly like `Mid$`

The Get accessor returns `""` when `Start` is past the end, clamps `Length` to the content, and raises error 5 for a `Start` below 1 or a negative `Length` — also beyond the end, as `VBA.Mid$` does. The Let accessor raises error 5 when `Start` is past the end, as the `Mid$` statement does, and never changes the length of the string. `Length` is `Optional ByVal Variant` so that `IsMissing` can detect its absence; in the Let accessor the extra parameters come before `RHS`: `sb.Mid(7, 3) = "abc"`.

---

## 📝 Changes

**2026-11-09**
- **Interface:** `Append` takes one value (`ByRef value As Variant`); the multi-argument version is now `AppendAll`.
- Fixed: `Append ""` raised error 5 when the string exactly filled the buffer (1 024, 2 048, …).
- Fixed: `Shorten` with a negative number lengthened the string with characters of the buffer; it now raises error 5.
- Fixed: `Mid` with a negative length returned `""` beyond the end instead of raising error 5 like `VBA.Mid$`.
- Faster: no copy of every argument to a `String` variable; `Append` is 7 times faster than the former `Append` (0.15 against 1.0 µs per call), and the long warm-up in a freshly opened Office application is gone.

---

## 📄 License

MIT © 2025 Vincent van Geerestein
