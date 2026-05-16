# vba-stringbuilder
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
![Platform](https://img.shields.io/badge/Platform-VBA%20(Excel%2C%20Access%2C%20Word%2C%20Outlook%2C%20PowerPoint)-blue)
![Rubberduck](https://img.shields.io/badge/Rubberduck-Ready-orange)

StringBuilder Calass for efficient string building — appends into a pre-allocated buffer via the `Mid$` statement rather than the `&` operator, avoiding the O(n²) cost of repeated string concatenation.

---

## 📦 Features

- **O(1) amortised append** — writes directly into the buffer with `Mid$`; no allocation per call as long as the buffer is large enough
- **Exponential buffer growth** — doubles from 1 024 characters up to 2^30; total reallocations for n characters: O(log n)
- **Multi-argument `Append`** — `ParamArray` accepts any number of arguments in one call; non-string values are coerced automatically
- **Non-destructive peek** — `Peek` returns the current content without clearing the count
- **Destructive flush** — `Flush` returns the content and resets the count to zero without shrinking the buffer
- **In-place substring write** — `Mid` property Let mirrors the `Mid$` statement for targeted overwrites inside the built string
- **Substring read** — `Mid` property Get mirrors `VBA.Mid$` with automatic length clamping
- **Trim tail** — `Shorten` reduces the logical length by any number of characters without touching the buffer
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
    .Append "Hello", ", ", "world"   ' multiple args in one call
    .Append "!"
    Debug.Print .Count               ' -> 13
    Debug.Print .Peek                ' -> Hello, world!  (non-destructive)
    Dim s As String
    s = .Flush                       ' -> Hello, world!  (resets count, keeps buffer)
    Debug.Print .Count               ' -> 0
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
| `Append(args...)` | Appends zero or more arguments to the buffer. Accepts any number of values via `ParamArray`; non-string values are coerced with `CStr`. Extends the buffer if needed. |
| `Count As Long` | Returns the number of characters currently in the buffer (the logical length, not the allocated capacity). |
| `Flush() As String` | Returns `Left$(Container, Count)` and resets `Count` to zero. The buffer capacity is retained. |
| `Peek() As String` | Returns `Left$(Container, Count)` without changing `Count`. Non-destructive. |
| `Clear()` | Reinitialises the object: resets `Count` to zero and shrinks the buffer back to 1 024 characters. |
| `Shorten([cut = 1])` | Decreases `Count` by `cut`. If `cut ≥ Count`, `Count` is set to zero. Does not modify the buffer. |
| `Mid(Start [, Length]) As String` | Returns the substring at `Start` of up to `Length` characters, clamped to the live content. Mirrors `VBA.Mid$`. |
| `Mid(Start [, Length]) = RHS` | Overwrites characters in the buffer starting at `Start`. Mirrors the `Mid$` statement. |

---

## 🧠 How it works

Every `s = s & t` in VBA allocates a new BSTR of length `Len(s) + Len(t)`, copies both halves into it, and frees the old one. Over n appends of length 1 this copies 1 + 2 + 3 + … + n = O(n²) characters total.

`StringBuilder` pre-allocates a `Container As String` buffer and writes new content into it with the `Mid$` statement:

```vb
Mid$(this.Container, this.Count + 1) = Arg
this.Count = this.Count + Len(Arg)
```

`Mid$` used as a **statement** writes directly into the BSTR's character data without changing the string's length header or triggering a reallocation. The buffer identity is stable across all appends that fit within its current capacity. `this.Count` is the logical length — the number of characters actually written — while `Len(this.Container)` is the allocated capacity, which grows separately and is always ≥ `this.Count`.

---

## 🧠 Implementation notes

### `Mid$` statement — in-place write

VBA exposes `Mid$` in two distinct roles:

- **Function** — `Mid$(str, start, length)` returns a substring; allocates a new string.
- **Statement** — `Mid$(str, start[, length]) = value` writes into `str`'s existing BSTR buffer without changing `Len(str)` or reallocating.

`StringBuilder` uses only the statement form on the hot path:

```vb
Mid$(this.Container, this.Count + 1) = Arg
```

VBA copies `Min(Len(Arg), Len(this.Container) - this.Count)` characters from `Arg` into `this.Container` starting at byte offset `2 * this.Count` (Unicode — 2 bytes per character). Characters beyond the container's capacity are silently dropped. `ExtendContainer` is therefore called before every write that would overflow.

The `Mid` property Get uses the **function** form `VBA.Mid$(this.Container, Start, Length)`, which allocates and returns a new string. The `Mid` property Let uses the **statement** form — an in-place write at an arbitrary position within the live content.

### `Append` — ParamArray with implicit coercion

```vb
Public Sub Append(ParamArray args() As Variant)
    Dim i As Long
    For i = 0 To UBound(args)
        Dim Arg As String: Arg = args(i)   ' implicit CStr
        If Len(this.Container) < (this.Count + Len(Arg)) Then
            ExtendContainer this.Count + Len(Arg)
        End If
        Mid$(this.Container, this.Count + 1) = Arg
        this.Count = this.Count + Len(Arg)
    Next
End Sub
```

`Arg = args(i)` implicitly calls `CStr` on each element, converting numbers, dates, and booleans to their string representations. The capacity check and any extension happen per argument rather than once upfront for the whole `ParamArray`. For the common case of one or two string arguments the overhead is negligible. Calling `Append` with no arguments is a no-op (`UBound` of an empty `ParamArray` is −1).

`Dim Arg As String` inside the loop is legal because VBA hoists all `Dim` declarations to procedure scope; the re-declaration on each iteration has no effect.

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

The loop doubles `Length` until it covers `TargetLength`. One very large append can jump multiple doublings at once — the loop exits as soon as the target is met, regardless of how many times it doubled. The extension is then performed by a single `& Space$(delta)` operation: one new string allocation of the full target size, with the existing content copied as part of the concatenation. No intermediate buffers are created.

Growth sequence starting from 1 024: 1 024 → 2 048 → 4 096 → 8 192 → … → 1 073 741 824 (2^30). For a final string of length n, the total number of `ExtendContainer` calls is at most ⌈log₂(n / 1024)⌉, each copying the current content once. Total bytes copied across all extensions: 1 024 + 2 048 + … + n/2 < 2n — so the amortised cost of growing the buffer is O(n) characters copied total, or O(1) amortised per append.

### `Flush` vs `Peek` vs `Clear`

```vb
Public Function Flush() As String
    Flush = Left$(this.Container, this.Count)   ' allocates result string
    this.Count = 0                              ' resets logical length
End Function                                    ' buffer capacity unchanged

Public Function Peek() As String
    Peek = Left$(this.Container, this.Count)    ' allocates result string
End Function                                    ' count and buffer unchanged

Public Sub Clear()
    Class_Initialize                            ' resets count AND shrinks buffer to 1 024
End Sub
```

`Flush` and `Peek` both return a copy via `Left$` — one allocation of `Count` characters. The difference is whether `Count` is reset afterward.

`Flush` resets `Count` but retains the buffer at its grown size. The next append sequence starts writing at position 1 of the same buffer, so any capacity already allocated is immediately reused. This is the preferred way to "take the string and continue building" — no wasted allocation.

`Clear` calls `Class_Initialize`, which reassigns `Container = Space$(1024)`. This discards the existing BSTR and allocates a fresh 1 024-character one, releasing any capacity above 1 024 back to the heap. Use `Clear` when you are done with this build cycle and will not build another large string immediately; use `Flush` when you want to start the next string with the buffer already warmed up.

### `Shorten` — trim without touching the buffer

```vb
Public Sub Shorten(Optional ByVal cut As Long = 1)
    If cut < this.Count Then
        this.Count = this.Count - cut
    Else
        this.Count = 0
    End If
End Sub
```

Decrements `this.Count` by `cut` (default: 1). Only `Count` changes — the buffer bytes are untouched. The trimmed characters remain in the buffer and will be overwritten on the next `Append`. Useful for removing a trailing delimiter after a loop:

```vb
For Each item In collection
    sb.Append item, separator
Next
sb.Shorten Len(separator)   ' remove the final separator
```

### `Mid` property — parameterised Get/Let with clamping

Both accessors share the same length-clamping logic:

**Get** — mirrors `VBA.Mid$`:
```vb
If Start > this.Count Then Exit Property       ' -> ""
ElseIf VBA.IsMissing(Length) Then
    Length = this.Count - Start + 1            ' to end of content
ElseIf Length > this.Count - Start + 1 Then
    Length = this.Count - Start + 1            ' clamp to available
End If
Mid = VBA.Mid$(this.Container, Start, Length)
```

Returns `""` silently when `Start` is past the end of the content. Length is clamped rather than raising an error — same behaviour as `VBA.Mid$` itself.

**Let** — mirrors the `Mid$` statement:
```vb
If Start > this.Count Then Err.Raise vbErrorInvalidProcedureCall
ElseIf VBA.IsMissing(Length) Then
    Length = Len(RHS)                          ' write as many as RHS provides
ElseIf Length > this.Count - Start + 1 Then
    Length = this.Count - Start + 1            ' clamp to region boundary
End If
Mid$(this.Container, Start, Length) = RHS
```

Let raises an error when `Start` is out of range (unlike Get, which silently returns `""`) — writing to an invalid position is a programming error. When `Length` is omitted, the write region is `Len(RHS)` characters; VBA's `Mid$` statement then copies `Min(Len(RHS), Length)` characters, so if `RHS` is shorter than `Length` only the characters in `RHS` are overwritten, leaving the rest of the region intact.

`Length` is `Optional ByVal Variant` in both accessors so that `IsMissing` can detect its absence. In the Let accessor, extra parameters before `RHS` appear in the assignment's argument list: `sb.Mid(7, 3) = "abc"`.

### Performance: `&` operator vs `StringBuilder`

| Approach | Per-append cost | Total for n appends of length 1 |
|---|---|---|
| `s = s & t` | O(current length) — full copy | O(n²) |
| `StringBuilder.Append` | O(1) amortised — `Mid$` in-place | O(n) |

For small n (a handful of concatenations) the difference is immeasurable. For n in the thousands or a final string in the megabyte range, the difference is dramatic. The crossover point in VBA is typically around a few hundred appends of non-trivial strings.

`Flush` and `Peek` each pay O(n) for `Left$` to extract the result — unavoidable, since the caller needs a proper VBA `String` value. The buffer itself is never exposed directly.

---

## 📄 License

MIT © 2025 Vincent van Geerestein
