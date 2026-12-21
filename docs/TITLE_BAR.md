# 🪟 Title bar and WinAPI notes

The title bar is the most operating-system-sensitive part of the component, and
it is isolated in `M_EXCEL_UI_TITLEBAR`. The
[README](../README.md#title-bar-ownership) summarises its contract; this page
explains how the module keeps it.

---

## ❓ Why it is special

Every other managed surface has an object-model property:

```vb
Application.DisplayStatusBar
Application.DisplayScrollBars
Application.DisplayFormulaBar
Window.DisplayHeadings
Window.DisplayWorkbookTabs
Window.DisplayGridlines
```

Excel exposes **no** equivalent for title-bar visibility. The only route from VBA is a `GWL_STYLE` update on a top-level window handle.

---

## 🎯 Which window?

Under the Single Document Interface, each workbook window is its own top-level window with its own frame. `Application.Hwnd` returns whichever of them is **active at the moment it is read** — not a property of the process.

That has a direct consequence for anything that reads now and writes later:

```text
capture with A active   ->  Application.Hwnd = A's frame
activate B
restore                 ->  Application.Hwnd = B's frame   ✗ wrong window
```

Every operation in this module therefore takes an **explicit handle**. The caller decides which frame it means and holds that decision for the whole round trip.

| Entry point | Targets |
|---|---|
| `UI_TryGetTitleBarVisibleForHwnd` | The handle you pass |
| `UI_TrySetTitleBarVisibleForHwndIfNeeded` | The handle you pass |
| `UI_TryGetTitleBarVisible` | The active window *(convenience wrapper)* |
| `UI_TrySetTitleBarVisibleIfNeeded` | The active window *(convenience wrapper)* |
| `UI_TryGetActiveFramePair` | The active Excel `Window` and the handle read from it; used by capture and by both wrappers |
| `UI_TryGetActiveTitleBarHwnd` | Resolves and validates the handle Excel currently reports as active |

The wrappers read the handle from `Application.ActiveWindow.hWnd`. They refuse, writing nothing, when no Excel window is active (`no active Excel Window is available`) or when `Application.Hwnd` names another frame (`the active Excel Window is not the active native frame`). The check narrows an activation race; it cannot close it.

> [!IMPORTANT]
> `UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` use the wrappers and act on the **active** window — a contract this module can actually keep. Snapshot restoration uses the explicit form and targets the **captured** window. See [Snapshot lifecycle and identity](../README.md#snapshot-lifecycle-and-identity).

---

## 🔐 Ownership model

The module claims exactly five style bits and nothing else:

| Constant | Value | Controls |
|---|---|---|
| `WS_CAPTION` | `&HC00000` | Caption bar |
| `WS_SYSMENU` | `&H80000` | System menu |
| `WS_THICKFRAME` | `&H40000` | Sizing frame |
| `WS_MINIMIZEBOX` | `&H20000` | Minimize box |
| `WS_MAXIMIZEBOX` | `&H10000` | Maximize box |

Their union is `TITLEBAR_OWNED_STYLE_MASK = &HCF0000`.

> [!IMPORTANT]
> **Showing merges only the owned bits into the *current* style.** It does not restore a whole historical `GWL_STYLE` value. That distinction matters: restoring a whole captured value would silently overwrite unrelated style changes made later by Excel, another add-in, or your own code.

```text
NewStyle = (CurrentStyle And Not OWNED_MASK) Or (RequestedBits And OWNED_MASK)
```

Bits supplied outside the mask are ignored defensively, so a caller cannot widen this module's ownership.

---

## 🗂️ Per-window frame registry

Frame state is keyed by handle, not held once for the process. Each entry holds:

| Field | Meaning |
|---|---|
| `hWnd` | The window the entry belongs to |
| `OwnedStyleBits` | The baseline a show re-applies |
| `HasBaseline` | Whether a baseline has ever been captured |
| `ComponentHidden` | Whether **this component** is why the frame is hidden |
| `RefreshPending` | Whether a repaint is still owed |
| `LastWrittenBits` | The owned bits this component last wrote to that window |

Alongside each entry the module retains the Excel `Window` that reported the handle when the entry was created: the entry's generation identity.

Operating on one workbook window no longer discards the baseline captured for another. Before the registry grows, every entry that fails the ownership test is reclaimed. That includes every entry whose window has closed, so a long session that opens and closes many windows does not accumulate dead slots. A handle that no open Excel window reports gets no entry, and the operation fails with `unable to allocate title-bar frame state`.

### A handle is not an identity

Windows reissues a window handle once the window holding it has closed, and `IsWindow` answers for whichever window holds it **now**. So liveness cannot separate a reissued handle from the original window, and a handle match on its own is not evidence that an entry describes the window in front of it.

Owned bits alone cannot tell them apart: a window that inherited a closed window's handle can carry the same owned bits. Every entry therefore retains the Excel `Window` that owned its handle. Before any entry is reused, that `Window` must still respond and still report the stored handle. Otherwise the entry is discarded and the window is treated as new ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)).

On top of that, an entry that **claims** the frame — because this component hid it, or still owes it a repaint — must find the bits it last wrote (`LastWrittenBits`) on the live window. When it cannot, it is discarded. That comparison checks consistency; it never proves identity, because equal bits occur on unrelated windows.

> [!NOTE]
> There is no free identity token for a top-level window. `SetProp` would give one, at the cost of writing to a window this module does not own and cannot clean up on destruction. The retained Excel `Window` serves as that token instead: the registry and the snapshot engine both require it to report the stored handle.

### The self-healing baseline

`ComponentHidden` is what keeps the baseline honest.

- **While the component does not own a hidden state**, the live owned bits *are* the truth, so the baseline is re-read on every call. A legitimate frame change made by Excel or another add-in is therefore **adopted**, not reverted on your next show.
- **Once the component has hidden the frame**, the live bits are its own zeros and the stored baseline is the only surviving record of what to restore — so it is deliberately frozen.
- **If the frame changes anyway while the component holds it hidden**, the entry fails its consistency check and is discarded. The baseline is recaptured from the live bits. If those bits carry a complete caption, the next show keeps that frame; if they do not, the show merges in the full owned frame (caption, system menu, sizing frame, minimize and maximize boxes). Either way, it does not restore the frame captured before the hide.

> [!TIP]
> This is the interoperability contract. If another add-in removes the maximize box while your title bar is visible, the component inherits that decision rather than fighting it.

> [!IMPORTANT]
> If you hide a frame, something else changes it, and you then show, only your own change is undone, as far as the caption allows. I treat a contradicted claim as unproved rather than guess which component's change should win: re-applying a baseline the live window no longer matches is the worse failure.

---

## 🔁 Operation sequence

1. Reject a handle that no longer passes `IsWindow`
2. Resolve the open Excel `Window` that reports this handle. Reuse the registry entry only if its retained `Window` still reports the handle and any claim still holds; otherwise discard it and create a new entry
3. Read the live `GWL_STYLE`
4. **Settle any outstanding frame refresh** (see below)
5. Refresh the baseline if the component does not own a hidden state
6. **Hide** — supply zero owned bits · **Show** — supply the stored baseline if it carries the complete `WS_CAPTION` mask, otherwise the full owned frame
7. Short-circuit if no owned bit would change *and* nothing is owed
8. Write the merged style
9. Refresh the non-client frame with `SWP_FRAMECHANGED`
10. **For a show, including a short-circuited one:** read the style back and report success only when the complete `WS_CAPTION` mask is set

### Why step 4 comes before step 7

`SetWindowLong` can succeed while `SetWindowPos` fails. The style is then already correct, so a naive next call would short-circuit at step 7 and **report success over a frame Windows never re-measured**.

The outstanding repaint is recorded against that window as `RefreshPending` and retried *before* the no-op test. Ordering is the entire fix — settling the debt afterwards would be useless.

> [!NOTE]
> Rollback was considered and rejected. A rollback write that itself fails leaves the window in a third state no contract describes, and it discards a change the caller explicitly asked for.

---

## 🆘 Recovery fallback

The captured baseline lives in module memory. The window style does not — it belongs to the running Excel process and survives a VBA project reset. A show issued after a project reset while the frame was already hidden would capture an all-zero baseline, merge it, find nothing to change, and report success — leaving the title bar hidden with no way back through the public API.

`WS_CAPTION` is the composite `WS_BORDER | WS_DLGFRAME`. A style with only one of the two has a border or a dialog frame but no caption bar, so a frame reads as visible only when both are set ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).

> [!NOTE]
> A show uses the stored baseline only when one was captured and it carries the complete mask. Every other baseline falls back to the **full owned frame**, merged into the current style so that every unrelated bit is kept: none captured, all zero, non-zero without a caption, or only `WS_BORDER` or only `WS_DLGFRAME`. Every show then reads the style back, and reports `False` with a `TitleBar` diagnostic if the complete mask is missing.

That makes `UI_ShowExcelUI` an honest recovery path: it either brings the caption back or says that it did not.

---

## 🖥️ Platform

Windows only. Three declaration paths through conditional compilation:

| Host | APIs |
|---|---|
| VBA7 + Win64 | `GetWindowLongPtr` / `SetWindowLongPtr` |
| VBA7 + Win32 | `GetWindowLong` / `SetWindowLong`, `LongPtr` handles |
| Pre-VBA7 | `GetWindowLong` / `SetWindowLong`, `Long` handles |

`IsWindow` is declared on all three paths and used to probe handle liveness before any write.

> [!IMPORTANT]
> I support and certify VBA7 on 64-bit Office only. The VBA7 32-bit and pre-VBA7 declarations are kept and checked statically for compile integrity, but they are not runtime-certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)).

---

## ⚠️ Why best effort matters here

Behaviour can vary with Excel version, window state, Windows desktop composition, other loaded add-ins, and the timing of non-client repaint.

**When validating:**

- test in both restored and maximized states;
- run `Test_EXCEL_UI_RunTitleBarOnly`, then `Test_EXCEL_UI_RunTitleBarSdiIdentity` with two workbooks open;
- observe visible behaviour through the demo;
- treat small visual differences as environment-specific until proven otherwise.

**Do not assume** the title bar behaves like Status Bar, Scroll Bars or Gridlines. Those are pure object-model surfaces; this is not.

---

## 🧰 Regression seams

Eight `Public` members of this module exist for same-project regression access, kept out of the cross-project namespace by `Option Private Module`. Production code must never call them.

| Seam | Exists because |
|---|---|
| `UI_InternalMergeTitleBarStyleBits` | The merge policy can be validated as arithmetic, with no host involved |
| `UI_InternalInjectFramePairFault` | An activation race that makes the active pair disagree cannot be produced on demand |
| `UI_InternalInjectWindowStyleFault` | There is no supported way to make a `GWL_STYLE` read or write return zero, with a chosen error or none, on demand |
| `UI_InternalSimulateFrameGenerationReuse` | A recycled handle cannot be produced on demand, so this keeps the stored hWnd and attributes the entry to another window generation |
| `UI_InternalTryReadFrameState` | Certification cleanup needs a read-only view of an entry that neither proves, discards nor creates it |
| `UI_InternalResetTitleBarBaseline` | VBA offers no supported way to clear another module's private state, so the cold-start precondition cannot otherwise be reached |
| `UI_InternalInjectFrameRefreshFailure` | There is no supported way to make Windows fail `SetWindowPos` on demand |
| `UI_InternalIsFrameRefreshPending` | The refresh debt is invisible from outside; without this a test could only assert the second call succeeded, which it would also do if the debt had been forgotten |

> [!NOTE]
> A recovery path that can be reasoned about but never executed is indistinguishable from one that was never written. That is why these exist — and why each has a caller.

`UI_InternalIsTitleBarFrameAlive` is also `Public`, but it is a production liveness probe that the snapshot engine uses, not a test seam.
