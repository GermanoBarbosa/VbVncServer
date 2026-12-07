## VB VNC Server

Simple VNC Server in VB6 using DXGI Desktop Duplication

### Description

 - [ ] Supports password based authentication 
     - Plain, VNC and Tight security types (DES in ECB mode)
     - UltraVNC and UltraVNC_MsLogonIIAuth (Diffie-Hellman KX for the shared key and DES in CBC mode)
 - [ ] Supports Raw, CopyRect, Zlib and Tight encodings
     - Windows Imaging Component (WIC) for fast JPEG compression in Tight encoding
 - [ ] Uses Desktop Duplication from DirectX 11 for incremental screen updates
     - Chunks output in 256x256 tiles
     - Multiple clients per desktop duplication source
 - [ ] Supports cursor pseudo-encodings
     - Including cursor with alpha
 - [ ] Supports file transfer protocol extensions
     - UltraVNC (including ZIP compression on folder downloads)
     - TightVNC (latest version of protocol extension only)
 - [ ] Provides an out-of-band administrative console for support staff to run maintenance commands
     - Spawns an off-screen command prompt on a dedicated virtual monitor
 - [ ] Single-thread asynchronous implementation
 - [ ] Conditional compilation to reduce footprint on final executable
     - Optional ZLib support
     - Optional administrative console support
     - Optional histograms for JPEG quality estimation

### How to use

Copy `VBD3D11.tlb` type library from `lib\VBD3D11\typelib` to your local disk and register it before adding a project reference to this newly registered "DirectX 11 for VB6 1.0" from Project->References menu in VB IDE.

Add `cVncServer.cls`, `cAsyncSocket.cls` (from `lib\VbAsyncSocket\src`) and `cZipArchive.cls` (from `lib\ZipArchive\src`) to your project and use `cVncServer.Init` method to start a new VNC server like this:

```
Option Explicit

Private m_oServer As cVncServer

Private Sub Form_Load()
    Dim lPort           As Long
    
    lPort = Val(Environ$("MYLOBAPP_VNC_PORT"))
    If lPort <> 0 Then
        Set m_oServer = New cVncServer
        m_oServer.Init "0.0.0.0", lPort, Environ$("MYLOBAPP_VNC_PASSWORD")
    End If
End Sub
```

The snippet above allows optionally starting the built-in in your LOB application VNC server by configuring a listening port through the `MYLOBAPP_VNC_PORT` environment variable and optionally securing it with a password through the `MYLOBAPP_VNC_PASSWORD` environment variable.

Please when copy/pasting the sample code  use common sense and change the prefix of these environment variables to include your LOB application name.

To reduce footprint on final executable you can optionally exclude `cZipArchive.cls` from your project by using `VNC_NO_ZLIB = 1` in conditional compilation settings which will remove (or reduce) some of the server functionalities. Similarly, the administrative console can be excluded with `VNC_NO_CONSOLE = 1` and the clipboard forwarding with `VNC_NO_CLIPBOARD = 1`.

### Clipboard

While at least one client is connected, `TimerProc` polls
`GetClipboardSequenceNumber()` (cheap) and, when the target's clipboard changes,
reads the text (`vbCFUnicodeText`, falling back to `vbCFText`) and broadcasts a
standard `ServerCutText` (type 3) in ISO-8859-1 to every authenticated
connection. The message is queued on the chat channel so it never competes with
the framebuffer or trips the frame-stall watchdog; text above 256 KB is
truncated. `ClientCutText` received from viewers is still applied to the Windows
clipboard and the resulting sequence number is recorded so the poll does not
echo the same text back. Plain RFB only carries ISO-8859-1, so characters
outside that range (emoji, other scripts) arrive as `?`. Clients that do not
want clipboard sync simply ignore the message (the web viewer only applies it
while its clipboard button is on).

### Frame pacing

Viewers that advertise `Fence`/`ContinuousUpdates` (noVNC, TigerVNC) are
**request-driven**: the server only captures and encodes a frame when the client
has an outstanding `FramebufferUpdateRequest`. Other viewers (UltraVNC) use
**push** mode, sending changes as they happen. In both modes a frame that has
not drained is dropped instead of being queued. Because a request-driven viewer
only asks for the next frame after receiving the current one, a queued frame
whose tail stops draining (dead relay/NAT/Cloudflare) would freeze the session
forever: a watchdog drops the connection when the send buffer makes no progress
for 10s so the viewer reconnects. The `MaxFPS` property caps the
capture loop (default **30** FPS; `0` restores the legacy uncapped behaviour):

```vb
    m_oServer.MaxFPS = 25
    m_oServer.Init "0.0.0.0", 35901, "senha"
```

On machines without DXGI (Windows 7, some VMs), capture falls back to GDI; in
that mode the whole screen is only re-sent when its pixels actually change.

### Monitor selection

`InitControl` opens a **loopback** control channel to pick which monitor is captured (one at a time). Line protocol (ASCII, `\n`-terminated):

- `LIST` → `OK <count> <active> <i>:<name>:<W>x<H>:<x>,<y> ...`
- `SET <index>` → `OK <index> <W>x<H>` or `ERRO <reason>`
- `STATUS` → `OK <active> <W>x<H>`

```
Private Sub Form_Load()
    Set m_oServer = New cVncServer
    If m_oServer.Init("0.0.0.0", 35901, "senha") Then
        m_oServer.InitControl 35904, "127.0.0.1"
    End If
End Sub
```

The framebuffer becomes the physical resolution of the selected output and connected clients are notified through the `DesktopSize` pseudo-encoding (the viewer resizes itself). Pointer events are normalized to the virtual desktop (`MOUSEEVENTF_VIRTUALDESK`), so clicks work on secondary monitors; with mixed DPI the origin/size are converted to physical pixels (`DESKTOPHORZRES`/`DESKTOPVERTRES`). The GDI fallback (Windows 7 / secure desktop) captures the selected output's device DC when available, falling back to the primary screen.
