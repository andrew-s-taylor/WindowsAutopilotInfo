# QR code output (`-QRCode`)

`get-windowsautopilotinfocommunity.ps1 -QRCode` shows the hardware hash of the device and everything you planned for it as
QR codes. A phone or tablet running the **Autopilot Companion App** scans them and registers the device in Windows
Autopilot (Intune), sets the group tag, assigns the primary user and adds the device to groups. Nothing has to be signed in
on the device that is being enrolled, which is handy during OOBE (Shift+F10, then `powershell`).

```powershell
Install-Script -Name get-windowsautopilotinfocommunity -Force
get-windowsautopilotinfocommunity -QRCode -GroupTag Kiosk -AssignedUser JohnDoe@contoso.com -AssignedComputerName KIOSK-001 -AddToGroup "Autopilot - Kiosk"
```

A window shows the QR codes one after the other in a loop. Scan every code with the app; the order does not matter and
repeated codes are ignored. Close the window when the app says that the data is complete.

| Parameter | Meaning |
|---|---|
| `-QRCode` | Show the QR codes. Cannot be combined with `-Online`, `-Partner` or `-identifier`. Works offline. |
| `-GroupTag`, `-AssignedUser` | Group tag and UPN of the primary user, as for the CSV output. |
| `-AssignedComputerName` | Planned device name. |
| `-AddToGroup` | One or more Entra security groups the device is added to. |
| `-QRCodePath <folder>` | Save the QR codes as PNG files in this folder instead of showing a window. |
| `-QRPartSize <n>` | Characters of data per QR code (100-1000, default 400). Smaller values give simpler codes that are easier to scan, but more of them. |
| `-QRDelay <seconds>` | Seconds each code is shown (1-30, default 3). |

The script uses the `QRCodeGenerator` module of the PowerShell Gallery (installed for the current user when missing).

## Format

A hardware hash is several kilobytes long and does not fit into one QR code. The data is therefore cut into parts, and every
part is one QR code with the text

```
AHH1|<set>|<index>/<total>|<data>
```

| Field | Meaning |
|---|---|
| `AHH1` | Format identifier and version. |
| `<set>` | The first 8 hex digits (lower case) of the SHA-256 of the whole payload (UTF-8). All parts of one series have the same set; a reader uses it to verify the reassembled payload. |
| `<index>/<total>` | Position of the part, starting at 1, and number of parts. |
| `<data>` | A slice of the payload. The slices, joined in the order of the index, give the payload. The data may contain the `\|` character. |

The payload is a compact JSON object. Only `serialNumber` and `hardwareHash` are required:

```json
{"serialNumber":"PF4X81","productKey":"","groupTag":"Kiosk","assignedUser":"john@contoso.com","computerName":"KIOSK-001","addToGroup":["Autopilot - Kiosk"],"hardwareHash":"T0EAAAAB..."}
```

| Property | Source |
|---|---|
| `serialNumber` | BIOS serial number (`Device Serial Number` column of the CSV). |
| `productKey` | `Windows Product ID` column (usually empty, omitted when empty). |
| `groupTag` | `-GroupTag` |
| `assignedUser` | `-AssignedUser` |
| `computerName` | `-AssignedComputerName` |
| `addToGroup` | `-AddToGroup` (array of group display names) |
| `hardwareHash` | `Hardware Hash` column (Base64). |

The QR codes contain the hardware hash. Show them only to the person who enrolls the device.
