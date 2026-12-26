# Printing

Printing from .NET to Windows queues, CUPS queues and IPP network printers. The [printing guide](../officeimo.printing-guide.md) describes current behavior.

## Printers and platforms

- **CUPS on Linux**: Run the CUPS test that prints through a real local queue (`OFFICEIMO_RUN_CUPS_QUALIFICATION=1`) on Linux and fix what it finds. It has passed on macOS only.
- **Physical printers**: Check delivery on physical printers from macOS, Windows and other CUPS hosts, covering duplex, trays, margins, finishings and driver failures. Keep a job accepted by the queue distinct from pages confirmed as printed.
