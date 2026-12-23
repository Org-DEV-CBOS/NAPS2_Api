# About this fork, NAPS2_Api
We wanted to reuse the GUI and scanning capabilities of the original NAPS2 Application, Added to it the abililty to integrate with another system through an Api. hence the need for this fork.

## Apis added:
 - /scan?newProfile=false
     Scans using the selected profile or opens the dialog to create a new profile then uses it to scan.
 - /batch-scan
     Opens up the batch diloag and scans according to the batch configuration.
both return one or multiple pdf files/blobs

Scanned PDFs are compressed as far as possible before they are returned. A window in the app then shows the original
and the compressed file side by side, with the space saved. If a file can't be made smaller, the original is returned.

## Deployment
See [PUBLISHING.md](PUBLISHING.md) for how to build the portable folder we hand to client machines.

# NAPS2 - Not Another PDF Scanner

<p align="center">
<img src="https://www.naps2.com/images/naps2-desktop-win.png?1" width="400" alt="NAPS2 on Windows" /> <img src="https://www.naps2.com/images/naps2-desktop-mac.png?1" width="400" alt="NAPS2 on Mac" /> <img src="https://www.naps2.com/images/naps2-desktop-linux.png?1" width="400" alt="NAPS2 on Linux" />
  <br/>
  <i>NAPS2 on Windows, Mac, and Linux</i>
</p>

NAPS2 is a document scanning application with a focus on simplicity and ease of use. Scan your documents from WIA, TWAIN, SANE, and ESCL scanners, organize the pages as you like, and save them as PDF, TIFF, JPEG, or PNG. Optical character recognition (OCR) is available using [Tesseract](https://github.com/tesseract-ocr/tesseract).

System requirements:
- Windows 7+ (x64, x86)
- macOS 10.15+ (x64, arm64)
- Linux (x64, arm64) (GTK 3.20+, glibc 2.27+, libsane)

Visit the NAPS2 home page at [www.naps2.com](http://www.naps2.com).

Other links:
- [Downloads](https://www.naps2.com/download)
- [Documentation](https://www.naps2.com/support)
- [Translations](https://translate.naps2.com/)
- [File a Ticket](https://sourceforge.net/p/naps2/tickets/)
- [Donate](https://www.naps2.com/donate?src=readme)

## NAPS2.Sdk (for developers)

[![NuGet](https://img.shields.io/nuget/v/NAPS2.Sdk)](https://www.nuget.org/packages/NAPS2.Sdk/)

[NAPS2.Sdk](https://github.com/cyanfish/naps2/tree/master/NAPS2.Sdk) is a fully-featured scanning library, supporting WIA, TWAIN, SANE, and ESCL scanners on Windows, Mac, and Linux.
[Read more.](https://github.com/cyanfish/naps2/tree/master/NAPS2.Sdk)

## Build Instructions
Looking to contribute to NAPS2 or NAPS2.Sdk? Have a look at the [Github wiki](https://github.com/cyanfish/naps2/wiki/1.-Building-&-Development-Environment) for build instructions and more.

## License

NAPS2 is licensed under the GNU GPL 2.0 (or later). Some projects have additional license options:
- NAPS2.Escl.* - GNU LGPL 2.1 (or later)
- NAPS2.Images.* - GNU LGPL 2.1 (or later)
- NAPS2.Internals - GNU LGPL 2.1 (or later)
- NAPS2.Sdk - GNU LGPL 2.1 (or later)
- NAPS2.Sdk.Samples - MIT
