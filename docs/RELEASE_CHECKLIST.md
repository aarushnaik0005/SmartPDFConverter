# Release checklist

## Preparation

- [ ] Review changes, select the version in VERSION, update the README files, changelog and test record.
- [ ] Confirm source and binary distribution rights. Choose a project license before offering source reuse rights. No project license has been assumed.
- [ ] Review dependency notices. The local Inno Setup compiler identifies itself as non-commercial. Review the [publisher's commercial-use guidance](https://jrsoftware.org/inno-setup/purchase) if applicable.
- [ ] Verify pinned tools, action revisions and build host. Keep keys, credentials and internal paths out of the repository and release payload.
- [ ] Decide whether to sign the EXE, setup and uninstaller. Prefer trusted Authenticode signing and timestamping for public downloads. Document the unsigned status if applicable.

## Verification

- [ ] Run `.\build.ps1 -TestInstaller` on a clean checkout. Run the conversion suite on a Windows desktop with Office.
- [ ] Complete [clean-machine tests](TESTING.md) on Windows 10 and 11 using the actual installer and portable EXE.
- [ ] Verify the hosted workflow once repository access has been approved. Confirm it only stores build artifacts.
- [ ] Inspect both executables, versions, signatures and dependency notices. Recompute SHA-256 after any change, including signing. Run `.\tests\Verify-Release.ps1`.
- [ ] Confirm exactly these five files are selected from `release\`.

| Asset | Purpose |
| --- | --- |
| SmartPDFConverter_Setup.exe | Installer for the current Windows account |
| SmartPDFConverter_Portable.exe | Standalone file picker and conversion executable |
| README.md | Quick start, prerequisites and removal |
| THIRD_PARTY_NOTICES.md | Dependency and license information |
| SHA256SUMS.txt | SHA-256 of all four other files |

## Approval and publication

- [ ] Obtain the owner's explicit approval before pushing, tagging, sharing artifacts or publishing anything.
- [ ] Once approved, tag the reviewed commit and prepare release notes covering Office requirements, the Windows 11 menu location, signing status, known limitations and upgrade instructions.
- [ ] Attach only the verified assets. Exclude the build directory, test fixtures and private logs. Compare download hashes with the final trusted manifest. Archive the test record and a rollback copy.
