# Simple Encrypted SQLite Editor

A free Linux program for viewing and editing SQLite databases, **including databases encrypted
by Xojo apps** (Xojo's `SQLiteDatabase.EncryptionKey`, AES-128 or AES-256).

Xojo encrypts SQLite with the SQLite Encryption Extension (SEE). Free tools such as
DB Browser for SQLite and SQLCipher use a different format and can't open these files.
This program can, because it is built with Xojo itself.

## Features

- **Open** plain or encrypted databases. When you give a password, both AES-128 and AES-256 are tried.
- **Browse and edit** tables: sortable, resizable columns; edit cells (with a confirmation);
  add and delete rows; select rows with Ctrl-click, Shift-click or the right-click menu.
- **SQL window** for running your own queries, and a **Table Structure** window.
- **Create tables** and **change a table's structure**.
- **Database menu:**
  - Encrypt, Change Password, Remove Encryption, Save Decrypted Copy
  - Vacuum and Check Integrity
  - Export a table to CSV or JSON, Import CSV (into a new or existing table)
  - Dump the database to an SQL file, Import SQL File
- **New…** on the opening screen creates an empty database, encrypted if you type a password.

## Install

Download the package for your system from the
[Releases](https://github.com/EccySoftware/simple-encrypted-sqlite-editor/releases) page:

- **Fedora and other RPM systems:**
  `sudo dnf install ./simple-encrypted-sqlite-editor-<version>-1.x86_64.rpm`
- **Debian, Ubuntu and Mint:**
  `sudo apt install ./simple-encrypted-sqlite-editor_<version>-1_amd64.deb`

It installs to `/opt/simple-encrypted-sqlite-editor`, adds a menu entry, and adds the command
`simple-encrypted-sqlite-editor`. Linux on 64-bit Intel/AMD (x86_64) only.

Tested on Fedora (Budgie and KDE Plasma) and Ubuntu 26.04 LTS.

## A word of care

Keep a copy of any database before you change it, and keep your passwords safe: an encrypted
database can't be opened without its password, and nobody can recover it for you.

## Building from source

The project is in Xojo's text format, for **Xojo 2025r2** or later. Xojo lets anyone build
Linux apps that use SQLite for free; saving changes to a text-format project needs a Xojo licence.

- Open `SimpleEncryptedSQLiteEditor.xojo_project` in Xojo and build for Linux 64-bit, or
- close Xojo and run `tools/build.sh` (it starts Xojo 2025r2, builds through its scripting
  socket and closes it again; edit the `IDE=` line if Xojo is somewhere else), then
  `tools/package.sh all` to make the .rpm and .deb in `dist/`
  (the .rpm needs `sudo dnf install rpm-build`).

## Licence

MIT, see [LICENSE](LICENSE). Copyright (c) 2026 EccySoftware.

The program is made with [Xojo](https://www.xojo.com). The "Made with Xojo" logo in the
About box and splash screen is Xojo, Inc.'s trademark, shown as Xojo's licence requires.
It is not covered by the MIT licence. The Xojo runtime libraries that come with the built program
are under Xojo's own terms.

## Contact

software@eccleston.com, or open an issue on GitHub.
