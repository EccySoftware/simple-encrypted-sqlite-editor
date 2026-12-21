#!/bin/bash
# Makes installable packages of the current Linux build:
#   dist/simple-encrypted-sqlite-editor-<version>-1.x86_64.rpm   (Fedora; needs: sudo dnf install rpm-build)
#   dist/simple-encrypted-sqlite-editor_<version>-1_amd64.deb    (Debian/Ubuntu/Mint; dpkg-deb, or ar+tar if missing)
#
# Installs to /opt/simple-encrypted-sqlite-editor, with a "simple-encrypted-sqlite-editor" command
# and a start-menu entry. Run tools/build.sh first. Usage: tools/package.sh [rpm|deb|all]
set -euo pipefail
HERE="$(cd "$(dirname "$0")/.." && pwd)"
NAME=simple-encrypted-sqlite-editor
TITLE="Simple Encrypted SQLite Editor"
EXE=SimpleEncryptedSQLiteEditor
APPDIR="$HERE/Builds - $EXE/Linux 64 bit/$EXE"
DIST="$HERE/dist"
URL="https://github.com/EccySoftware/$NAME"
MAINTAINER="EccySoftware <software@eccleston.com>"
WHAT="${1:-all}"

for f in "$EXE" "$EXE Libs"; do
  [ -e "$APPDIR/$f" ] || { echo "Missing $APPDIR/$f: run tools/build.sh first"; exit 1; }
done
OWN_LICENSE="$HERE/LICENSE"
[ -s "$OWN_LICENSE" ] || { echo "Missing $OWN_LICENSE"; exit 1; }

# Version: the project's ShortVersion (e.g. 1.32), the same number the About box shows
P="$HERE/$EXE.xojo_project"
VERSION="$(sed -n 's/^ShortVersion=//p' "$P")"
[ -n "$VERSION" ] || { echo "No ShortVersion in $P"; exit 1; }
RELEASE=1
echo "Packaging $TITLE $VERSION"

# ---------- the installed file tree, shared by both formats ----------
STAGE="$(mktemp -d)"
trap 'rm -rf "$STAGE"' EXIT
ROOT="$STAGE/root"
mkdir -p "$ROOT/opt/$NAME" "$ROOT/usr/bin" "$ROOT/usr/share/applications" "$ROOT/usr/share/doc/$NAME"
cp -a "$APPDIR/." "$ROOT/opt/$NAME/"
chmod 755 "$ROOT/opt/$NAME/$EXE" "$ROOT/opt/$NAME/$EXE Libs"
chmod 644 "$ROOT/opt/$NAME/$EXE Libs/"*
install -m 644 "$HERE/README.md" "$ROOT/usr/share/doc/$NAME/README.md"
install -m 644 "$HERE/CHANGELOG.md" "$ROOT/usr/share/doc/$NAME/CHANGELOG.md"
install -m 644 "$OWN_LICENSE" "$ROOT/opt/$NAME/LICENSE"
install -m 644 "$OWN_LICENSE" "$ROOT/usr/share/doc/$NAME/LICENSE"
install -m 644 "$OWN_LICENSE" "$ROOT/usr/share/doc/$NAME/copyright"   # the name Debian looks for

cat > "$ROOT/usr/bin/$NAME" <<EOS
#!/bin/sh
# Start $TITLE (installed in /opt/$NAME)
exec "/opt/$NAME/$EXE" "\$@"
EOS
chmod 755 "$ROOT/usr/bin/$NAME"

cat > "$ROOT/usr/share/applications/$NAME.desktop" <<EOS
[Desktop Entry]
Type=Application
Name=$TITLE
GenericName=SQLite Database Editor
Comment=View and edit SQLite databases, including ones encrypted by Xojo apps
Exec=$NAME
Icon=x-office-spreadsheet
Terminal=false
Categories=Development;Database;
Keywords=sqlite;database;sql;encrypted;aes;xojo;see;
EOS

SUMMARY="Editor for SQLite databases, including Xojo-encrypted ones"
DESCRIPTION="A free editor for SQLite databases. It also opens databases encrypted by
Xojo apps (SQLite Encryption Extension, AES-128 or AES-256), which other free tools
cannot read. Browse and edit tables, run SQL, change table structure, encrypt,
decrypt or change the password, vacuum, check integrity, export to CSV or JSON,
import CSV, and dump or import SQL."
mkdir -p "$DIST"

# ---------- RPM ----------
if [ "$WHAT" = all ] || [ "$WHAT" = rpm ]; then
  if ! command -v rpmbuild >/dev/null; then
    echo "RPM skipped: rpmbuild is not installed. Install it with:  sudo dnf install rpm-build"
  else
    TOP="$STAGE/rpmbuild"
    mkdir -p "$TOP"/{BUILD,RPMS,SOURCES,SPECS,SRPMS}
    cat > "$TOP/SPECS/$NAME.spec" <<EOS
# Prebuilt Xojo app: no compiling, no debug info, no automatic library scanning
# (its bundled Xojo libraries must not be offered to other packages).
%global debug_package %{nil}
%global __os_install_post %{nil}
%global _build_id_links none
AutoReqProv: no

Name:           $NAME
Version:        $VERSION
Release:        $RELEASE
Summary:        $SUMMARY
# MIT: the program. The Xojo runtime libraries come under Xojo's own terms.
License:        MIT AND LicenseRef-Xojo-Runtime
URL:            $URL
ExclusiveArch:  x86_64

Requires:       gtk3
Requires:       glib2
Requires:       libX11
Requires:       libunwind

%description
$DESCRIPTION

%install
cp -a "$ROOT/." %{buildroot}/

%files
/opt/$NAME
/usr/bin/$NAME
/usr/share/applications/$NAME.desktop
%doc /usr/share/doc/$NAME

%changelog
* $(LC_ALL=C date '+%a %b %d %Y') $MAINTAINER - $VERSION-$RELEASE
- $TITLE $VERSION
EOS
    rpmbuild --quiet --define "_topdir $TOP" -bb "$TOP/SPECS/$NAME.spec"
    cp "$TOP"/RPMS/x86_64/*.rpm "$DIST/"
    echo "Made $(ls "$DIST"/$NAME-"$VERSION"-*.rpm)"
  fi
fi

# ---------- DEB ----------
if [ "$WHAT" = all ] || [ "$WHAT" = deb ]; then
  DEB="$DIST/${NAME}_${VERSION}-${RELEASE}_amd64.deb"
  CTRL="$STAGE/control"
  mkdir -p "$CTRL"
  SIZE_KB=$(du -sk "$ROOT" | cut -f1)
  {
    echo "Package: $NAME"
    echo "Version: ${VERSION}-${RELEASE}"
    echo "Architecture: amd64"
    echo "Maintainer: $MAINTAINER"
    echo "Installed-Size: $SIZE_KB"
    echo "Homepage: $URL"
    echo "Section: database"
    echo "Priority: optional"
    # t64 names are used by Debian 13 / Ubuntu 24.04 and later; older releases use the plain names
    echo "Depends: libgtk-3-0t64 | libgtk-3-0, libglib2.0-0t64 | libglib2.0-0, libx11-6, libunwind8"
    echo "Description: $SUMMARY"
    echo "$DESCRIPTION" | sed 's/^/ /'
  } > "$CTRL/control"
  (cd "$ROOT" && find . -type f ! -path './DEBIAN/*' -printf '%P\0' | xargs -0 md5sum) > "$CTRL/md5sums"

  if command -v dpkg-deb >/dev/null; then
    mkdir -p "$ROOT/DEBIAN"
    cp "$CTRL/control" "$CTRL/md5sums" "$ROOT/DEBIAN/"
    dpkg-deb --root-owner-group --build "$ROOT" "$DEB" >/dev/null
    rm -rf "$ROOT/DEBIAN"
  else
    # A .deb is an ar archive of: debian-binary, control.tar.gz, data.tar.gz (in that order)
    W="$STAGE/deb"
    mkdir -p "$W"
    echo "2.0" > "$W/debian-binary"
    tar -C "$CTRL" --owner=0 --group=0 --numeric-owner -czf "$W/control.tar.gz" ./control ./md5sums
    tar -C "$ROOT" --owner=0 --group=0 --numeric-owner -czf "$W/data.tar.gz" .
    rm -f "$DEB"
    (cd "$W" && ar rc "$DEB" debian-binary control.tar.gz data.tar.gz)
  fi
  echo "Made $DEB"
fi
