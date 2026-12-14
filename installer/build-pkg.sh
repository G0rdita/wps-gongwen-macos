#!/bin/zsh
set -euo pipefail

installer_dir=${0:A:h}
source_dir=${installer_dir:h}
package=${1:-"$source_dir/WPS-Gongwen-macOS-v1.0.0.pkg"}
package=${package:a}
if [[ "$package" != *.pkg ]]; then
  print -u2 '输出文件名需要以 .pkg 结尾。'
  exit 1
fi

build_dir=$(/usr/bin/mktemp -d "${package:h}/.gongwen-build.XXXXXXXX")
trap '/bin/rm -rf -- "$build_dir"' EXIT
/bin/mkdir "$build_dir/Scripts"
/usr/bin/ditto --noextattr --noacl --noqtn \
  "$source_dir/gongwen-format-mac_" "$build_dir/Scripts/gongwen-format-mac_"
/bin/cp "$source_dir/install-macos.command" "$source_dir/LICENSE" "$source_dir/LICENSE-upstream.txt" "$build_dir/Scripts/"
/usr/bin/install -m 755 "$installer_dir/postinstall" "$build_dir/Scripts/postinstall"
/usr/bin/pkgbuild --nopayload --scripts "$build_dir/Scripts" \
  --identifier local.gongwen.wps.format --version 1.0.0 "$build_dir/gongwen-component.pkg"
/usr/bin/productbuild --distribution "$installer_dir/Distribution.xml" \
  --package-path "$build_dir" --resources "$installer_dir/Resources" "$build_dir/installer.pkg"
/bin/mv "$build_dir/installer.pkg" "$package"
print -r -- "已生成 $package"
