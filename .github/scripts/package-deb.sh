#!/usr/bin/env bash
# 将独立目录产物 dist/StockWidget 打包成 Debian 包
set -euo pipefail

if [[ -n "${VERSION:-}" ]]; then
  VER="$VERSION"
elif [[ "${GITHUB_REF_NAME:-}" == v* ]]; then
  VER="${GITHUB_REF_NAME#v}"
else
  VER="0.0.0-$(date +%Y%m%d)"
fi

ARCH="$(dpkg --print-architecture)"
case "$ARCH" in
  amd64) PACKAGE_ARCH="x64" ;;
  arm64) PACKAGE_ARCH="arm64" ;;
  *) echo "Unsupported Debian architecture: $ARCH" >&2; exit 1 ;;
esac
GLIBC_VERSION="$(getconf GNU_LIBC_VERSION)"
GLIBC_VERSION="${GLIBC_VERSION#glibc }"
if [[ ! "$GLIBC_VERSION" =~ ^[0-9]+(\.[0-9]+)+$ ]]; then
  echo "Cannot determine build glibc version" >&2
  exit 1
fi
PKG="stockwidget_${VER}_${ARCH}"

rm -rf "$PKG"
mkdir -p "$PKG/DEBIAN" "$PKG/opt/StockWidget" "$PKG/usr/bin" "$PKG/usr/share/applications"

# 把独立目录产物装进 /opt/StockWidget
cp -a dist/StockWidget/. "$PKG/opt/StockWidget/"

# 文档：README / LICENSE / NOTICE
mkdir -p "$PKG/usr/share/doc/stockwidget"
cp -a README.md LICENSE NOTICE "$PKG/usr/share/doc/stockwidget/"

# 应用菜单入口
# 桌面环境从系统图标主题读取菜单图标，不使用程序内嵌的 Qt 资源。
install -Dm644 resources/icons/Light_Default.png \
  "$PKG/usr/share/pixmaps/stockwidget.png"
cat > "$PKG/usr/share/applications/stockwidget.desktop" <<'EOF'
[Desktop Entry]
Name=StockWidget
Comment=极简透明盯盘 Widget 浮窗
Exec=/opt/StockWidget/StockWidget
Icon=stockwidget
Type=Application
Terminal=false
Categories=Utility;
EOF

# 命令行入口: /usr/bin/stockwidget
ln -s /opt/StockWidget/StockWidget "$PKG/usr/bin/stockwidget"

# 包元信息
cat > "$PKG/DEBIAN/control" <<EOF
Package: stockwidget
Version: $VER
Section: utils
Priority: optional
Architecture: $ARCH
Depends: libc6 (>= $GLIBC_VERSION), libxcb1, libxcb-cursor0, libxcb-shape0, libxcb-icccm4, libxcb-image0, libxcb-keysyms1, libxcb-render-util0, libxcb-xinerama0, libxkbcommon0, libxkbcommon-x11-0, libx11-6, libxext6, libxtst6, libegl1, libgl1, libfontconfig1, libdbus-1-3
Maintainer: sbr0574 <sbr0574@users.noreply.github.com>
Description: 极简透明盯盘 Widget 浮窗
EOF

dpkg-deb --build "$PKG"
mv "$PKG.deb" "StockWidget-Linux-${PACKAGE_ARCH}.deb"
echo "Built StockWidget-Linux-${PACKAGE_ARCH}.deb"
