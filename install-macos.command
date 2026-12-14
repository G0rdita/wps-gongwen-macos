#!/bin/zsh
set -euo pipefail

bundle_dir=${0:A:h}
addons_dir="${GONGWEN_USER_DIR:-$HOME}/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
addon_name=gongwen-format-mac
source_dir="$bundle_dir/${addon_name}_"
publish_file="$addons_dir/publish.xml"

if [[ ! -d "${addons_dir:h}" ]]; then
  print -u2 '请先在这台 Mac 上启动一次 WPS Office，再运行本安装脚本。'
  exit 1
fi
if [[ ! -f "$source_dir/main.js" ]]; then
  print -u2 '找不到加载项文件。请解压整个安装包后再运行脚本。'
  exit 1
fi

mkdir -p "$addons_dir"
stage_dir=$(mktemp -d "$addons_dir/.gongwen-format-mac.XXXXXXXX")
trap 'rm -rf -- "$stage_dir"' EXIT
registration='<jsplugin name="gongwen-format-mac" type="wps" url="gongwen-format-mac_/" enable="enable_dev" install="null"/>'

if [[ -e "$publish_file" ]]; then
  if [[ "$(/usr/bin/xmllint --nonet --xpath 'name(/*)' "$publish_file")" != jsplugins ]]; then
    print -u2 'WPS 加载项列表格式无法识别，安装已中止。'
    exit 1
  fi
  cat > "$stage_dir/merge.xsl" <<XSL
<xsl:stylesheet version="1.0" xmlns:xsl="http://www.w3.org/1999/XSL/Transform">
  <xsl:output method="xml" encoding="UTF-8"/>
  <xsl:template match="@*|node()">
    <xsl:copy><xsl:apply-templates select="@*|node()"/></xsl:copy>
  </xsl:template>
  <xsl:template match="/jsplugins">
    <xsl:copy>
      <xsl:apply-templates select="@*|node()"/>
      <xsl:if test="not(*[@name='gongwen-format-mac'])">
        $registration
      </xsl:if>
    </xsl:copy>
  </xsl:template>
  <xsl:template match="/jsplugins/*[@name='report-page-number']"/>
  <xsl:template match="/jsplugins/*[@name='gongwen-format-mac']">
    <xsl:if test="not(preceding-sibling::*[@name='gongwen-format-mac'])">
      $registration
    </xsl:if>
  </xsl:template>
</xsl:stylesheet>
XSL
  /usr/bin/xsltproc --nonet "$stage_dir/merge.xsl" "$publish_file" > "$stage_dir/publish.xml"
else
  printf '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n  %s\n</jsplugins>\n' "$registration" > "$stage_dir/publish.xml"
fi

/usr/bin/xmllint --nonet --noout "$stage_dir/publish.xml"
/usr/bin/ditto "$source_dir" "$addons_dir/${addon_name}_"
mv -f -- "$stage_dir/publish.xml" "$publish_file"
print '已安装「公文排版」。退出并重新打开 WPS，打开文字文档后可在顶部使用。'
