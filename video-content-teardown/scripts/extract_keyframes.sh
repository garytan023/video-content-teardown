#!/bin/bash
# 批量抽帧 → 打时间戳 → 拼成 contact sheet，用于"逐帧真实查看"。
# 用法:
#   extract_keyframes.sh "<视频文件夹>" [输出目录=mix_frames] [起始序号=1] [结束序号=9999]
# 说明:
#   - 每条视频取 9 帧(<8s)或 12 帧(>=8s)，均匀分布(4%~96%)，每帧左上角烧录时间戳，3 列拼图。
#   - 用 mktemp -d 做每条独立临时目录，避免并发/残帧串扰(重要：曾因共用 tmp 导致残帧混入)。
#   - 沙箱单条命令约 45s 超时；视频多时用 起始/结束序号 分批跑(每批 ≤6~8 条)。
#   - 依赖 ffmpeg / ffprobe / ImageMagick(montage,convert)。
set -u
DIR="${1:?用法: extract_keyframes.sh <视频文件夹> [输出目录] [起始] [结束]}"
OUT="${2:-$DIR/mix_frames}"
START="${3:-1}"; END="${4:-9999}"
mkdir -p "$OUT"
cd "$DIR" || exit 1
idx=0
shopt -s nullglob
for f in *.mp4 *.mov *.MP4 *.MOV; do
  idx=$((idx+1))
  [ "$idx" -lt "$START" ] && continue
  [ "$idx" -gt "$END" ] && break
  id=$(printf "%02d" "$idx")
  T=$(mktemp -d)
  dur=$(ffprobe -v error -show_entries format=duration -of csv=p=0 "$f")
  [ -z "$dur" ] && { echo "skip $f (no duration)"; rm -rf "$T"; continue; }
  N=$(python3 -c "d=$dur; print(9 if d<8 else 12)")
  for i in $(seq 0 $((N-1))); do
    t=$(python3 -c "print(round($dur*(0.04+0.92*$i/($N-1)),2))")
    o=$(printf "$T/%02d.png" "$i")
    ffmpeg -nostdin -loglevel error -ss "$t" -i "$f" -frames:v 1 -vf "scale=340:-1" "$o" -y
    convert "$o" -gravity NorthWest -background '#000' -splice 0x24 \
      -fill yellow -pointsize 20 -annotate +5+2 "${t}s" "$o" 2>/dev/null
  done
  montage "$T"/*.png -tile 3x -geometry +3+3 -background '#222' "$OUT/${id}.jpg"
  rm -rf "$T"
  echo "$id  <-  $f  (${dur}s, ${N}f)"
done
echo "DONE -> $OUT  ($(ls "$OUT"/*.jpg 2>/dev/null | wc -l) sheets)"
echo "提示: 再压网页内嵌图 ->  for x in $OUT/*.jpg; do convert \"\$x\" -resize 660x -quality 72 \"\${x%.jpg}_web.jpg\"; done  (或单独建 mix_web/)"
