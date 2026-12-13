#!/bin/sh
set -eu
cd "$HOME/LR8_VM"
mkdir -p runs
export LC_ALL=C

run_video() {
    name="$1"
    shift
    printf '\n%s START %s\n' "$(date -Is)" "$name"
    python3 program/video_check.py --video data/common_test.avi --out "runs/$name" "$@"
    printf '%s DONE %s\n' "$(date -Is)" "$name"
}

for repeat in 1 2 3; do
    run_video "base_r$repeat" --seconds 60
done

top -b -w 120 -d 15 > observations.txt &
monitor=$!
trap 'kill "$monitor" 2>/dev/null || true' EXIT
run_video stability_600 --seconds 600
kill "$monitor" 2>/dev/null || true
wait "$monitor" 2>/dev/null || true
trap - EXIT

for repeat in 1 2 3; do
    run_video "v1_A_r$repeat" --pace fast --width 640 --height 480 --seconds 60
    run_video "v1_B_r$repeat" --pace fast --width 320 --height 240 --seconds 60
done
printf '\n%s ALL VIDEO RUNS COMPLETE\n' "$(date -Is)"
