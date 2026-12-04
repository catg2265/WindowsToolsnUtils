#!/bin/bash

osascript <<EOF
tell application "Terminal"
    set bounds of front window to {100, 100, 800, 600}
end tell
EOF

# -----------------------------
# Mac Battery Quick Test - Dobbeltklik version
# -----------------------------

DURATION_MINUTES=5

echo "Preparing Mac for battery test..."

# -----------------------------
# Prevent Sleep / Display Off
# -----------------------------

caffeinate -dimsu &
CAFFEINATE_PID=$!

# Ensure cleanup on exit
cleanup() {
    echo "Stopping test..."

    kill $LOAD_PID 2>/dev/null
    kill $CAFFEINATE_PID 2>/dev/null

    exit
}
trap cleanup EXIT INT TERM

# -----------------------------
# Battery Helper
# -----------------------------

# Get starting battery %
get_battery() {
    pmset -g batt | grep -Eo '[0-9]+%' | head -1 | tr -d '%'
}

startPercent=$(get_battery)
startTime=$(date +%s)

echo "Starting battery: $startPercent%"

# -----------------------------
# Adaptive CPU Scaling
# -----------------------------

CPU_CORES=$(sysctl -n hw.logicalcpu)
CPU_FREQ=$(sysctl -n hw.cpufrequency)

if [ -z "$CPU_FREQ" ]; then
    CPU_FREQ_MHZ = 2000
else
    CPU_FREQ_MHZ=$((CPU_FREQ / 1000000))
fi

BASE_FREQ_MHZ=2500
BASE_ITERATIONS=35000

ITERATIONS=$(($BASE_ITERATIONS * $CPU_FREQ_MHZ / $BASE_FREQ_MHZ))
if [[ "$ITERATIONS" -lt 10000 ]]; then
    ITERATIONS = 10000
fi

echo "CPU cores: $CPU_CORES"
echo "CPU Frequency: $CPU_FREQ_MHZ MHz"
echo "Loop iterations: $ITERATIONS"

# -----------------------------
# Functions
# -----------------------------

# CPU load function
cpu_load() {
    while true; do
        for ((i=1;i<=ITERATIONS;i++)); do
            x=$i
            x=$((x * x))
            x=$((x / 3 + 7))
        done

        # Disk activity
        TMP="/tmp/battery_test.tmp"
        head -c $((RANDOM % 4000 + 1000)) /dev/urandom > "$TMP"
        rm -f "$TMP"

        # Network activity
        curl -s --max-time 3 https://www.wikipedia.org > /dev/null

        sleep 0.5
    done
}

# Start CPU load in background
cpu_load &
LOAD_PID=$!

progress_bar() {
    start_time=$(date +%s)
    duration_seconds=$((DURATION_MINUTES * 60))
    bar_width=50

    spinner='|/-\'
    i=0

    while true; do
        now=$(date +%s)
        elapsed=$((now - start_time))

        if [ $elapsed -ge $duration_seconds ]; then
            break
        fi

        percent=$((elapsed * 100 / duration_seconds))
        if [ "$percent" -lt 1 ]; then percent=1; fi
        if [ "$percent" -gt 100 ]; then percent=100; fi

        filled=$((percent * bar_width / 100))
        empty=$((bar_width - filled))

        spin_char=${spinner:i++%${#spinner}:1}

        printf "\r%-80s" ""
        printf "\r%s [" "$spin_char"
        printf "%0.s#" $(seq 1 $filled)
        printf "%0.s-" $(seq 1 $empty)
        printf "] %3d%% (%02d:%02d/%02d:%02d)" \
            "$percent" \
            $((elapsed/60)) $((elapsed%60)) \
            $((duration_seconds/60)) $((duration_seconds%60)) 
        sleep 0.2
    done
    printf "\n"
}

# -----------------------------
# Adaptive Duration
# -----------------------------
testExtended=false

while true; do
    progress_bar
    currentPercent=$(get_battery)
    drop=$(( startPercent - currentPercent ))

    if [ "$drop" -lt 2 ]; then
        if [ "$testExtended" = false ]; then
            printf "Battery drop too small, Drop: $drop%% Extending test another $DURATION_MINUTES minutes... \n"
            testExtended=true
        else
            break
        fi
    else
        break
    fi
done

# -----------------------------
# Final Calculation
# -----------------------------
endPercent=$(get_battery)
endTime=$(date +%s)

printf "Ending battery: $endPercent%% \n"

get_battery_health() {
    local output design max

    output=$(ioreg -r -c AppleSmartBattery)
	
	health=$(echo "$output" | awk -F'= ' '
    /DesignCapacity/ {design=$2}
    /MaxCapacity/ {max=$2}
    END {
        if (design && max)
            printf "%.2f", (max * 100 / design)
    }
	')
	
	health=$(awk -v h="$health" 'BEGIN {
		if (h > 100) h = 100;
		printf "%.2f", h;
	}')
	
	if [[ -z "$health" ]]; then
		printf "Battery health: unavailable\n"
	else
		printf "Battery health: %s%%\n" "$health"
	fi
}

drop=$(( startPercent - endPercent ))
elapsedMinutes=$(( (endTime - startTime) / 60 ))

drainRate=$(echo "scale=4; $drop / $elapsedMinutes" | bc -l)
runtimeMinutes=$(echo "100 / $drainRate" | bc -l | cut -d'.' -f1)

get_battery_health
printf "Battery drop: $drop%% \n"
printf "Drain rate: $drainRate%% per minute \n"
printf "Estimated runtime: $runtimeMinutes min \n"

echo "Test complete. Close this window when done."
read -p "Press Enter to exit..."