#!/bin/bash

OUTPUT_FILE="mac_spec_sheet_$(date +%Y-%m-%d_%H-%M-%S).html"

echo "Generating styled Mac spec sheet..."

# --- Gather system info ---

cpuName=$(sysctl -n machdep.cpu.brand_string)
ramGB=$(( $(sysctl -n hw.memsize) / 1024 / 1024 / 1024 ))

gpuName=$(system_profiler SPDisplaysDataType | awk -F': ' '/Chipset Model/ {print $2; exit}')

osName=$(sw_vers -productName)
osVersion=$(sw_vers -productVersion)
os="$osName $osVersion"

# --- Get Mac Model ---

modelId=$(sysctl -n hw.model)
serial=$(system_profiler SPHardwareDataType | awk -F': ' '/Serial Number/ {print $2}')

get_release_period() {
    modelId="$1"

    # Apple Silicon (no Mid/Early/Late anymore)
    if echo "$modelId" | grep -q "^Mac[0-9]"; then
        echo "Apple Silicon (2020+)"
        return
    fi

    # Intel heuristic using generation number
    gen=$(echo "$modelId" | sed -E 's/.*([0-9]+),.*/\1/')

    case "$gen" in
        8|9) echo "Early 2011 – Mid 2012" ;;
        10|11) echo "Late 2012 – Late 2013" ;;
        12|13) echo "2014 – Early 2015" ;;
        14|15) echo "2016 – 2017" ;;
        16|17|18) echo "2018 – 2020" ;;
        *) echo "Unknown Year" ;;
    esac
}

# Full product name (most reliable human-readable)
modelName=$(system_profiler SPHardwareDataType | awk -F': ' '/Model Name/ {print $2}')

releasePeriod=$(get_release_period "$modelId")
macModel="$modelName ($releasePeriod)"

# Chip / CPU type
chip=$(sysctl -n machdep.cpu.brand_string 2>/dev/null)

if [ -z "$chip" ]; then
    chip=$(system_profiler SPHardwareDataType | awk -F': ' '/Chip/ {print $2}')
fi

# --- Disk Info ---

diskRows=""

# Boot disk (physical)
bootVolume=$(df / | tail -1 | awk '{print $1}')
bootDisk=$(diskutil info "$bootVolume" 2>/dev/null | awk -F': *' '/Part of Whole/ {print $2}')

# Internal physical disks only
physicalDisks=$(diskutil list internal physical | grep "^/dev/disk" | awk '{print $1}' | sed 's/\/dev\///')

get_disk_info () {
    disk=$1
    info=$(diskutil info "$disk")

    # Capacity
    capacity=$(echo "$info" | awk -F': *' '/Disk Size/ {print $2; exit}')

    # Type (SSD / HDD / Fusion)
    if echo "$info" | grep -q "Solid State: Yes"; then
        media="SSD"
    elif echo "$info" | grep -q "Solid State: No"; then
        media="HDD"
    elif echo "$info" | grep -qi "Fusion"; then
        media="Fusion"
    else
        media="Unknown"
    fi
	
	# --- Interface type (best-effort) ---
    transport=$(echo "$info" | awk -F': *' '/Protocol/ {print $2; exit}')
	
	# Normalize interface labels
    case "$transport" in
        "PCI-Express"|"PCI Express") iface="NVMe (PCIe)" ;;
        "SATA") iface="SATA" ;;
        "USB") iface="External (USB)" ;;
        "Thunderbolt") iface="External (Thunderbolt)" ;;
        *)
            # fallback inference
            if echo "$info" | grep -qi "NVMe"; then
                iface="NVMe"
            elif echo "$info" | grep -qi "SATA"; then
                iface="SATA"
            elif echo "$info" | grep -qi "ATA"; then
                iface="IDE/ATA (legacy)"
            else
                iface="Unknown"
            fi
        ;;
    esac
	
    echo "<tr><td>$media</td><td>$capacity ($iface)</td></tr>"
}

# --- Boot disk first ---
if [ -n "$bootDisk" ]; then
    diskRows+=$(get_disk_info "$bootDisk")
fi

# --- Other internal disks ---
for d in $physicalDisks; do
    if [ "$d" != "$bootDisk" ]; then
        diskRows+=$(get_disk_info "$d")
    fi
done

# Battery (if available)
batteryRow=""
if system_profiler SPPowerDataType | grep -q "Battery"; then
    batteryPercent=$(pmset -g batt | grep -o '[0-9]\+%' | head -1)
    batteryRow="<tr><td>Battery</td><td>${batteryPercent}</td></tr>"
fi

# Display info
displayInfo=$(system_profiler SPDisplaysDataType | awk -F': ' '/Resolution/ {print $2; exit}')
displayRow="<tr><td>Display</td><td>${displayInfo}</td></tr>"

# Price Estimation

VAT=1.25

estimate_price_dkk() {

    cpu="$1"
    ram="$2"
    storage="$3"
    modelClass="$4"  # MacBook Air / Pro / etc.

    base=0

    # --- CHIP VALUE (most important factor) ---
    if echo "$cpu" | grep -q "M3"; then base=9000
    elif echo "$cpu" | grep -q "M2"; then base=7000
    elif echo "$cpu" | grep -q "M1"; then base=5000
    elif echo "$cpu" | grep -q "Intel"; then base=1500
    else base=3000
    fi

    # --- RAM adjustment ---
    if [ "$ram" -ge 16 ]; then base=$((base + 1200))
    elif [ "$ram" -ge 32 ]; then base=$((base + 2500))
    fi

    # --- Storage adjustment ---
    if [ "$storage" -ge 1024 ]; then base=$((base + 1500))
    elif [ "$storage" -ge 512 ]; then base=$((base + 700))
    fi

    # --- Model class multiplier ---
    if echo "$modelClass" | grep -qi "Pro"; then
        base=$((base * 12 / 10))
    fi

    echo "$base"
}

estimatedPrice=$(estimate_price_dkk "$cpuName" "$ramGB" "$storageGB" "$modelClass")
vatIncluded=$(( estimatedPrice * 125 / 100 ))

# --- HTML OUTPUT (your exact design) ---

cat <<EOF > "$OUTPUT_FILE"
<!DOCTYPE html>
<html>
<head>
<meta charset='UTF-8'>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Spec Sheet</title>
<style>
body { font-family: Arial, sans-serif; width:210mm; margin:auto; background-color:#fff; color:#000; }
.container { border:2px solid #000; padding:20px 30px; box-sizing:border-box; }

.header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 25px;
}
.header .model {
    font-size: 28px;
    font-weight: bold;
    margin-left: 5px;
}

.divider {
    border-bottom: 2px solid #000;
    margin: 15px 0 25px 0;
}

.price-section {
    display: flex;
    justify-content: flex-start;
    font-size: 32px;
    font-weight: bold;
    margin-top: 10px;
}
.price-label {
    margin-left: 5px;
}
.price-value {
    color: #1a73e8;
    margin-left: 180px;
}

table { width:100%; border-collapse:collapse; font-size:18px; }
td { padding:12px 10px; border-bottom:1px solid #ccc; }
td:first-child { font-weight:bold; width:35%; }
.highlight { font-size:22px; font-weight:bold; color:#1a73e8; }

@media print {
    body { margin:0; }
    .container { border:none; padding:0; }
}
</style>
</head>

<body>
<div class='container'>

<div class="header">
	<div class="model">Model: $macModel</div>
</div>

<div class="divider"></div>

<table>
<tr><td>Processor</td><td>Chip: $chip CPU name: $cpuName</td></tr>
<tr><td>Hukommelse</td><td>${ramGB} GB RAM</td></tr>
$diskRows
<tr><td>Grafik</td><td>$gpuName</td></tr>
$displayRow
<tr><td>Styresystem</td><td>$os</td></tr>
$batteryRow
</table>

<div class="divider"></div>

<div class="price-section">
    <span class="price-label">Pris: <span class="price-value">Estimate: $estimatedPrice,- VAT included: @vatIncluded</span></span>
</div>

</div>
</body>
</html>
EOF

echo "Done: $OUTPUT_FILE"
open "$OUTPUT_FILE"