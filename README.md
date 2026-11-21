# PowerPilot

CPU / GPU power and performance tuner for the **Acer Predator Helios Neo 16S (PHN16S-71)**:
Core Ultra 7 255HX + RTX 5060 Laptop. Launch it from the **PowerPilot** desktop shortcut or `PowerPilot.bat`.
It asks for admin, which it needs for Acer modes/fans and NVIDIA clock control.

## Presets
| Preset | Acer mode | Fans | CPU | GPU |
|---|---|---|---|---|
| **Extreme OC** (CPU + GPU together) | Turbo | Max | Aggressive turbo, EPP 0, no parking, min 100 %, no caps | +175 core / +1000 mem, no cap |
| **Ultra CPU** (CPU-only work) | Turbo | Max | Aggressive turbo, EPP 0, no parking, min 100 %, no caps | Parked at 600 MHz, no OC |
| **Extreme GPU** | Turbo | Max | CPU capped 4.2 GHz (P) / 3.4 GHz (E), EPP 30 | +175 core / +1000 mem |
| **Turbo** | Turbo | Auto | Aggressive turbo, EPP 0, no core parking | +100 core / +500 mem |
| **Performance Efficient** | Performance | Auto | Efficient-aggressive turbo, EPP 25 | Undervolt: 2400 MHz cap +100 |
| **Cool Gaming** | Performance | 75 % | Efficient-aggressive, EPP 30 | Undervolt: 2250 MHz cap +100 |
| **Normal** | Balanced | Auto | Normal turbo, EPP 33 | Stock |
| **Silent** | Quiet | Auto | Efficient turbo, EPP 60 | 1500 MHz cap +100 |
| **Battery Efficient** | Balanced | Auto | Efficient turbo, P ≤ 3.8 GHz, E ≤ 3.0 GHz | 1200 MHz cap +100 |
| **Battery Max Life** | Eco | Auto | Turbo off, EPP 90 | 600 MHz cap |

Each tab (Mode & Fans, CPU, GPU) can be tuned on its own. **Save all tabs as profile...** saves your own presets.
By default PowerPilot switches to **Turbo** when you plug in and to **Battery Efficient** when you unplug,
while it's running. You can change both on the Profiles tab.

## How it works (no third-party drivers)
- **Power limits (PL1/PL2, GPU TGP)** come from the Acer operating mode, set through Acer's `AcerGamingFunction`
  WMI interface (the same firmware path PredatorSense uses). Balanced is about 72 W GPU and Turbo about 105 W.
- **Fans:** Auto, Max, or Custom % through the same interface.
- **CPU:** Windows power mode, turbo-boost mode, max/min state per core type, EPP, MHz caps and core parking,
  written to the active power plan for both AC and battery. Acer's software rewrites some of these after a mode
  change, so PowerPilot checks them about 3 s later and writes them again.
- **GPU:** clock cap and clock offsets through NVIDIA NVML (`nvml.dll`). **Undervolt = offset + clock cap**: the GPU
  reaches the capped clock at a lower voltage. Acer's own Turbo already uses +100 core.
- **Monitor:** CPU package watts (Windows Energy Meter / RAPL), Acer temperature and fan sensors, GPU stats from NVML.

## Benchmark (all presets, on AC, 19 Nov 2026)
30 s per test, 45 s cool-down at max fans before each. CPU = integer ops on all 20 cores (M ops/s);
GPU = FP16 8192² matrix multiply (TFLOPS). % is vs Normal.

| Preset | CPU only | GPU only | CPU + GPU together (CPU / GPU) |
|---|---|---|---|
| Extreme OC | 305 (87 %), 56 W | **20.8 (121 %)** | 290 / **19.9** |
| Ultra CPU | **387 (110 %)**, 85 W, peak 98 °C | 5.3 (GPU parked) | 323 / 5.5 |
| Extreme GPU | 330 (94 %), 61 W | 20.6 (120 %) | 353 / 17.4 |
| Turbo | 252 (72 %), 39 W | 20.3 (118 %) | 212 / **20.5** |
| Performance Efficient | 208 (59 %), 35 W | 20.6 (120 %) | **367** / 16.5 |
| Cool Gaming | **389 (111 %)**, 90 W | 18.3 (107 %) | 366 / 14.4 |
| Normal | 351 (100 %), 74 W | 17.2 (100 %) | 329 / 13.7 |
| Silent | 279 (79 %), 55 W | 16.6 (96 %) | 260 / 17.0 |
| Battery Efficient* | 278 (79 %), 48 W | 12.7 (74 %) | 243 / 13.2 |
| Battery Max Life* | 201 (57 %), 32 W | 5.4 (31 %) | 192 / 5.5 |

\* run on AC, so they show their limits, not battery life.

What it shows:
- **The GPU is cooling-limited.** Every Turbo-class preset tops out at about 20.5 TFLOPS, with the GPU at
  ~53 W and 86 °C (its power limit is 85–95 W). Extra power limit can't help; better airflow can.
- **The CPU has a heat trip.** In Turbo mode the CPU bursts to ~147 W, hits 105 °C within seconds, and the
  laptop then holds it at ~35–55 W for over a minute (the low CPU scores for Turbo, Extreme OC and
  Performance Efficient). Runs that stayed below 105 °C (Ultra CPU, Cool Gaming, Normal) kept 75–90 W and scored
  highest. CPU numbers vary from run to run because of this.
- **CPU clock caps don't stop the spike.** A follow-up test of Ultra CPU with P/E caps of none, 4.8/4.0, 4.5/3.6
  and 4.2/3.4 GHz scored 402, 340, 344 and 419. All four still peaked at ~140 W and 105 °C, and the spread is
  run-to-run noise, so Ultra CPU and Extreme OC stay uncapped. With a cap, Extreme OC scored lower under combined
  load (CPU 374 / GPU 17.0, against 394 / 18.7 uncapped).
- **The GPU undervolt works.** Silent's 1500 MHz cap gives 96 % of Normal's GPU speed alone, and more than Normal
  under combined load, at less power.

A cooling pad or a raised back edge helps every preset.

## Limits
- **No CPU undervolt.** Intel locks voltage control on Core Ultra 200HX laptops, and it would need a kernel driver.
- **No direct GPU wattage slider.** NVIDIA blocks it on laptops (`nvidia-smi -pl` is "not supported").
  The wattage follows the Acer mode.
- **GPU caps and offsets reset at reboot.** Enable *Start PowerPilot at Windows logon* to re-apply them
  automatically (a scheduled task with highest privileges, so there's no UAC prompt at logon).
- **Overclocks can be unstable.** If a game crashes or shows artefacts on Extreme OC, use Turbo or lower the offsets.

## Undo
**Power plans → Restore original settings** restores everything PowerPilot found on its first run
(`backup.json`). Command line: `python powerpilot.py --restore`. Other options: `--apply "Turbo"` and `--selftest`.
