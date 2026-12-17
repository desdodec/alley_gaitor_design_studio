# Alley Gaitor Design Studio
THIS IS WHAT I AM — deterministic movement portraits.

## Run
Python 3.10+ with Tk installed.
```
python -m pip install -r requirements.txt
python app.py
```
Load a folder containing extracted phyphox accelerometer CSV files (one recording per file). Select a recording, enter the two verified journey intervals in seconds, choose a palette and preview. Export SVG or PNG with a JSON provenance sidecar. Raw recordings remain local.

## Method
Each journey is divided into 180 equal elapsed-time bins. Each nonempty bin yields RMS deviation of acceleration magnitude from 9.80665 m/s². Empty bins are rejected rather than fabricated. Each bin produces one radial filament with a fixed angular position in a shared golden-angle framework. Its length is 20 times RMS deviation in drawing units. No random values, duplicated decorative filaments, smoothing or per-person normalization. Outward and return occupy opposite semicircles, with separate colors. The canvas framing adapts to the recording; physical drawing units remain fixed. This is a designed encoding, not a literal botanical measurement or biometric identification. Only acceleration magnitude is encoded. Use raw acceleration including gravity, not linear acceleration. Journey selection is manual to avoid guessing where walking starts and stops.
