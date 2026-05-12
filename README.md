# Flex DP Geo Trace

Route visualization tool for DP1 Seattle Flex delivery partners. Upload Excel route data and see geo traces on an interactive map.

## Usage

1. Open `index.html` in a browser (no server needed)
2. Upload an Excel file with route data
3. Use filters to select station, route, or stop type
4. Click stops on the map for details

## Expected Excel Format

The tool auto-detects columns. Expected columns:

- route_id
- stop_number
- vehicle_stop_number
- stop_type (Station, Pickup, Dropoff)
- station_code
- address1, city, state, postcode
- enter_time, exit_time, scan_time
- scan_status (DELIVERED, DELIVERY_ATTEMPTED, PICKED_UP)
- scan_reason
- tracking_id
- employee_id
- enter_latitude, enter_longitude
- exit_latitude, exit_longitude
- stop_label
- stop_duration_mins
- previous_exit_to_current_enter_meters

## Features

- Numbered stop markers color-coded by status
- Route trace lines connecting stops in order
- Station marker with code label
- Click any stop for address, tracking ID, timing details
- Filter by station, route, or stop type
- Multi-route overview with distinct colors
