// Flex DP Geo Trace - Main Application
// Parses uploaded Excel route data and renders geo traces on Leaflet map

(function () {
    'use strict';

    // State
    let allData = [];
    let routeGroups = {};
    let map = null;
    let mapLayers = L.layerGroup();
    let selectedRoute = null;

    // Column name mapping (flexible matching)
    const COL_MAP = {
        route_id: ['route_id', 'routeid', 'route'],
        stop_number: ['stop_number', 'stopnumber', 'stop_num'],
        vehicle_stop_number: ['vehicle_stop_number', 'vehiclestopnumber', 'vehicle_stop'],
        stop_type: ['stop_type', 'stoptype', 'type'],
        station_code: ['station_code', 'stationcode', 'station'],
        address1: ['address1', 'address'],
        city: ['city'],
        state: ['state'],
        postcode: ['postcode', 'zip', 'zipcode'],
        enter_time: ['enter_time', 'entertime'],
        exit_time: ['exit_time', 'exittime'],
        scan_time: ['scan_time', 'scantime'],
        scan_status: ['scan_status', 'scanstatus', 'status'],
        scan_reason: ['scan_reason', 'scanreason', 'reason'],
        tracking_id: ['tracking_id', 'trackingid', 'tba'],
        employee_id: ['employee_id', 'employeeid'],
        enter_latitude: ['enter_latitude', 'enterlatitude', 'enter_lat'],
        enter_longitude: ['enter_longitude', 'enterlongitude', 'enter_lng', 'enter_lon'],
        exit_latitude: ['exit_latitude', 'exitlatitude', 'exit_lat'],
        exit_longitude: ['exit_longitude', 'exitlongitude', 'exit_lng', 'exit_lon'],
        stop_label: ['stop_label', 'stoplabel', 'label'],
        stop_duration_mins: ['stop_duration_mins', 'stopdurationmins', 'duration'],
        previous_exit_to_current_enter_meters: ['previous_exit_to_current_enter_meters', 'distance_meters']
    };

    // Initialize map
    function initMap() {
        map = L.map('map').setView([47.55, -122.33], 12);
        L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
            attribution: '&copy; OpenStreetMap contributors',
            maxZoom: 19
        }).addTo(map);
        mapLayers.addTo(map);
    }

    // Resolve column names from headers
    function resolveColumns(headers) {
        const resolved = {};
        const lowerHeaders = headers.map(h => (h || '').toString().toLowerCase().replace(/[\s_-]+/g, ''));

        for (const [key, aliases] of Object.entries(COL_MAP)) {
            const normalizedAliases = aliases.map(a => a.toLowerCase().replace(/[\s_-]+/g, ''));
            const idx = lowerHeaders.findIndex(h => normalizedAliases.includes(h));
            if (idx !== -1) {
                resolved[key] = headers[idx];
            }
        }
        return resolved;
    }

    // Parse Excel file
    function parseExcel(file) {
        const reader = new FileReader();
        reader.onload = function (e) {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });

            // Use first sheet
            const sheetName = workbook.SheetNames[0];
            const sheet = workbook.Sheets[sheetName];
            const json = XLSX.utils.sheet_to_json(sheet, { defval: '' });

            if (json.length === 0) {
                alert('No data found in the uploaded file.');
                return;
            }

            const headers = Object.keys(json[0]);
            const colMap = resolveColumns(headers);

            // Normalize data
            allData = json.map(row => ({
                route_id: String(row[colMap.route_id] || '').trim(),
                stop_number: parseInt(row[colMap.stop_number]) || 0,
                vehicle_stop_number: parseInt(row[colMap.vehicle_stop_number]) || 0,
                stop_type: String(row[colMap.stop_type] || '').trim(),
                station_code: String(row[colMap.station_code] || '').trim(),
                address: String(row[colMap.address1] || '').trim(),
                city: String(row[colMap.city] || '').trim(),
                state: String(row[colMap.state] || '').trim(),
                postcode: String(row[colMap.postcode] || '').trim(),
                enter_time: String(row[colMap.enter_time] || '').trim(),
                exit_time: String(row[colMap.exit_time] || '').trim(),
                scan_time: String(row[colMap.scan_time] || '').trim(),
                scan_status: String(row[colMap.scan_status] || '').trim(),
                scan_reason: String(row[colMap.scan_reason] || '').trim(),
                tracking_id: String(row[colMap.tracking_id] || '').trim(),
                employee_id: String(row[colMap.employee_id] || '').trim(),
                enter_lat: parseFloat(row[colMap.enter_latitude]) || null,
                enter_lng: parseFloat(row[colMap.enter_longitude]) || null,
                exit_lat: parseFloat(row[colMap.exit_latitude]) || null,
                exit_lng: parseFloat(row[colMap.exit_longitude]) || null,
                stop_label: String(row[colMap.stop_label] || row[colMap.stop_type] || '').trim(),
                duration_mins: parseFloat(row[colMap.stop_duration_mins]) || 0,
                distance_meters: parseFloat(row[colMap.previous_exit_to_current_enter_meters]) || 0
            })).filter(r => r.route_id);

            // Group by route
            routeGroups = {};
            allData.forEach(row => {
                if (!routeGroups[row.route_id]) {
                    routeGroups[row.route_id] = [];
                }
                routeGroups[row.route_id].push(row);
            });

            // Sort stops within each route
            for (const routeId of Object.keys(routeGroups)) {
                routeGroups[routeId].sort((a, b) => a.stop_number - b.stop_number);
            }

            populateFilters();
            renderRouteList();
            updateStats();
            showAllRoutes();

            document.getElementById('filters-section').style.display = 'block';
            document.getElementById('stats-bar').style.display = 'block';
            document.getElementById('legend').style.display = 'block';
        };
        reader.readAsArrayBuffer(file);
    }

    // Populate filter dropdowns
    function populateFilters() {
        const stations = [...new Set(allData.map(r => r.station_code).filter(Boolean))];
        const routes = Object.keys(routeGroups);

        const stationSelect = document.getElementById('filter-station');
        stationSelect.innerHTML = '<option value="">All Stations</option>';
        stations.forEach(s => {
            stationSelect.innerHTML += `<option value="${s}">${s}</option>`;
        });

        const routeSelect = document.getElementById('filter-route');
        routeSelect.innerHTML = '<option value="">All Routes</option>';
        routes.forEach(r => {
            const stops = routeGroups[r];
            const deliveries = stops.filter(s => s.stop_type === 'Dropoff').length;
            routeSelect.innerHTML += `<option value="${r}">${r} (${deliveries} deliveries)</option>`;
        });
    }

    // Render route list in sidebar
    function renderRouteList() {
        const list = document.getElementById('route-list');
        const routes = getFilteredRoutes();
        list.innerHTML = '';

        routes.forEach(routeId => {
            const stops = routeGroups[routeId];
            const deliveries = stops.filter(s => s.stop_type === 'Dropoff' && s.scan_status === 'DELIVERED').length;
            const attempted = stops.filter(s => s.scan_status === 'DELIVERY_ATTEMPTED').length;
            const station = stops[0]?.station_code || 'N/A';

            const item = document.createElement('div');
            item.className = 'route-item' + (selectedRoute === routeId ? ' active' : '');
            item.innerHTML = `
                <div class="route-id">Route ${routeId}</div>
                <div class="route-meta">${station} | ${deliveries} delivered | ${attempted} attempted</div>
            `;
            item.addEventListener('click', () => {
                selectedRoute = routeId;
                renderRouteList();
                showRoute(routeId);
            });
            list.appendChild(item);
        });
    }

    // Get filtered routes
    function getFilteredRoutes() {
        let routes = Object.keys(routeGroups);
        const stationFilter = document.getElementById('filter-station').value;
        const routeFilter = document.getElementById('filter-route').value;

        if (stationFilter) {
            routes = routes.filter(r => routeGroups[r].some(s => s.station_code === stationFilter));
        }
        if (routeFilter) {
            routes = [routeFilter];
        }
        return routes;
    }

    // Update stats
    function updateStats() {
        const routes = getFilteredRoutes();
        const allStops = routes.flatMap(r => routeGroups[r]);
        const delivered = allStops.filter(s => s.scan_status === 'DELIVERED').length;

        document.getElementById('stat-routes').textContent = routes.length;
        document.getElementById('stat-stops').textContent = allStops.length;
        document.getElementById('stat-delivered').textContent = delivered;
    }

    // Get color for a stop
    function getStopColor(stop) {
        if (stop.stop_type === 'Station') return '#032147';
        if (stop.stop_type === 'Pickup') return '#f39c12';
        if (stop.scan_status === 'DELIVERED') return '#2ecc71';
        if (stop.scan_status === 'DELIVERY_ATTEMPTED') return '#e74c3c';
        return '#888';
    }

    // Create numbered marker
    function createNumberedMarker(num, color, size) {
        size = size || 28;
        return L.divIcon({
            className: '',
            html: `<div class="stop-marker" style="width:${size}px;height:${size}px;background:${color};color:white;font-size:${size < 24 ? 9 : 11}px;">${num}</div>`,
            iconSize: [size, size],
            iconAnchor: [size / 2, size / 2]
        });
    }

    // Create station marker
    function createStationMarker(code) {
        return L.divIcon({
            className: '',
            html: `<div style="background:#032147;color:white;padding:4px 10px;border-radius:4px;font-weight:700;font-size:12px;border:2px solid white;box-shadow:0 2px 6px rgba(0,0,0,0.3);white-space:nowrap;">${code}</div>`,
            iconSize: [60, 24],
            iconAnchor: [30, 12]
        });
    }

    // Show a single route on map
    function showRoute(routeId) {
        mapLayers.clearLayers();
        const stops = routeGroups[routeId];
        if (!stops) return;

        const typeFilter = document.getElementById('filter-type').value;
        const bounds = L.latLngBounds();
        const tracePoints = [];
        let vehicleStopNum = 0;

        // Find station location (first stop with coords or pickup location)
        const stationStop = stops.find(s => s.stop_type === 'Station' && s.enter_lat);
        const pickupStop = stops.find(s => s.stop_type === 'Pickup' && s.enter_lat);
        const stationCoords = stationStop
            ? [stationStop.enter_lat, stationStop.enter_lng]
            : (pickupStop ? [pickupStop.enter_lat, pickupStop.enter_lng] : null);

        // Add station marker
        if (stationCoords) {
            const stationCode = stops[0]?.station_code || 'Station';
            const marker = L.marker(stationCoords, { icon: createStationMarker(stationCode) });
            marker.bindPopup(`<strong>${stationCode}</strong><br>Station`);
            mapLayers.addLayer(marker);
            bounds.extend(stationCoords);
            tracePoints.push(stationCoords);
        }

        // Process delivery/dropoff stops - deduplicate by vehicle_stop_number
        const vehicleStops = new Map();
        stops.forEach(stop => {
            if (typeFilter && stop.stop_type !== typeFilter) return;
            if (stop.stop_type === 'Station' || stop.stop_type === 'Pickup') return;
            if (!stop.enter_lat || !stop.enter_lng) return;

            const key = stop.vehicle_stop_number || stop.stop_number;
            if (!vehicleStops.has(key)) {
                vehicleStops.set(key, stop);
            }
        });

        // Add delivery markers
        vehicleStops.forEach((stop, vsn) => {
            const lat = stop.enter_lat;
            const lng = stop.enter_lng;
            const color = getStopColor(stop);
            const num = vsn || ++vehicleStopNum;

            const marker = L.marker([lat, lng], {
                icon: createNumberedMarker(num, color)
            });

            marker.on('click', () => showStopInfo(stop, num));
            mapLayers.addLayer(marker);
            bounds.extend([lat, lng]);
            tracePoints.push([lat, lng]);
        });

        // Also show pickups if filter allows
        if (!typeFilter || typeFilter === 'Pickup') {
            const pickups = stops.filter(s => s.stop_type === 'Pickup' && s.enter_lat);
            if (pickups.length > 0) {
                // Just show one pickup marker (they're all at the same location usually)
                const p = pickups[0];
                const marker = L.marker([p.enter_lat, p.enter_lng], {
                    icon: createNumberedMarker('P', '#f39c12', 24)
                });
                marker.bindPopup(`<strong>Pickup</strong><br>${pickups.length} packages<br>${p.address}, ${p.city}`);
                mapLayers.addLayer(marker);
                bounds.extend([p.enter_lat, p.enter_lng]);
            }
        }

        // Draw route trace line
        if (tracePoints.length > 1) {
            const polyline = L.polyline(tracePoints, {
                color: '#209dd7',
                weight: 3,
                opacity: 0.7,
                dashArray: '8, 6'
            });
            mapLayers.addLayer(polyline);
        }

        // Fit map to bounds
        if (bounds.isValid()) {
            map.fitBounds(bounds, { padding: [40, 40] });
        }
    }

    // Show all routes on map (overview)
    function showAllRoutes() {
        const routes = getFilteredRoutes();
        if (routes.length === 1) {
            showRoute(routes[0]);
            return;
        }

        mapLayers.clearLayers();
        const bounds = L.latLngBounds();
        const colors = ['#209dd7', '#753991', '#2ecc71', '#e74c3c', '#f39c12', '#1abc9c', '#e67e22', '#9b59b6'];

        routes.forEach((routeId, idx) => {
            const stops = routeGroups[routeId];
            const tracePoints = [];
            const color = colors[idx % colors.length];

            // Station marker
            const stationStop = stops.find(s => s.stop_type === 'Station' && s.enter_lat);
            const pickupStop = stops.find(s => s.stop_type === 'Pickup' && s.enter_lat);
            const stationCoords = stationStop
                ? [stationStop.enter_lat, stationStop.enter_lng]
                : (pickupStop ? [pickupStop.enter_lat, pickupStop.enter_lng] : null);

            if (stationCoords) {
                tracePoints.push(stationCoords);
                bounds.extend(stationCoords);

                if (idx === 0) {
                    const stationCode = stops[0]?.station_code || 'Station';
                    const marker = L.marker(stationCoords, { icon: createStationMarker(stationCode) });
                    mapLayers.addLayer(marker);
                }
            }

            // Delivery stops
            const vehicleStops = new Map();
            stops.forEach(stop => {
                if (stop.stop_type !== 'Dropoff') return;
                if (!stop.enter_lat || !stop.enter_lng) return;
                const key = stop.vehicle_stop_number || stop.stop_number;
                if (!vehicleStops.has(key)) {
                    vehicleStops.set(key, stop);
                }
            });

            vehicleStops.forEach((stop, vsn) => {
                const lat = stop.enter_lat;
                const lng = stop.enter_lng;
                const stopColor = getStopColor(stop);

                const marker = L.marker([lat, lng], {
                    icon: createNumberedMarker(vsn, stopColor, 22)
                });
                marker.on('click', () => showStopInfo(stop, vsn));
                mapLayers.addLayer(marker);
                bounds.extend([lat, lng]);
                tracePoints.push([lat, lng]);
            });

            // Route line
            if (tracePoints.length > 1) {
                const polyline = L.polyline(tracePoints, {
                    color: color,
                    weight: 3,
                    opacity: 0.6,
                    dashArray: '8, 6'
                });
                mapLayers.addLayer(polyline);
            }
        });

        if (bounds.isValid()) {
            map.fitBounds(bounds, { padding: [40, 40] });
        }
    }

    // Show stop info panel
    function showStopInfo(stop, num) {
        const panel = document.getElementById('info-panel');
        const title = document.getElementById('info-title');
        const content = document.getElementById('info-content');

        title.textContent = `Stop #${num} - ${stop.scan_status || 'Unknown'}`;
        content.innerHTML = `
            <div class="info-row"><strong>Address:</strong> ${stop.address}</div>
            <div class="info-row"><strong>City:</strong> ${stop.city}, ${stop.state} ${stop.postcode}</div>
            <div class="info-row"><strong>Tracking:</strong> ${stop.tracking_id}</div>
            <div class="info-row"><strong>Scan Time:</strong> ${stop.scan_time}</div>
            <div class="info-row"><strong>Reason:</strong> ${stop.scan_reason}</div>
            <div class="info-row"><strong>Duration:</strong> ${stop.duration_mins} min</div>
            <div class="info-row"><strong>Distance from prev:</strong> ${Math.round(stop.distance_meters)}m</div>
            <div class="info-row"><strong>Enter:</strong> ${stop.enter_lat?.toFixed(6)}, ${stop.enter_lng?.toFixed(6)}</div>
            <div class="info-row"><strong>Exit:</strong> ${stop.exit_lat?.toFixed(6)}, ${stop.exit_lng?.toFixed(6)}</div>
        `;
        panel.style.display = 'block';
    }

    // Event listeners
    function setupEvents() {
        const uploadArea = document.getElementById('upload-area');
        const fileInput = document.getElementById('file-input');

        uploadArea.addEventListener('click', () => fileInput.click());

        uploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            uploadArea.classList.add('dragover');
        });
        uploadArea.addEventListener('dragleave', () => {
            uploadArea.classList.remove('dragover');
        });
        uploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            uploadArea.classList.remove('dragover');
            const file = e.dataTransfer.files[0];
            if (file) parseExcel(file);
        });

        fileInput.addEventListener('change', (e) => {
            const file = e.target.files[0];
            if (file) parseExcel(file);
        });

        // Filters
        document.getElementById('filter-station').addEventListener('change', () => {
            renderRouteList();
            updateStats();
            showAllRoutes();
        });
        document.getElementById('filter-route').addEventListener('change', () => {
            const routeId = document.getElementById('filter-route').value;
            if (routeId) {
                selectedRoute = routeId;
                showRoute(routeId);
            } else {
                selectedRoute = null;
                showAllRoutes();
            }
            renderRouteList();
            updateStats();
        });
        document.getElementById('filter-type').addEventListener('change', () => {
            if (selectedRoute) {
                showRoute(selectedRoute);
            } else {
                showAllRoutes();
            }
        });

        // Info panel close
        document.getElementById('info-close').addEventListener('click', () => {
            document.getElementById('info-panel').style.display = 'none';
        });
    }

    // Init
    document.addEventListener('DOMContentLoaded', () => {
        initMap();
        setupEvents();
    });
})();
