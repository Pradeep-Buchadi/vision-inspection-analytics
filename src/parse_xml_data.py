"""
ARGUS Fabric Inspection Data Parser
====================================
Parses XML defect reports from ARGUS vision inspection systems and generates
JSON data for dashboard visualization, including quality analytics.

Author: Pradeep Buchadi
"""

import os
import xml.etree.ElementTree as ET
from datetime import datetime
from collections import defaultdict
import json
from pathlib import Path

# Configuration
EXPORT_FOLDER = Path(__file__).parent / "Files to chck" / "export"
OUTPUT_FILE = Path(__file__).parent / "dashboard_data.json"


def parse_xml_file(file_path):
    """Parse a single XML file and extract roll and defect information."""
    try:
        tree = ET.parse(file_path)
        root = tree.getroot()

        roll_info = root.find('Roll_Info')
        if roll_info is None:
            return None

        roll_data = {
            'roll_id': roll_info.findtext('ROLL_ID', ''),
            'brand_id': roll_info.findtext('BRAND_ID', ''),
            'department_id': roll_info.findtext('DEPARTMENT_ID', ''),
            'machine_id': roll_info.findtext('MACHINE_ID', ''),
            'operator_id': roll_info.findtext('OPERATOR_ID', '').strip(),
            'start_time': roll_info.findtext('START_TIME', ''),
            'end_time': roll_info.findtext('END_TIME', ''),
            'fabric_name': roll_info.findtext('FABRIC_NAME', ''),
            'roll_length_m': float(roll_info.findtext('ROLL_LENGTH_M', '0') or 0),
            'roll_width_mm': float(roll_info.findtext('ROLL_WIDTH_MM', '0') or 0),
            'defects_num': int(roll_info.findtext('DEFECTS_NUM', '0') or 0),
            'events_num': int(roll_info.findtext('EVENTS_NUM', '0') or 0),
            'stop_count': int(roll_info.findtext('STOP_COUNT', '0') or 0),
            'roll_severity': float(roll_info.findtext('ROLL_SEVERITY', '0') or 0),
            'roll_total_score': float(roll_info.findtext('ROLL_TOTAL_SCORE', '0') or 0),
            'comment': roll_info.findtext('COMMENT', ''),
            'defects': []
        }

        # Parse date from start_time
        try:
            if roll_data['start_time']:
                dt = datetime.strptime(roll_data['start_time'], '%Y/%m/%d %H:%M')
                roll_data['date'] = dt.strftime('%Y-%m-%d')
                roll_data['hour'] = dt.hour
                roll_data['month'] = dt.strftime('%Y-%m')
                roll_data['week'] = dt.strftime('%Y-W%W')
                roll_data['day_of_week'] = dt.strftime('%A')
        except Exception:
            roll_data['date'] = ''
            roll_data['hour'] = 0
            roll_data['month'] = ''
            roll_data['week'] = ''
            roll_data['day_of_week'] = ''

        # Extract Defects
        defects_elem = root.find('Defects')
        if defects_elem is not None:
            for defect in defects_elem.findall('Defect'):
                defect_data = {
                    'cam_num': int(defect.findtext('CAM_NUM', '0') or 0),
                    'type': int(defect.findtext('TYPE', '0') or 0),
                    'type_description': defect.findtext('TYPE_DESCRIPTION', ''),
                    'color': int(defect.findtext('COLOR', '0') or 0),
                    'y_m': float(defect.findtext('Y_M', '0') or 0),
                    'x_mm': float(defect.findtext('X_MM', '0') or 0),
                    'length_mm': float(defect.findtext('LENGTH_MM', '0') or 0),
                    'width_mm': float(defect.findtext('WIDTH_MM', '0') or 0),
                    'area_mm2': float(defect.findtext('AREA_MM2', '0') or 0),
                    'rate_scores': float(defect.findtext('RATE_SCORES', '0') or 0),
                    'time': defect.findtext('TIME', '')
                }
                roll_data['defects'].append(defect_data)

        return roll_data

    except ET.ParseError as e:
        print(f"XML Parse Error in {file_path}: {e}")
        return None
    except Exception as e:
        print(f"Error processing {file_path}: {e}")
        return None


def analyze_data(rolls_data):
    """Analyze the parsed data and compute statistics."""

    stats = {
        'total_rolls': len(rolls_data),
        'total_defects': 0,
        'machines': {},
        'operators': {},
        'fabrics': {},
        'defect_types': {},
        'daily_data': defaultdict(lambda: {'rolls': 0, 'defects': 0, 'length': 0}),
        'monthly_data': defaultdict(lambda: {'rolls': 0, 'defects': 0, 'length': 0}),
        'weekly_data': defaultdict(lambda: {'rolls': 0, 'defects': 0, 'length': 0}),
        'hourly_data': defaultdict(lambda: {'rolls': 0, 'defects': 0}),
        'day_of_week_data': defaultdict(lambda: {'rolls': 0, 'defects': 0}),
        'camera_data': defaultdict(lambda: {'defects': 0}),
        'defect_positions': [],
        'defect_sizes': [],
        'rolls_timeline': [],
        'defects_per_roll_distribution': [],
        'defects_per_meter': [],
        # Analytics layer
        'quality_insights': {}
    }

    for roll in rolls_data:
        num_defects = roll['defects_num']
        stats['total_defects'] += num_defects

        # Machine stats
        machine = roll['machine_id'] or 'Unknown'
        if machine not in stats['machines']:
            stats['machines'][machine] = {'rolls': 0, 'defects': 0, 'total_length': 0}
        stats['machines'][machine]['rolls'] += 1
        stats['machines'][machine]['defects'] += num_defects
        stats['machines'][machine]['total_length'] += roll['roll_length_m']

        # Operator stats
        operator = roll['operator_id'] or 'Unknown'
        if operator not in stats['operators']:
            stats['operators'][operator] = {'rolls': 0, 'defects': 0}
        stats['operators'][operator]['rolls'] += 1
        stats['operators'][operator]['defects'] += num_defects

        # Fabric stats
        fabric = roll['fabric_name'] or 'Unknown'
        if fabric not in stats['fabrics']:
            stats['fabrics'][fabric] = {'rolls': 0, 'defects': 0, 'total_length': 0}
        stats['fabrics'][fabric]['rolls'] += 1
        stats['fabrics'][fabric]['defects'] += num_defects
        stats['fabrics'][fabric]['total_length'] += roll['roll_length_m']

        # Time-based stats
        if roll['date']:
            stats['daily_data'][roll['date']]['rolls'] += 1
            stats['daily_data'][roll['date']]['defects'] += num_defects
            stats['daily_data'][roll['date']]['length'] += roll['roll_length_m']

        if roll['month']:
            stats['monthly_data'][roll['month']]['rolls'] += 1
            stats['monthly_data'][roll['month']]['defects'] += num_defects
            stats['monthly_data'][roll['month']]['length'] += roll['roll_length_m']

        if roll['week']:
            stats['weekly_data'][roll['week']]['rolls'] += 1
            stats['weekly_data'][roll['week']]['defects'] += num_defects
            stats['weekly_data'][roll['week']]['length'] += roll['roll_length_m']

        if roll['hour'] is not None:
            stats['hourly_data'][roll['hour']]['rolls'] += 1
            stats['hourly_data'][roll['hour']]['defects'] += num_defects

        if roll['day_of_week']:
            stats['day_of_week_data'][roll['day_of_week']]['rolls'] += 1
            stats['day_of_week_data'][roll['day_of_week']]['defects'] += num_defects

        # Roll timeline data
        if roll['date']:
            stats['rolls_timeline'].append({
                'date': roll['date'],
                'machine': machine,
                'defects': num_defects,
                'length': roll['roll_length_m'],
                'fabric': fabric
            })

        stats['defects_per_roll_distribution'].append(num_defects)

        if roll['roll_length_m'] > 0:
            stats['defects_per_meter'].append({
                'date': roll['date'],
                'machine': machine,
                'defects_per_m': num_defects / roll['roll_length_m']
            })

        # Process individual defects
        for defect in roll['defects']:
            defect_type = defect['type_description'] or f"Type {defect['type']}"
            if defect_type not in stats['defect_types']:
                stats['defect_types'][defect_type] = 0
            stats['defect_types'][defect_type] += 1

            cam = f"Camera {defect['cam_num']}"
            stats['camera_data'][cam]['defects'] += 1

            if len(stats['defect_positions']) < 10000:
                stats['defect_positions'].append({
                    'x': defect['x_mm'],
                    'y': defect['y_m'],
                    'type': defect_type
                })

            if len(stats['defect_sizes']) < 10000:
                stats['defect_sizes'].append({
                    'area': defect['area_mm2'],
                    'width': defect['width_mm'],
                    'length': defect['length_mm'],
                    'type': defect_type
                })

    # Convert defaultdicts for JSON serialization
    stats['daily_data'] = dict(sorted(stats['daily_data'].items()))
    stats['monthly_data'] = dict(sorted(stats['monthly_data'].items()))
    stats['weekly_data'] = dict(sorted(stats['weekly_data'].items()))
    stats['hourly_data'] = {str(k): v for k, v in sorted(stats['hourly_data'].items())}
    stats['camera_data'] = dict(sorted(stats['camera_data'].items()))

    day_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    stats['day_of_week_data'] = {
        d: stats['day_of_week_data'][d] for d in day_order if d in stats['day_of_week_data']
    }

    if stats['total_rolls'] > 0:
        stats['avg_defects_per_roll'] = round(stats['total_defects'] / stats['total_rolls'], 2)
    else:
        stats['avg_defects_per_roll'] = 0

    for machine in stats['machines']:
        m = stats['machines'][machine]
        if m['rolls'] > 0:
            m['avg_defects_per_roll'] = round(m['defects'] / m['rolls'], 2)
            m['defects_per_meter'] = round(m['defects'] / m['total_length'], 2) if m['total_length'] > 0 else 0
        else:
            m['avg_defects_per_roll'] = 0
            m['defects_per_meter'] = 0

    for fabric in stats['fabrics']:
        f = stats['fabrics'][fabric]
        f['avg_defects_per_roll'] = round(f['defects'] / f['rolls'], 2) if f['rolls'] > 0 else 0

    # --- Quality Analytics Layer ---
    stats['quality_insights'] = generate_quality_insights(stats, rolls_data)

    return stats


def generate_quality_insights(stats, rolls_data):
    """Generate actionable quality intelligence from inspection data.

    This transforms raw defect data into manufacturing intelligence:
    - Defect density trends (are we getting better or worse?)
    - Camera hotspot analysis (which zones need attention?)
    - Shift/time pattern detection
    - Fabric-specific quality benchmarks
    - Severity classification and Pareto analysis
    """
    insights = {}

    # 1. Overall Quality Score (defects per 100m — industry-standard metric)
    total_length = sum(r['roll_length_m'] for r in rolls_data)
    if total_length > 0:
        insights['defects_per_100m'] = round(stats['total_defects'] / total_length * 100, 2)
    else:
        insights['defects_per_100m'] = 0

    # 2. Defect Density Trend (daily defects/m — are we improving?)
    daily_density = []
    for date, data in sorted(stats['daily_data'].items()):
        if data['length'] > 0:
            density = round(data['defects'] / data['length'], 4)
            daily_density.append({'date': date, 'defects_per_m': density, 'rolls': data['rolls']})
    insights['daily_density_trend'] = daily_density

    if len(daily_density) >= 2:
        first_half = daily_density[:len(daily_density)//2]
        second_half = daily_density[len(daily_density)//2:]
        avg_first = sum(d['defects_per_m'] for d in first_half) / len(first_half)
        avg_second = sum(d['defects_per_m'] for d in second_half) / len(second_half)
        if avg_first > 0:
            change_pct = round((avg_second - avg_first) / avg_first * 100, 1)
            insights['density_trend_direction'] = 'improving' if change_pct < 0 else 'worsening'
            insights['density_trend_change_pct'] = change_pct
        else:
            insights['density_trend_direction'] = 'stable'
            insights['density_trend_change_pct'] = 0

    # 3. Pareto Analysis — top defect types driving 80% of issues
    sorted_types = sorted(stats['defect_types'].items(), key=lambda x: -x[1])
    cumulative = 0
    pareto_items = []
    for dtype, count in sorted_types:
        cumulative += count
        pct = round(count / stats['total_defects'] * 100, 1) if stats['total_defects'] > 0 else 0
        cum_pct = round(cumulative / stats['total_defects'] * 100, 1) if stats['total_defects'] > 0 else 0
        pareto_items.append({
            'defect_type': dtype,
            'count': count,
            'percentage': pct,
            'cumulative_pct': cum_pct
        })
    insights['pareto_analysis'] = pareto_items

    # 4. Camera Hotspot Analysis — which cameras flag the most, suggesting zone problems
    camera_ranked = sorted(stats['camera_data'].items(), key=lambda x: -x[1]['defects'])
    insights['camera_hotspots'] = [
        {'camera': cam, 'defects': data['defects'],
         'pct_of_total': round(data['defects'] / stats['total_defects'] * 100, 1) if stats['total_defects'] > 0 else 0}
        for cam, data in camera_ranked
    ]

    # 5. Shift Pattern Analysis — defect rates by hour band
    shift_bands = {'Night (22-06)': [], 'Morning (06-14)': [], 'Afternoon (14-22)': []}
    for hour_str, data in stats['hourly_data'].items():
        hour = int(hour_str)
        rate = data['defects'] / data['rolls'] if data['rolls'] > 0 else 0
        if 22 <= hour or hour < 6:
            shift_bands['Night (22-06)'].append(rate)
        elif 6 <= hour < 14:
            shift_bands['Morning (06-14)'].append(rate)
        else:
            shift_bands['Afternoon (14-22)'].append(rate)

    insights['shift_analysis'] = {}
    for shift, rates in shift_bands.items():
        if rates:
            insights['shift_analysis'][shift] = {
                'avg_defects_per_roll': round(sum(rates) / len(rates), 2),
                'data_points': len(rates)
            }

    # 6. Fabric Quality Benchmarks
    fabric_benchmarks = []
    for fabric, data in stats['fabrics'].items():
        if data['total_length'] > 0:
            fabric_benchmarks.append({
                'fabric': fabric,
                'rolls_inspected': data['rolls'],
                'total_defects': data['defects'],
                'defects_per_100m': round(data['defects'] / data['total_length'] * 100, 2),
                'avg_defects_per_roll': data['avg_defects_per_roll']
            })
    fabric_benchmarks.sort(key=lambda x: -x['defects_per_100m'])
    insights['fabric_benchmarks'] = fabric_benchmarks

    # 7. Severity Distribution — classify defects by area
    severity_buckets = {'minor_lt500mm2': 0, 'moderate_500_2000mm2': 0, 'major_gt2000mm2': 0}
    for size in stats['defect_sizes']:
        area = size['area']
        if area < 500:
            severity_buckets['minor_lt500mm2'] += 1
        elif area < 2000:
            severity_buckets['moderate_500_2000mm2'] += 1
        else:
            severity_buckets['major_gt2000mm2'] += 1
    insights['severity_distribution'] = severity_buckets

    # 8. Width-zone Defect Heatmap — which cross-machine zones have issues
    width_zones = defaultdict(int)
    zone_width = 500  # mm
    for pos in stats['defect_positions']:
        zone = int(pos['x'] // zone_width) * zone_width
        zone_label = f"{zone}-{zone + zone_width}mm"
        width_zones[zone_label] += 1
    insights['width_zone_distribution'] = dict(sorted(width_zones.items()))

    return insights


def main():
    """Main function to parse all XML files and generate dashboard data."""
    print("=" * 60)
    print("ARGUS Fabric Inspection Data Parser")
    print("=" * 60)

    if not EXPORT_FOLDER.exists():
        print(f"Error: Export folder not found at {EXPORT_FOLDER}")
        return

    xml_files = list(EXPORT_FOLDER.glob("*.xml"))
    total_files = len(xml_files)
    print(f"\nFound {total_files} XML files to process...")

    rolls_data = []
    processed = 0
    errors = 0

    for i, xml_file in enumerate(xml_files):
        if (i + 1) % 500 == 0 or i == 0:
            print(f"Processing: {i + 1}/{total_files} files...")

        roll_data = parse_xml_file(xml_file)
        if roll_data:
            rolls_data.append(roll_data)
            processed += 1
        else:
            errors += 1

    print(f"\nProcessing complete!")
    print(f"  - Successfully parsed: {processed} files")
    print(f"  - Errors: {errors} files")

    print("\nAnalyzing data and generating quality insights...")
    stats = analyze_data(rolls_data)

    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Total Rolls Analyzed: {stats['total_rolls']:,}")
    print(f"Total Defects Found: {stats['total_defects']:,}")
    print(f"Average Defects per Roll: {stats['avg_defects_per_roll']}")
    print(f"\nMachines: {', '.join(stats['machines'].keys())}")
    print(f"Fabric Types: {len(stats['fabrics'])}")
    print(f"Operators: {len(stats['operators'])}")
    print(f"Defect Types: {', '.join(stats['defect_types'].keys())}")

    # Print quality insights
    qi = stats.get('quality_insights', {})
    if qi:
        print(f"\n{'=' * 60}")
        print("QUALITY INTELLIGENCE")
        print(f"{'=' * 60}")
        print(f"Defects per 100m: {qi.get('defects_per_100m', 'N/A')}")
        if 'density_trend_direction' in qi:
            print(f"Quality Trend: {qi['density_trend_direction']} ({qi['density_trend_change_pct']:+.1f}%)")
        sev = qi.get('severity_distribution', {})
        if sev:
            total_classified = sum(sev.values())
            if total_classified > 0:
                minor_pct = round(sev.get('minor_lt500mm2', 0) / total_classified * 100, 1)
                major_pct = round(sev.get('major_gt2000mm2', 0) / total_classified * 100, 1)
                print(f"Severity: {minor_pct}% minor | {major_pct}% major")
        pareto = qi.get('pareto_analysis', [])
        if pareto:
            top = pareto[0]
            print(f"Top Defect: {top['defect_type']} ({top['percentage']}% of all defects)")

    # Save to JSON
    print(f"\nSaving data to {OUTPUT_FILE}...")
    with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
        json.dump(stats, f, indent=2, ensure_ascii=False)

    print("Done!")
    print(f"\n{'=' * 60}")
    print("Open 'dashboard.html' in your browser to view the dashboard")
    print(f"{'=' * 60}")


if __name__ == "__main__":
    main()
