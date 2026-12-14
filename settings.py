import json
import os
from copy import deepcopy
from path_handler import get_config_folder

config_file = get_config_folder() / 'config.json'
DEFAULTS = {
    'mission_name':'PLACEHOLDER','show_mission':True,'prefix':'T-',
    'box_bg_color':[0.0,0.0,0.0,255],'box_outline':[0.5,0.5,0.5,255],
    'txt_color':[255,255,255,255],'box_border_width':2,
    'auto_hold_time':'00:02:00','min_hold_reset':'00:00:40',
    'manual_concerns':'NO CONCERNS','touch_screen':False,'centering_offset':0,
    'countdown_text_color':[1.0,1.0,1.0,255], 'status_text_color':[1.0,1.0,1.0,255],
    'mission_text_color':[1.0,1.0,1.0,255], 'spreadsheet_link':'',
    'weather_sheet_cell':'','range_sheet_cell':'','vehicle_sheet_cell':'',
    'concerns_sheet_cell': '',
    'sheet_gid': '',
    'timeline_corner_radius': 24,

    # Custom UI theme
    'theme': {
        'primary_bg': '#0B1020',
        'secondary_bg': '#151C2A',
        'primary_accent': '#2563EB',
        'secondary_accent': '#334155',
        'primary_text': '#F8FAFC',
        'secondary_text': '#94A3B8',
        'border': '#475569',
        'go': '#22C55E',
        'no_go': '#EF4444',
        'warning': '#F59E0B',
        'hold': "#C67E09",
        'scrub': '#EF4444',
        'popout_bg': '#080B12',
        'timeline_bg': '#3B3B3B',
        'timeline_complete': '#006600',
        'timeline_ready': '#9C7800',
        'timeline_failed': '#C00000',
        'timeline_pending': '#505050',
        'timeline_text': '#FFFFFF'
    },
    'font_url': "",
    "popout_font_scales": {
        "countdown": 1.0,
        "status": 1.0,
        "concerns": 1.0,
        "timeline": 1.0
    },
    "streams": [
        {
            "name": 'StarBase Live',
            "url": "https://youtube.com/watch?v=mhJRzQsLZGg",
            "port": 8080
        }
    ]
}
def load():
    data = deepcopy(DEFAULTS)

    if config_file.exists():
        try:
            with config_file.open(encoding="utf-8") as f:
                saved = json.load(f)

            if isinstance(saved, dict):
                data.update(saved)
                data.pop("timeline_visible_events", None)

                # Merge theme settings with defaults.
                theme = deepcopy(DEFAULTS["theme"])

                if isinstance(saved.get("theme"), dict):
                    theme.update(saved["theme"])

                data["theme"] = theme

                # Merge individual popout font scales.
                scales = deepcopy(DEFAULTS["popout_font_scales"])

                if isinstance(saved.get("popout_font_scales"), dict):
                    scales.update(saved["popout_font_scales"])

                data["popout_font_scales"] = scales

        except (OSError, ValueError):
            pass

    return data

def save(data):
    config_file.parent.mkdir(parents=True,exist_ok=True)
    tmp=config_file.with_suffix('.json.tmp')
    with tmp.open('w',encoding='utf-8') as f: json.dump(data,f,indent=2)
    os.replace(tmp,config_file)
