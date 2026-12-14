import re, os
from PIL import Image, ImageChops, ImageOps

BROWSER_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]

COLOR_0     = "#C83232"
COLOR_1     = "#7D327D"
COLOR_2     = "#3232C8"
DARK_BG     = "#323232"
DARK_ROW    = "#3C3C3C"
CONST_CONV  = 3
DIR_CREDS   = "credential"
DIR_JSONS   = "json"
DIR_OUT     = "hako"
DIR_TXT     = "txt"
DIR_TOURS   = "tour"
FILE_CHANT  = "chant.txt"
FILE_HAKO   = "hako.json"
SCALE_PERF  = -1.5
TEAMS_RE    = r"([^\s(]+)\s*\(([-]?\d+(?:\.\d+)?)\)"
THRESH_CHRL = 50
THRESH_CHRM = 40
THRESH_CHRS = 30
THRESH_SONG = 35
THRESH_TEAM = 4
THRESH_TIME = 17.5
THRESH_WTCH = 5
TXT_ALIAS   = os.path.join("txt", "alias.txt")
TXT_CODE    = os.path.join("txt", "code.txt")
TXT_MODE    = os.path.join("txt", "mode.txt")
TXT_THEME   = os.path.join("txt", "theme.txt")
TXT_SUB     = os.path.join("txt", "sub.txt")

ANT_URL_ALIAS   = "https://docs.google.com/spreadsheets/d/1JjI2GaHjAGr6dABR9Mo_mZ0CdKbXrvlKHnIpttr22uo/export?format=csv&gid=0"
ANT_KEY_STATS   = "1R1Th9ngAr5RwQxX5KforK8xDzplRXGbcF1axCE8liF4"
ANT_MAP_STATS   = {
    "Usual"                 : 0,
    "Watched"               : 220235184,
    "Watched OP"            : 313246506,
    "Watched IN"            : 1251660941,
    "Watched IN -Chanting"  : 559526622,
    "Watched 2+8s"          : 881563885,
    "Watched 2010+"         : 548559487,
    "Random OP"             : 1955531566,
    "Random IN"             : 71038376,
    "JSON"                  : 487191751
}

TOUR_URL_ALIAS  = "https://docs.google.com/spreadsheets/d/1ihfqssregh74curDyvRE0GAFihQfovUAHpYDrtOIrOA/export?format=csv&gid=1903970832"
TOUR_KEY_STATS  = "1ihfqssregh74curDyvRE0GAFihQfovUAHpYDrtOIrOA"
TOUR_MAP_STATS  = {
    "Usual"         : 0,
    "Watched"       : 1719516221,
    "Watched OP"    : 1478248904,
    "Watched ED"    : 484347985,
    "Watched IN"    : 1177294729,
    "Watched 2+8s"  : 165193471,
    "Watched 5s"    : 676003100,
    "Random OP"     : 591917504,
    "Random ED"     : 601464032,
    "Random IN"     : 2075065970
}

EXCLUDED_TAGS = {
    "Female Protagonist",
    "Male Protagonist",
    "Primarily Female Cast",
    "Primarily Male Cast",
    "School",
    "Heterosexual",
    "Primarily Teen Cast",
    "Ensemble Cast"
}

def extract_year(vintage_str):
    years       = re.findall(r'\d{4}', str(vintage_str))
    year_val    = float(years[0])
    season_map  = {"winter": 0.00, "spring": 0.25, "summer": 0.50, "fall": 0.75}
    v_lower     = str(vintage_str).lower()
    decimal     = next((val for s, val in season_map.items() if s in v_lower), 0.0)

    return year_val + decimal

def format_year(val):
    year    = int(val)
    frac    = val - year
    season  = "Winter" if frac < 0.25 else "Spring" if frac < 0.50 else "Summer" if frac < 0.75 else "Fall"

    return f"{season} {year}"

def trim_whitespace(image_path, bg_color = "white"):
    with Image.open(image_path) as img:
        img     = img.convert("RGB")
        bg      = Image.new(img.mode, img.size, bg_color)
        diff    = ImageChops.difference(img, bg)
        bbox    = diff.getbbox()

        if bbox:
            img = img.crop(bbox)
            img = ImageOps.expand(img, border = 10, fill = bg_color)

            img.save(image_path, compress_level = 1, optimize = False)