import json
import re
import urllib.request

URLS = [
    "https://www.airbnb.com.pe/rooms/40671629",
    "https://www.airbnb.com.pe/rooms/51690473",
    "https://www.airbnb.com.pe/rooms/1375406416092822684",
    "https://www.airbnb.com.pe/rooms/1414662823584738693",
    "https://www.airbnb.com.pe/rooms/53213079",
    "https://www.airbnb.com.pe/rooms/53864280",
    "https://www.airbnb.com.pe/rooms/1404494354734477822",
    "https://www.airbnb.com.pe/rooms/578463381822184756",
    "https://www.airbnb.com.pe/rooms/43993482",
    "https://www.airbnb.com.pe/rooms/38162660",
]


def extract_images(url):
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0",
            "Accept-Language": "es-PE,es;q=0.9,en;q=0.8",
        },
    )
    with urllib.request.urlopen(request, timeout=25) as response:
        html = response.read().decode("utf-8", "ignore")

    raw = re.findall(r"https://a0\.muscache\.com/im/pictures/[^\"\\\s<>]+", html)
    cleaned = []
    seen = set()
    for item in raw:
        item = item.replace("\\u0026", "&")
        if "airbnb-platform-assets" in item:
            continue
        if item in seen:
            continue
        seen.add(item)
        cleaned.append(item)
    return cleaned


results = {}
for url in URLS:
    try:
        results[url] = extract_images(url)
    except Exception as exc:
        results[url] = {"error": str(exc)}

print(json.dumps(results, indent=2, ensure_ascii=False))
