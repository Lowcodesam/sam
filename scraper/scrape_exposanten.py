"""
Exposanten Scraper — 172 vakbeurzen
====================================
Vereisten:
    pip install playwright beautifulsoup4 openpyxl lxml tqdm
    playwright install chromium

Gebruik:
    python scrape_exposanten.py                  # scrape alles
    python scrape_exposanten.py --fair anuga      # één beurs (naam bevat 'anuga')
    python scrape_exposanten.py --method html     # alleen HTML_SCRAPING beurzen
    python scrape_exposanten.py --workers 4       # parallelle workers (let op: CF-risico bij te veel)
    python scrape_exposanten.py --resume          # hervat vanuit eerder checkpoint
"""

import asyncio
import json
import re
import time
import random
import argparse
import traceback
from pathlib import Path
from datetime import datetime

from bs4 import BeautifulSoup
from playwright.async_api import async_playwright, TimeoutError as PWTimeout
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from tqdm import tqdm

# ── Directories ────────────────────────────────────────────────────────────────
OUTPUT_DIR  = Path("output")
CACHE_DIR   = Path("cache")
OUTPUT_DIR.mkdir(exist_ok=True)
CACHE_DIR.mkdir(exist_ok=True)

CHECKPOINT_FILE = OUTPUT_DIR / "checkpoint.json"
EXCEL_FILE      = OUTPUT_DIR / f"exposanten_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

# ── Beurzen database ───────────────────────────────────────────────────────────
# Elke entry: naam, url, methode, platform, land, scraper-functie naam
FAIRS = [
    # HTML_SCRAPING
    {"naam":"WoTS","url":"https://fhi.nl/en/wots/exposanten/","methode":"HTML","platform":"FHI WordPress","land":"NL","scraper":"scrape_fhi"},
    {"naam":"Vakbeurs Energie","url":"https://www.vakbeursenergie.nl/nl/exposantenlijst/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Empack Nederland","url":"https://www.empack.nl/exhibitor/","methode":"HTML","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_html","pages":30},
    {"naam":"Data Expo","url":"https://www.data-expo.nl/en/visitors/exhibitor-list","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Cybersec Netherlands","url":"https://www.cybersec-netherlands.com/visit/exhibitor-list","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Food Technology","url":"https://food-tech-event.nl/nl/exposantenlijst/","methode":"HTML","platform":"Mikrocentrum","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"VSK","url":"https://www.vsk.nl/bezoeken/exposantenlijst","methode":"HTML","platform":"Jaarbeurs","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Dutch Pork & Poultry Expo","url":"https://www.porkpoultryexpo.nl/en/participants/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"GroenTechniek Holland","url":"https://fedecomfairs.nl/groentechniekholland/merken-2024/","methode":"HTML","platform":"Fedecom","land":"NL","scraper":"scrape_fedecom"},
    {"naam":"Webwinkelvakdagen","url":"https://www.webwinkelvakdagen.nl/en/visitors/exhibitor-list","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Onderwijsbeurs Zuid","url":"https://www.onderwijsbeurszuid.nl/deelnemerslijst","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Onderwijsbeurs Midden","url":"https://www.studiekeuzebeurs.nl/deelnemerslijst","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Onderwijsbeurs Noordoost","url":"https://www.onderwijsbeurs.nl/deelnemerslijst","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Green Heating Solutions","url":"https://www.greenheatingsolutions.nl/exposantenlijst/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Gevel","url":"https://www.gevel-online.nl/exposantenlijst/","methode":"HTML","platform":"Jaarbeurs","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Nationale Sport Vakbeurs","url":"https://nationalesportvakbeurs.nl/beursplattegrond/","methode":"HTML","platform":"WordPress","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"InfraTech","url":"https://www.infratech.nl/exposanten/exposantenlijst-2019","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Schoonmaak Vakdagen","url":"https://www.schoonmaakvakdagen.nl/beursspecial/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Transport Compleet","url":"https://www.transportcompleet-gorinchem.nl/en/participants/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Workplace Xperience","url":"https://www.workplacexperience.nl/deelnemers","methode":"HTML","platform":"WordPress","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"FHI Electronics & Applications","url":"https://fhi.nl/en/eabeurs/exposanten/","methode":"HTML","platform":"FHI WordPress","land":"NL","scraper":"scrape_fhi"},
    {"naam":"LabNL","url":"https://fhi.nl/labnl/exposanten","methode":"HTML","platform":"FHI WordPress","land":"NL","scraper":"scrape_fhi"},
    {"naam":"Second Home Beurs","url":"https://www.secondhome.nl/beurs/utrecht/exposantenlijst/","methode":"HTML","platform":"Eigen CMS","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Design District","url":"https://designdistrict.nl/voor-deelnemers/deelnemersoverzicht/","methode":"HTML","platform":"WordPress","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"EventSummit","url":"https://eventsummit.nl/exposantenlijst","methode":"HTML","platform":"WordPress","land":"NL","scraper":"scrape_generic_list"},
    {"naam":"Agriflanders","url":"https://www.agriflanders.be/en/bezoekers-exposantenlijst/","methode":"HTML","platform":"Eigen CMS","land":"BE","scraper":"scrape_generic_list"},
    {"naam":"InterSolution","url":"https://intersolution.be/en/visit/exhibitor-list","methode":"HTML","platform":"Eigen CMS","land":"BE","scraper":"scrape_generic_list"},
    {"naam":"Polyclose","url":"https://polyclose.be/en/exhibitors/list","methode":"HTML","platform":"Eigen CMS","land":"BE","scraper":"scrape_generic_list"},
    {"naam":"LogiMAT","url":"https://www.logimat-messe.de/en/fair/exhibitor-directory","methode":"HTML","platform":"Drupal","land":"DE","scraper":"scrape_generic_list"},
    {"naam":"Anuga","url":"https://www.anuga.com/anuga-exhibitors/list-of-exhibitors/","methode":"HTML","platform":"Koelnmesse","land":"DE","scraper":"scrape_koelnmesse","pages":20},
    {"naam":"ISM Cologne","url":"https://www.ism-cologne.com/ism-cologne-exhibitors/list-of-exhibitors/","methode":"HTML","platform":"Koelnmesse","land":"DE","scraper":"scrape_koelnmesse","pages":10},
    {"naam":"spoga+gafa","url":"https://www.spogagafa.com/spoga-gafa-exhibitors/list-of-exhibitors/","methode":"HTML","platform":"Koelnmesse","land":"DE","scraper":"scrape_koelnmesse","pages":10},
    {"naam":"Interzum","url":"https://www.interzum.com/en/interzum-exhibitors/list-of-exhibitors/","methode":"HTML","platform":"Koelnmesse","land":"DE","scraper":"scrape_koelnmesse","pages":15},
    {"naam":"iVT Expo","url":"https://ivtexpo.com/exhibitor-list","methode":"HTML","platform":"PHP CMS","land":"DE","scraper":"scrape_ivt"},
    {"naam":"DOMOTEX","url":"https://www.domotex.de/en/expo/exhibitor-index/","methode":"HTML","platform":"Deutsche Messe","land":"DE","scraper":"scrape_deutschemesse"},
    {"naam":"LIGNA","url":"https://www.ligna.de/en/expo/exhibitor-index/","methode":"HTML","platform":"Deutsche Messe","land":"DE","scraper":"scrape_deutschemesse"},
    {"naam":"EuroBLECH","url":"https://www.euroblech.com/en-gb/exhibitor-list.html","methode":"HTML","platform":"RX Global","land":"DE","scraper":"scrape_generic_list"},
    {"naam":"R+T Stuttgart","url":"https://www.messe-stuttgart.de/r-t/en/exhibition/exhibitors-products/exhibitor-index/","methode":"HTML","platform":"Messe Stuttgart","land":"DE","scraper":"scrape_messe_stuttgart"},
    {"naam":"Vision Stuttgart","url":"https://www.messe-stuttgart.de/vision/en/exhibition/exhibitors-products/provisional-list-of-exhibitors/","methode":"HTML","platform":"Messe Stuttgart","land":"DE","scraper":"scrape_messe_stuttgart"},
    {"naam":"O&S SurfaceTechnology","url":"https://www.surface-technology-germany.de/en/expo/exhibitor-index/","methode":"HTML","platform":"Deutsche Messe","land":"DE","scraper":"scrape_deutschemesse"},

    # JS_RENDERED — via Playwright
    {"naam":"GreenTech Amsterdam","url":"https://www.greentech.nl/amsterdam/exhibitors","methode":"JS","platform":"RAI Amsterdam","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Intertraffic Amsterdam","url":"https://www.intertraffic.com/amsterdam/exhibitors","methode":"JS","platform":"RAI Amsterdam","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"BouwBeurs","url":"https://www.bouwbeurs.nl/bezoeken/exposantenlijst","methode":"JS","platform":"Jaarbeurs","land":"NL","scraper":"scrape_jaarbeurs"},
    {"naam":"TechniShow","url":"https://event.technishow.nl/bezoeken/exposantenlijst-2026","methode":"JS","platform":"Jaarbeurs","land":"NL","scraper":"scrape_jaarbeurs"},
    {"naam":"ESEF Maakindustrie","url":"https://event.maakindustrie.nl/bezoeken/exposantenlijst-2","methode":"JS","platform":"Jaarbeurs","land":"NL","scraper":"scrape_jaarbeurs"},
    {"naam":"Zorg & ict","url":"https://www.zorg-en-ict.nl/bezoeken/exposantenlijst","methode":"JS","platform":"Jaarbeurs","land":"NL","scraper":"scrape_jaarbeurs"},
    {"naam":"VIV Europe","url":"https://www.viveurope.nl/visit/exhibitor-list/","methode":"JS","platform":"WordPress","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Maritime Industry","url":"https://www.maritime-industry.nl/exhibitors/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":20},
    {"naam":"ICT & Logistiek","url":"https://www.ict-en-logistiek.nl/exposeren/deelnemerslijst-2025","methode":"JS","platform":"LogiNext","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Kunststoffenbeurs","url":"https://kunststoffenbeurs.nl/nl/plattegrond/exposantenlijst/","methode":"JS","platform":"Expodoc","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Precisiebeurs","url":"https://precisiebeurs.nl/nl/plattegrond/exposantenlijst/","methode":"JS","platform":"Expodoc","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Aquatech Amsterdam","url":"https://www.aquatechtrade.com/amsterdam/exhibitors","methode":"JS","platform":"RAI Amsterdam","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"HortiContact","url":"https://www.horticontact.nl/en/exhibitors/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":20},
    {"naam":"World Hydrogen Summit","url":"https://www.world-hydrogen-summit.com/exhibitor-list/","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Breakbulk Europe","url":"https://europe.breakbulk.com/exhibitors","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Europort","url":"https://www.europort.nl/exhibitor/exhibitor-list","methode":"JS","platform":"Ahoy","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Vakbeurs Recycling","url":"https://www.recyclingvakbeurs.nl/en/participants/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"EuroTier","url":"https://www.eurotier.com/en/exhibitor-directory","methode":"JS","platform":"DLG","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Victam International","url":"https://victaminternational.com/what-to-expect/exhibitors","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Vakbeurs Ruimte Licht Techniek","url":"https://vrlent.nl/bezoeker/exposanten","methode":"JS","platform":"Expo Houten","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Aqua Nederland","url":"https://www.aquanederland.nl/en/exhibitors/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"De Groene Sector Vakbeurs","url":"https://www.groenesector.nl/exhibitors/","methode":"JS","platform":"WordPress","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Logistica Next","url":"https://www.logistica-next.nl/bezoekers/exposantenlijst/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"PROVADA","url":"https://www.provada.nl/bezoekers/standhouders","methode":"JS","platform":"Eigen SPA","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Horecava","url":"https://www.horecava.nl/en/exhibitors","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":25},
    {"naam":"ISE","url":"https://www.iseurope.org/exhibitors","methode":"JS","platform":"Eigen SPA","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Zero Emission Ecomobiel","url":"https://www.ecomobiel.nl/nl/exposantenlijst/","methode":"JS","platform":"54events","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Industrial Heat & Power","url":"https://www.industrialheatandpower.nl/nl/deelnemers-exposantenlijst/","methode":"JS","platform":"54events","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Pumps & Valves Rotterdam","url":"https://www.pumpsvalves.nl/en/exhibitor/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":10},
    {"naam":"Solids Rotterdam","url":"https://www.solidsrotterdam.nl/exhibitors/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":10},
    {"naam":"Packaging Innovations NL","url":"https://www.packaging-innovations.nl/deelnemers/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":10},
    {"naam":"Interclean Amsterdam","url":"https://www.intercleanshow.com/amsterdam/exhibitor-list","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Huishoudbeurs","url":"https://www.huishoudbeurs.nl/deelnemers","methode":"JS","platform":"RAI","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Renovatie & Transformatie","url":"https://www.renovatiebeurs.nl/nl/exposantenlijst/","methode":"JS","platform":"54events","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Facilitair & Gebouwbeheer","url":"https://en.vakbeursfacilitair.nl/voorbeschouwen/deelnemerslijst/","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Festivak","url":"https://www.festivak.nl/en/exhibitors","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":10},
    {"naam":"Recreatie Vakbeurs","url":"https://www.recreatie-vakbeurs.nl/exhibitor/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"AgroTechniek Holland","url":"https://fedecomfairs.nl/agrotechniekholland/exposanten/","methode":"JS","platform":"Fedecom","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Offshore Energy Exhibition","url":"https://oeec.biz/exhibitors/exhibitor-list/","methode":"JS","platform":"Navingo","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"METSTRADE","url":"https://www.metstrade.com/exhibitors","methode":"JS","platform":"RAI","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Money20/20 Europe","url":"https://europe.money2020.com/attend/who-attends/attending-companies","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Trendz","url":"https://www.trendzvakbeurzen.nl/exhibitors/","methode":"JS","platform":"Easyfairs","land":"NL","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"showUP","url":"https://www.showup.nl/merken","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Rematec Amsterdam","url":"https://www.rematec.com/amsterdam/exhibitors","methode":"JS","platform":"RAI","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Monument","url":"https://www.monumentenbeurs.nl/nl/exposantenlijst/","methode":"JS","platform":"54events","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Building Holland","url":"https://www.buildingholland.nl/en/exhibitor/","methode":"JS","platform":"WordPress","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"Beurs Eigen Huis","url":"https://www.beurseigenhuis.nl/deelnemers","methode":"JS","platform":"Eigen","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"MaterialDistrict Utrecht","url":"https://utrecht.materialdistrict.com/visit/floorplan-and-exhibitors/","methode":"JS","platform":"Eigen SPA","land":"NL","scraper":"scrape_js_generic"},
    {"naam":"DIY Pro & Garden","url":"https://www.diy-pro-garden.be/en/plan-your-visit/exhibitor-s-list-2026/","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Maintenance Antwerp","url":"https://www.maintenance-expo.be/en/exhibitor/","methode":"JS","platform":"Easyfairs","land":"BE","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"Advanced Engineering Belgium","url":"https://www.ae-expo.be/en/exhibitors/","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Indumation.be","url":"https://www.indumation.be/en/visit/exhibitors-2026/","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Machineering","url":"https://www.machineering.eu/en/visit/exhibitors/","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Horeca Expo Gent","url":"https://www.horecaexpo.be/nl/exhibitors/","methode":"JS","platform":"Easyfairs","land":"BE","scraper":"scrape_easyfairs_js","pages":25},
    {"naam":"Batibouw","url":"https://www.batibouw.com/nl/lijst-van-exposanten/zoek-een-exposant","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"FIBO","url":"https://www.fibo.com/germany/de-de/ausstellerverzeichnis.html","methode":"JS","platform":"RX","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Prowood","url":"https://www.prowood-fair.be/en/exhibitors","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_pagination","page_param":"page"},
    {"naam":"Transport & Logistics Antwerp","url":"https://www.transport-logistics.be/en/exhibitors/","methode":"JS","platform":"Easyfairs","land":"BE","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"Empack Belgium","url":"https://www.empack.be/en/exhibitors/","methode":"JS","platform":"Easyfairs","land":"BE","scraper":"scrape_easyfairs_js","pages":15},
    {"naam":"Worksafe Belgium","url":"https://www.worksafe.be/en/exhibitors/","methode":"JS","platform":"Easyfairs","land":"BE","scraper":"scrape_easyfairs_js","pages":10},
    {"naam":"Solar Solutions Kortrijk","url":"https://en.solarsolutionskortrijk.be/for-visitors/general-information/exhibitor-list/","methode":"JS","platform":"Eigen","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Seafood Expo Global","url":"https://www.seafoodexpo.com/global/exhibitor-lists/","methode":"JS","platform":"SmallWorldLabs","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"Matexpo","url":"https://www.matexpo.com/en/visitor/exhibitors-list-2025","methode":"JS","platform":"Xporience","land":"BE","scraper":"scrape_js_generic"},
    {"naam":"HANNOVER MESSE","url":"https://www.hannovermesse.de/en/search/?category=ep","methode":"JS","platform":"Deutsche Messe","land":"DE","scraper":"scrape_hannovermesse"},
    {"naam":"AGRITECHNICA","url":"https://www.agritechnica.com/en/exhibitor-directory/exhibitors-2025","methode":"JS","platform":"NürnbergMesse","land":"DE","scraper":"scrape_nuernbergmesse_api"},
    {"naam":"MEDICA","url":"https://www.medica-tradefair.com/en/Exhibitors_Products/Exhibitor_index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"AMB Stuttgart","url":"https://www.messe-stuttgart.de/amb/en/exhibition/exhibitors-products/exhibitor-index/","methode":"JS","platform":"Messe Stuttgart","land":"DE","scraper":"scrape_messe_stuttgart"},
    {"naam":"SPS","url":"https://sps.mesago.com/nuernberg/en/exhibitor-search.html","methode":"JS","platform":"Mesago","land":"DE","scraper":"scrape_mesago"},
    {"naam":"Formnext","url":"https://formnext.mesago.com/frankfurt/en/exhibitor-search.html","methode":"JS","platform":"Mesago","land":"DE","scraper":"scrape_mesago"},
    {"naam":"interpack","url":"https://www.interpack.com/en/Exhibitors_Products/Exhibitors_Products_2026/Exhibitors_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"Embedded World","url":"https://www.embedded-world.de/en/exhibitors-products/find-exhibitors","methode":"JS","platform":"NürnbergMesse","land":"DE","scraper":"scrape_nuernbergmesse_api"},
    {"naam":"FachPack","url":"https://www.fachpack.de/en/exhibitors-products/find-exhibitors","methode":"JS","platform":"NürnbergMesse","land":"DE","scraper":"scrape_nuernbergmesse_api"},
    {"naam":"FRUIT LOGISTICA","url":"https://www.virtualmarket.fruitlogistica.com/en/list-of-exhibitors","methode":"JS","platform":"VirtualMarket SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Automechanika Frankfurt","url":"https://automechanika.messefrankfurt.com/frankfurt/en/exhibitor-search.html","methode":"JS","platform":"Messe Frankfurt","land":"DE","scraper":"scrape_messe_frankfurt"},
    {"naam":"ISH Frankfurt","url":"https://ish.messefrankfurt.com/frankfurt/en/exhibitor-search.html","methode":"JS","platform":"Messe Frankfurt","land":"DE","scraper":"scrape_messe_frankfurt"},
    {"naam":"Light + Building","url":"https://light-building.messefrankfurt.com/frankfurt/en/exhibitor-search.html","methode":"JS","platform":"Messe Frankfurt","land":"DE","scraper":"scrape_messe_frankfurt"},
    {"naam":"Motek Stuttgart","url":"https://www.motek-messe.de/en/exhibitor-index/","methode":"JS","platform":"Schall Messen","land":"DE","scraper":"scrape_js_infinite_scroll"},
    {"naam":"Control Stuttgart","url":"https://www.control-messe.de/en/list-of-exhibitors/","methode":"JS","platform":"Schall Messen","land":"DE","scraper":"scrape_js_infinite_scroll"},
    {"naam":"Uniti expo","url":"https://www.uniti-expo.de/en/exhibitors/exhibitor-directory","methode":"JS","platform":"Messe Stuttgart","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Gamescom","url":"https://exhibitors.gamescom.global/en/gamescom-exhibitors/list-of-exhibitors/","methode":"JS","platform":"Gamescom SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"ORGATEC","url":"https://www.orgatec.com/orgatec-exhibitors/list-of-exhibitors/","methode":"JS","platform":"Koelnmesse Xporience","land":"DE","scraper":"scrape_koelnmesse_xporience"},
    {"naam":"THE TIRE COLOGNE","url":"https://www.thetire-cologne.com/ttc-exhibitors/list-of-exhibitors/","methode":"JS","platform":"Koelnmesse Xporience","land":"DE","scraper":"scrape_koelnmesse_xporience"},
    {"naam":"FILTECH","url":"https://filtech.de/exhibition/exhibitor-list/","methode":"JS","platform":"Vue.js","land":"DE","scraper":"scrape_filtech_api"},
    {"naam":"EuroShop","url":"https://www.euroshop-tradefair.com/en/Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"ProWein","url":"https://www.prowein.com/vis/v1/en/search","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"K Düsseldorf","url":"https://www.k-online.com/en/Exhibitors_Products/All_Exhibitors_Products_2025/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"drupa","url":"https://www.drupa.com/vis/v1/en/directory/a","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"Valve World Expo","url":"https://www.valveworldexpo.com/en/Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"wire Düsseldorf","url":"https://www.wire-tradefair.com/en/Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"Tube Düsseldorf","url":"https://www.tube-tradefair.com/en/Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"COMPAMED","url":"https://www.compamed-tradefair.com/en/Exhibitors_Products/All_Exhibitors_Products_2025/Exhibitor_index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"A+A Düsseldorf","url":"https://www.aplusa-online.com/en/Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"Beauty Düsseldorf","url":"https://www.beauty-duesseldorf.com/en/Exhibitors_Products/All_Exhibitors_Products/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"TOP HAIR","url":"https://www.top-hair-international.com/en/Exhibitors_Products/All_Exhibitors_Products_2025/Exhibitor_Index_A-Z","methode":"JS","platform":"Messe Düsseldorf","land":"DE","scraper":"scrape_messe_duesseldorf"},
    {"naam":"IAA Transportation","url":"https://www.iaa-transportation.com/en/exhibitors/useful-information/exhibitor-directory","methode":"JS","platform":"Eigen SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"BIOFACH","url":"https://www.biofach.de/en/exhibitors-products","methode":"JS","platform":"Talque","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Spielwarenmesse","url":"https://www.spielwarenmesse.de/en/exhibitors-list/","methode":"JS","platform":"Eigen SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"ITB Berlin","url":"https://www.itb.com/en/itb-berlin-for-visitors/exhibitor-list","methode":"JS","platform":"ITB Navigator","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"IFA Berlin","url":"https://www.ifa-berlin.com/exhibitors","methode":"JS","platform":"Eigen SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Grüne Woche","url":"https://www.gruenewoche.de/en/about-us/exhibitor-list","methode":"JS","platform":"Messe Berlin","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Ambiente Frankfurt","url":"https://ambiente.messefrankfurt.com/frankfurt/en/exhibitor-search.html","methode":"JS","platform":"Messe Frankfurt","land":"DE","scraper":"scrape_messe_frankfurt"},
    {"naam":"ACHEMA","url":"https://www.achema.de/en/exhibitors","methode":"JS","platform":"Eigen","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"IAA Mobility","url":"https://exhibitors.iaa-mobility.com/exhibitordirectory/2025/list-of-exhibitors/","methode":"JS","platform":"jl.medien","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"bauma","url":"https://exhibitors.bauma.de/en/exhibitors-and-products/exhibitors-brand-names","methode":"JS","platform":"Messe München","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"electronica","url":"https://exhibitors.electronica.de/exhibitor-portal/2024/start/","methode":"JS","platform":"Messe München","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"productronica","url":"https://exhibitors.productronica.com/exhibitor-portal/2025/start/","methode":"JS","platform":"Messe München","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"IFAT","url":"https://exhibitors.ifat.de/en/exhibitors-products/exhibitors-brands","methode":"JS","platform":"Messe München","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"Transport Logistic","url":"https://transportlogistic.de/en/trade-fair/exhibitor-directory/","methode":"JS","platform":"Messe München","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"Automatica","url":"https://exhibitors.automatica-munich.com/en/exhibitors-details/exhibitors-brands/","methode":"JS","platform":"NürnbergMesse","land":"DE","scraper":"scrape_messe_muenchen"},
    {"naam":"OutDoor by ISPO","url":"https://outdoorexhibitors.ispo.com/onlinecatalog/2024/start/","methode":"JS","platform":"ISPO SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"ISPO Munich","url":"https://munichexhibitors.ispo.com/onlinecatalog/2025/","methode":"JS","platform":"ISPO SPA","land":"DE","scraper":"scrape_js_generic"},
    {"naam":"Internorga","url":"https://www.internorga.com/en/exhibit-visit/exhibitor-directory","methode":"JS","platform":"Hamburg Messe","land":"DE","scraper":"scrape_hamburg_messe"},
    {"naam":"SMM Hamburg","url":"https://www.smm-hamburg.com/exhibit-visit/exhibitor-directory","methode":"JS","platform":"Hamburg Messe","land":"DE","scraper":"scrape_hamburg_messe"},
    {"naam":"WindEnergy Hamburg","url":"https://www.windenergyhamburg.com/exhibit-visit/exhibitor-directory","methode":"JS","platform":"Hamburg Messe","land":"DE","scraper":"scrape_hamburg_messe"},
]

# ── Utility ────────────────────────────────────────────────────────────────────
def delay(min_s=1.5, max_s=3.5):
    time.sleep(random.uniform(min_s, max_s))

def clean(text):
    if not text:
        return ""
    return re.sub(r'\s+', ' ', text).strip()

def extract_domain(url):
    if not url:
        return ""
    m = re.search(r'https?://(?:www\.)?([^/]+)', url)
    return m.group(1) if m else url

# ── Browser setup ──────────────────────────────────────────────────────────────
async def new_browser(p):
    """Launch Chromium with stealth settings."""
    browser = await p.chromium.launch(
        headless=True,
        args=[
            '--no-sandbox',
            '--disable-blink-features=AutomationControlled',
            '--disable-dev-shm-usage',
            '--window-size=1920,1080',
        ]
    )
    context = await browser.new_context(
        user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        viewport={'width': 1920, 'height': 1080},
        locale='en-US',
        extra_http_headers={
            'Accept-Language': 'en-US,en;q=0.9',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        }
    )
    # Hide webdriver flag
    await context.add_init_script("""
        Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
        window.chrome = { runtime: {} };
        Object.defineProperty(navigator, 'plugins', { get: () => [1,2,3] });
    """)
    return browser, context

async def get_page_html(context, url, wait_for=None, timeout=20000):
    page = await context.new_page()
    try:
        await page.goto(url, timeout=timeout, wait_until='domcontentloaded')
        if wait_for:
            try:
                await page.wait_for_selector(wait_for, timeout=8000)
            except PWTimeout:
                pass
        await page.wait_for_timeout(random.randint(1500, 3000))
        html = await page.content()
        return html
    finally:
        await page.close()

# ── HTML Scrapers (no browser needed) ─────────────────────────────────────────
async def scrape_generic_list(fair, session_headers):
    """Tries multiple common HTML patterns to extract company names."""
    import requests
    results = []
    try:
        r = requests.get(fair['url'], headers=session_headers, timeout=15, allow_redirects=True)
        if r.status_code != 200:
            return results
        soup = BeautifulSoup(r.text, 'lxml')

        # Try multiple selectors
        candidates = []
        for sel in [
            'h2.company', 'h3.company', '.exhibitor-name', '.company-name',
            '.exposant-naam', '.exhibitor h2', '.exhibitor h3',
            'article.exposant h2', 'article.exposant h3',
            '.card-title', '.list-item-title', '.entry-title',
            'h2', 'h3',  # fallback
        ]:
            items = soup.select(sel)
            if items and len(items) > 3:
                candidates = items
                break

        for item in candidates:
            name = clean(item.get_text())
            if name and len(name) > 2 and len(name) < 120:
                # Try to find website link nearby
                parent = item.parent
                link = parent.find('a', href=lambda h: h and ('http' in h or '.nl' in h or '.com' in h or '.be' in h or '.de' in h))
                website = link['href'] if link and link.get('href') else ''
                results.append({"bedrijfsnaam": name, "website": extract_domain(website), "land": ""})
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_fhi(fair, session_headers):
    import requests
    results = []
    try:
        url = fair['url']
        page = 1
        while True:
            r = requests.get(f"{url}page/{page}/" if page > 1 else url, headers=session_headers, timeout=15)
            if r.status_code != 200:
                break
            soup = BeautifulSoup(r.text, 'lxml')
            items = soup.select('.exposant-item h3, .exhibitor-item h3, article.post h2, .entry-title, h3.title')
            if not items:
                break
            for item in items:
                name = clean(item.get_text())
                if name and len(name) > 2:
                    link = item.find_parent('a') or item.find('a')
                    website = ''
                    if link and link.get('href') and 'http' in link['href']:
                        website = extract_domain(link['href'])
                    results.append({"bedrijfsnaam": name, "website": website, "land": ""})
            if page > 20:
                break
            page += 1
            delay(1, 2)
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_fedecom(fair, session_headers):
    import requests
    results = []
    try:
        r = requests.get(fair['url'], headers=session_headers, timeout=15)
        soup = BeautifulSoup(r.text, 'lxml')
        for item in soup.select('h2, h3, .merk-naam, .brand-item, li.brand, .merken-item'):
            name = clean(item.get_text())
            if name and 5 < len(name) < 100:
                results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_koelnmesse(fair, session_headers):
    """Koelnmesse HTML template scraper with pagination."""
    import requests
    results = []
    base_url = fair['url']
    max_pages = fair.get('pages', 20)
    try:
        for page in range(1, max_pages + 1):
            url = f"{base_url}?page={page}" if page > 1 else base_url
            r = requests.get(url, headers=session_headers, timeout=15)
            if r.status_code != 200:
                break
            soup = BeautifulSoup(r.text, 'lxml')
            items = soup.select('.c-exhibitor-list__item, .exhibitor-item, .m-exhibitor-listitem, li.exhibitor')
            if not items:
                # fallback: look for company cards
                items = soup.select('[class*="exhibitor"]')
            if not items:
                break
            found = 0
            for item in items:
                name_el = item.select_one('h2, h3, .name, .title, strong')
                name = clean(name_el.get_text()) if name_el else clean(item.get_text())
                country_el = item.select_one('.country, [class*="country"]')
                country = clean(country_el.get_text()) if country_el else ''
                link_el = item.select_one('a[href*="http"]')
                website = extract_domain(link_el['href']) if link_el else ''
                if name and len(name) > 2:
                    results.append({"bedrijfsnaam": name, "website": website, "land": country})
                    found += 1
            if found == 0:
                break
            delay(1, 2.5)
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_ivt(fair, session_headers):
    import requests
    results = []
    try:
        for suffix in ['', '-b', '-c', '-d', '-e']:
            url = f"https://ivtexpo.com/exhibitor-list{suffix}"
            r = requests.get(url, headers=session_headers, timeout=15)
            if r.status_code != 200:
                break
            soup = BeautifulSoup(r.text, 'lxml')
            for item in soup.select('.exhibitor-name, h3, li.company, td.name'):
                name = clean(item.get_text())
                if name and 3 < len(name) < 100:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
            delay(0.8, 1.5)
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_deutschemesse(fair, session_headers):
    """Deutsche Messe Hannover — static HTML index."""
    import requests
    results = []
    try:
        r = requests.get(fair['url'], headers=session_headers, timeout=15)
        soup = BeautifulSoup(r.text, 'lxml')
        for item in soup.select('.exhibitor-index__item, .m-exhibitor, li.exhibitor, tr.exhibitor, .c-exhibitor'):
            name_el = item.select_one('strong, h3, h2, .name')
            name = clean(name_el.get_text()) if name_el else clean(item.get_text())
            country_el = item.select_one('.country, [data-country]')
            country = clean(country_el.get_text()) if country_el else ''
            if name and 3 < len(name) < 120:
                results.append({"bedrijfsnaam": name, "website": "", "land": country})
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_messe_stuttgart(fair, session_headers):
    """Messe Stuttgart — static index."""
    import requests
    results = []
    try:
        r = requests.get(fair['url'], headers=session_headers, timeout=15)
        soup = BeautifulSoup(r.text, 'lxml')
        for item in soup.select('.m-exhibitor-index__entry, .exhibitor-index-item, li.company, .exhibitor'):
            name_el = item.select_one('span.m-exhibitor-index__entry-name, strong, h3, h2')
            name = clean(name_el.get_text()) if name_el else clean(item.get_text())
            country_el = item.select_one('.country, span[class*="country"]')
            country = clean(country_el.get_text()) if country_el else ''
            if name and 3 < len(name) < 120:
                results.append({"bedrijfsnaam": name, "website": "", "land": country})
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

async def scrape_easyfairs_html(fair, session_headers):
    """Easyfairs HTML pagination scraper."""
    import requests
    results = []
    base_url = fair['url'].rstrip('/')
    max_pages = fair.get('pages', 20)
    try:
        for page in range(1, max_pages + 1):
            url = f"{base_url}/page/{page}/" if page > 1 else f"{base_url}/"
            r = requests.get(url, headers=session_headers, timeout=15)
            if r.status_code == 404:
                break
            if r.status_code != 200:
                delay()
                continue
            soup = BeautifulSoup(r.text, 'lxml')
            items = soup.select('.exhibitor, article.type-exhibitor, .company-item, .post-type-exhibitor')
            if not items:
                break
            for item in items:
                name_el = item.select_one('h2, h3, .company-name, .title')
                name = clean(name_el.get_text()) if name_el else ''
                link_el = item.select_one('a[href*="http"]:not([href*="/exhibitor/"])')
                website = extract_domain(link_el['href']) if link_el and link_el.get('href') else ''
                if name:
                    results.append({"bedrijfsnaam": name, "website": website, "land": ""})
            delay(1, 2)
    except Exception as e:
        print(f"  [!] {fair['naam']}: {e}")
    return results

# ── JS Scrapers (require Playwright) ──────────────────────────────────────────
async def scrape_js_generic(fair, context):
    """Generic JS scraper — load page, wait, extract text."""
    results = []
    try:
        html = await get_page_html(context, fair['url'], wait_for='.exhibitor, .company, article')
        soup = BeautifulSoup(html, 'lxml')
        for sel in ['.exhibitor-name', '.company-name', 'h3.name', '.card-title', 'h2.title', 'h3', 'h2']:
            items = soup.select(sel)
            if len(items) > 3:
                for item in items:
                    name = clean(item.get_text())
                    if name and 3 < len(name) < 120:
                        results.append({"bedrijfsnaam": name, "website": "", "land": ""})
                if results:
                    break
    except Exception as e:
        print(f"  [!] JS generic {fair['naam']}: {e}")
    return results

async def scrape_easyfairs_js(fair, context):
    """Easyfairs JS scraper — paginate through /exhibitors/ pages."""
    results = []
    base_url = fair['url'].rstrip('/')
    max_pages = fair.get('pages', 15)
    try:
        for page in range(1, max_pages + 1):
            url = f"{base_url}/page/{page}/" if page > 1 else f"{base_url}/"
            html = await get_page_html(context, url, wait_for='article, .exhibitor')
            soup = BeautifulSoup(html, 'lxml')
            items = soup.select('article.type-exhibitor, .exhibitor-card, .company-card, article[class*="exhibitor"]')
            if not items:
                items = soup.select('h2, h3')
            if not items:
                break
            for item in items:
                name_el = item.select_one('h2, h3, .name, strong') if item.name != 'h2' and item.name != 'h3' else item
                name = clean(name_el.get_text()) if name_el else ''
                country_el = item.select_one('[class*="country"]')
                country = clean(country_el.get_text()) if country_el else ''
                link_el = item.select_one('a[href*="."]')
                website = extract_domain(link_el['href']) if link_el and link_el.get('href') and 'http' in str(link_el.get('href','')) else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": website, "land": country})
            delay(1.5, 3)
    except Exception as e:
        print(f"  [!] Easyfairs JS {fair['naam']}: {e}")
    return results

async def scrape_jaarbeurs(fair, context):
    """Jaarbeurs platform — paginate /exposantenlijst/page/N."""
    results = []
    base_url = fair['url'].rstrip('/')
    try:
        page = 1
        while True:
            url = f"{base_url}/page/{page}" if page > 1 else base_url
            html = await get_page_html(context, url, wait_for='.exposant, article, .company')
            soup = BeautifulSoup(html, 'lxml')
            items = soup.select('.exposant-item, article.exposant, .company-card, .exhibitor-item')
            if not items:
                break
            for item in items:
                name_el = item.select_one('h2, h3, .name, .title')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
            page += 1
            if page > 30:
                break
            delay()
    except Exception as e:
        print(f"  [!] Jaarbeurs {fair['naam']}: {e}")
    return results

async def scrape_messe_duesseldorf(fair, context):
    """
    Messe Düsseldorf vis/v1 platform.
    Intercepteer het JSON-endpoint dat de pagina aanroept.
    """
    results = []
    api_data = []
    try:
        page = await context.new_page()
        # Vang JSON responses op
        async def handle_response(response):
            if 'vis/v1' in response.url and ('exhibitor' in response.url or 'company' in response.url or 'directory' in response.url):
                try:
                    data = await response.json()
                    if isinstance(data, list):
                        api_data.extend(data)
                    elif isinstance(data, dict) and 'items' in data:
                        api_data.extend(data['items'])
                    elif isinstance(data, dict) and 'data' in data:
                        api_data.extend(data.get('data', []))
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=25000, wait_until='networkidle')
        await page.wait_for_timeout(4000)
        # Scroll om meer te laden
        for _ in range(5):
            await page.keyboard.press('End')
            await page.wait_for_timeout(1500)
        await page.close()

        # Verwerk gevangen API-data
        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('companyName') or item.get('exhibitorName') or ''
                country = item.get('country') or item.get('countryCode') or ''
                website = item.get('website') or item.get('url') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            # Fallback: parse HTML
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('[class*="exhibitor"], [class*="company"]'):
                name_el = item.select_one('h2, h3, strong, .name')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] Messe Düsseldorf {fair['naam']}: {e}")
    return results

async def scrape_messe_frankfurt(fair, context):
    """Messe Frankfurt exhibitor-search platform — intercept API."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            if any(x in response.url for x in ['exhibitors', 'companies', 'search']):
                ct = response.headers.get('content-type', '')
                if 'json' in ct:
                    try:
                        data = await response.json()
                        if isinstance(data, list):
                            api_data.extend(data)
                        elif isinstance(data, dict):
                            for key in ['items', 'data', 'results', 'exhibitors']:
                                if key in data:
                                    api_data.extend(data[key])
                    except:
                        pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=25000, wait_until='networkidle')
        await page.wait_for_timeout(5000)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('exhibitorName') or item.get('companyName') or ''
                country = item.get('country') or item.get('countryIso') or ''
                website = item.get('website') or item.get('url') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('.exhibitor-card, .m-exhibitor, .company-item'):
                name_el = item.select_one('h2, h3, strong')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] Messe Frankfurt {fair['naam']}: {e}")
    return results

async def scrape_messe_muenchen(fair, context):
    """Messe München — intercept JSON API on exhibitors.*.de subdomain."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            ct = response.headers.get('content-type', '')
            if 'json' in ct and any(x in response.url for x in ['exhibitor', 'company', 'brand', 'list', 'catalog']):
                try:
                    data = await response.json()
                    if isinstance(data, list):
                        api_data.extend(data)
                    elif isinstance(data, dict):
                        for key in ['items', 'data', 'exhibitors', 'results', 'companies']:
                            if key in data and isinstance(data[key], list):
                                api_data.extend(data[key])
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=30000, wait_until='networkidle')
        await page.wait_for_timeout(5000)
        for _ in range(8):
            await page.keyboard.press('End')
            await page.wait_for_timeout(1500)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('exhibitorName') or item.get('companyName') or item.get('brandName') or ''
                country = item.get('country') or item.get('countryCode') or item.get('nation') or ''
                website = item.get('website') or item.get('url') or item.get('homepage') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for sel in ['.c-exhibitor', '.exhibitor-item', '.company-card', 'li.exhibitor']:
                for item in soup.select(sel):
                    name_el = item.select_one('h2, h3, strong, .name')
                    name = clean(name_el.get_text()) if name_el else ''
                    if name and 3 < len(name) < 120:
                        results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] Messe München {fair['naam']}: {e}")
    return results

async def scrape_hamburg_messe(fair, context):
    """Hamburg Messe — intercept JSON API."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            ct = response.headers.get('content-type', '')
            if 'json' in ct:
                try:
                    data = await response.json()
                    flat = []
                    if isinstance(data, list):
                        flat = data
                    elif isinstance(data, dict):
                        for key in ['items', 'data', 'exhibitors', 'results']:
                            if key in data and isinstance(data[key], list):
                                flat = data[key]
                                break
                    for item in flat:
                        if isinstance(item, dict) and ('name' in item or 'companyName' in item):
                            api_data.append(item)
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=25000, wait_until='networkidle')
        await page.wait_for_timeout(4000)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('companyName') or item.get('name') or ''
                country = item.get('country') or item.get('countryCode') or ''
                website = item.get('website') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('[class*="exhibitor"], [class*="company"]'):
                name_el = item.select_one('h2, h3, strong, .name')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] Hamburg Messe {fair['naam']}: {e}")
    return results

async def scrape_hannovermesse(fair, context):
    """HANNOVER MESSE — Deutsche Messe search interface with API interception."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            ct = response.headers.get('content-type', '')
            if 'json' in ct and 'search' in response.url:
                try:
                    data = await response.json()
                    flat = []
                    if isinstance(data, list):
                        flat = data
                    elif isinstance(data, dict):
                        for key in ['items', 'data', 'hits', 'results']:
                            if key in data:
                                flat = data[key] if isinstance(data[key], list) else []
                                break
                    api_data.extend(flat)
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=30000, wait_until='networkidle')
        await page.wait_for_timeout(5000)
        # Scroll
        for _ in range(10):
            await page.keyboard.press('End')
            await page.wait_for_timeout(1000)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('exhibitorName') or item.get('companyName') or ''
                country = item.get('country') or item.get('countryCode') or ''
                website = item.get('website') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('.m-search-result, .search-result, li.exhibitor, .exhibitor-result'):
                name_el = item.select_one('h2, h3, strong, .name')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] HANNOVER MESSE: {e}")
    return results

async def scrape_nuernbergmesse_api(fair, context):
    """NürnbergMesse — intercept paginated API calls (?pageNumber=X)."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            ct = response.headers.get('content-type', '')
            if 'json' in ct and any(x in response.url for x in ['exhibitor', 'marketplace', 'catalog']):
                try:
                    data = await response.json()
                    flat = []
                    if isinstance(data, list):
                        flat = data
                    elif isinstance(data, dict):
                        for key in ['items', 'data', 'results', 'exhibitors', 'hits']:
                            if key in data and isinstance(data[key], list):
                                flat = data[key]
                                break
                    api_data.extend(flat)
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=30000, wait_until='networkidle')
        await page.wait_for_timeout(5000)
        for _ in range(10):
            await page.keyboard.press('End')
            await page.wait_for_timeout(1000)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('exhibitorName') or item.get('companyName') or ''
                country = item.get('country') or item.get('countryCode') or ''
                website = item.get('website') or item.get('url') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('[class*="exhibitor"], [class*="company"]'):
                name_el = item.select_one('h2, h3, strong')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] NürnbergMesse {fair['naam']}: {e}")
    return results

async def scrape_mesago(fair, context):
    """Mesago (Messe Frankfurt) SPS/Formnext — intercept search API."""
    return await scrape_messe_frankfurt(fair, context)

async def scrape_koelnmesse_xporience(fair, context):
    """Koelnmesse Xporience platform (ORGATEC, THE TIRE COLOGNE) — load and scroll."""
    results = []
    try:
        html = await get_page_html(context, fair['url'], wait_for='[class*="exhibitor"]')
        soup = BeautifulSoup(html, 'lxml')
        for item in soup.select('[class*="exhibitor"], .c-exhibitor, .m-exhibitor, li.exhibitor'):
            name_el = item.select_one('h2, h3, strong, .name, .title')
            name = clean(name_el.get_text()) if name_el else ''
            country_el = item.select_one('.country, [data-country]')
            country = clean(country_el.get_text()) if country_el else ''
            website_el = item.select_one('a[href*="http"]')
            website = extract_domain(website_el['href']) if website_el and website_el.get('href') else ''
            if name and 3 < len(name) < 120:
                results.append({"bedrijfsnaam": name, "website": website, "land": country})
    except Exception as e:
        print(f"  [!] Koelnmesse Xporience {fair['naam']}: {e}")
    return results

async def scrape_filtech_api(fair, context):
    """FILTECH — Vue.js app, intercept XHR data."""
    results = []
    api_data = []
    try:
        page = await context.new_page()
        async def handle_response(response):
            ct = response.headers.get('content-type', '')
            if 'json' in ct:
                try:
                    data = await response.json()
                    if isinstance(data, list) and data and isinstance(data[0], dict):
                        api_data.extend(data)
                    elif isinstance(data, dict):
                        for key in ['exhibitors', 'companies', 'data', 'items']:
                            if key in data:
                                api_data.extend(data[key] if isinstance(data[key], list) else [])
                except:
                    pass
        page.on('response', handle_response)
        await page.goto(fair['url'], timeout=25000, wait_until='networkidle')
        await page.wait_for_timeout(4000)
        await page.close()

        if api_data:
            for item in api_data:
                name = item.get('name') or item.get('company') or item.get('exhibitor') or ''
                country = item.get('country') or item.get('countryCode') or ''
                website = item.get('website') or item.get('url') or ''
                if name:
                    results.append({"bedrijfsnaam": clean(name), "website": extract_domain(website), "land": country})
        else:
            html = await get_page_html(context, fair['url'])
            soup = BeautifulSoup(html, 'lxml')
            for item in soup.select('.exhibitor, [class*="exhibitor"]'):
                name = clean(item.get_text())
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] FILTECH: {e}")
    return results

async def scrape_js_infinite_scroll(fair, context):
    """Sites with infinite scroll — scroll repeatedly to load all items."""
    results = []
    try:
        page = await context.new_page()
        await page.goto(fair['url'], timeout=25000, wait_until='domcontentloaded')
        await page.wait_for_timeout(3000)
        prev_count = 0
        for _ in range(20):
            await page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
            await page.wait_for_timeout(2000)
            count = await page.evaluate('document.querySelectorAll("[class*=exhibitor], [class*=company]").length')
            if count == prev_count:
                break
            prev_count = count
        html = await page.content()
        await page.close()

        soup = BeautifulSoup(html, 'lxml')
        for item in soup.select('[class*="exhibitor"], [class*="company"]'):
            name_el = item.select_one('h2, h3, strong, .name, .title')
            name = clean(name_el.get_text()) if name_el else ''
            if name and 3 < len(name) < 120:
                results.append({"bedrijfsnaam": name, "website": "", "land": ""})
    except Exception as e:
        print(f"  [!] Infinite scroll {fair['naam']}: {e}")
    return results

async def scrape_js_pagination(fair, context):
    """Sites with ?page=N pagination in URL."""
    results = []
    base = fair['url'].split('?')[0]
    param = fair.get('page_param', 'page')
    try:
        for page_num in range(1, 30):
            url = f"{base}?{param}={page_num}"
            html = await get_page_html(context, url)
            soup = BeautifulSoup(html, 'lxml')
            items = soup.select('[class*="exhibitor"], [class*="company"], article, li.item')
            if not items:
                break
            count = 0
            for item in items:
                name_el = item.select_one('h2, h3, strong, .name')
                name = clean(name_el.get_text()) if name_el else ''
                if name and 3 < len(name) < 120:
                    results.append({"bedrijfsnaam": name, "website": "", "land": ""})
                    count += 1
            if count == 0:
                break
            delay()
    except Exception as e:
        print(f"  [!] JS pagination {fair['naam']}: {e}")
    return results

# ── Checkpoint / cache ─────────────────────────────────────────────────────────
def load_checkpoint():
    if CHECKPOINT_FILE.exists():
        return json.loads(CHECKPOINT_FILE.read_text())
    return {}

def save_checkpoint(done: dict):
    CHECKPOINT_FILE.write_text(json.dumps(done, ensure_ascii=False, indent=2))

# ── Excel export ───────────────────────────────────────────────────────────────
def write_excel(all_rows, filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Exposanten"

    # Styling
    header_fill = PatternFill("solid", fgColor="6366F1")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    header_align = Alignment(horizontal="center", vertical="center")

    headers = ["Bedrijfsnaam", "Beurs", "Land beurs", "Bedrijf land", "Website", "Platform", "Methode"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    for row_data in all_rows:
        ws.append([
            row_data.get("bedrijfsnaam", ""),
            row_data.get("beurs", ""),
            row_data.get("beurs_land", ""),
            row_data.get("land", ""),
            row_data.get("website", ""),
            row_data.get("platform", ""),
            row_data.get("methode", ""),
        ])

    # Column widths
    col_widths = [40, 30, 12, 15, 35, 22, 12]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    # Summary sheet
    ws2 = wb.create_sheet("Samenvatting")
    ws2.append(["Beurs", "Land", "Aantal exposanten", "Platform", "Methode"])
    from collections import Counter
    counts = Counter((r['beurs'], r['beurs_land'], r['platform'], r['methode']) for r in all_rows)
    for (beurs, land, platform, methode), count in sorted(counts.items(), key=lambda x: -x[1]):
        ws2.append([beurs, land, count, platform, methode])

    wb.save(filename)
    print(f"\n✅ XLSX opgeslagen: {filename} ({len(all_rows):,} rijen, {len(counts)} beurzen)")

# ── Main orchestrator ──────────────────────────────────────────────────────────
SESSION_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'nl-NL,nl;q=0.9,en;q=0.8',
    'Referer': 'https://www.google.com/',
}

HTML_SCRAPERS = {
    "scrape_generic_list":   scrape_generic_list,
    "scrape_fhi":            scrape_fhi,
    "scrape_fedecom":        scrape_fedecom,
    "scrape_koelnmesse":     scrape_koelnmesse,
    "scrape_ivt":            scrape_ivt,
    "scrape_deutschemesse":  scrape_deutschemesse,
    "scrape_messe_stuttgart":scrape_messe_stuttgart,
    "scrape_easyfairs_html": scrape_easyfairs_html,
}

JS_SCRAPERS = {
    "scrape_js_generic":         scrape_js_generic,
    "scrape_easyfairs_js":       scrape_easyfairs_js,
    "scrape_jaarbeurs":          scrape_jaarbeurs,
    "scrape_messe_duesseldorf":  scrape_messe_duesseldorf,
    "scrape_messe_frankfurt":    scrape_messe_frankfurt,
    "scrape_messe_muenchen":     scrape_messe_muenchen,
    "scrape_hamburg_messe":      scrape_hamburg_messe,
    "scrape_hannovermesse":      scrape_hannovermesse,
    "scrape_nuernbergmesse_api": scrape_nuernbergmesse_api,
    "scrape_mesago":             scrape_mesago,
    "scrape_koelnmesse_xporience": scrape_koelnmesse_xporience,
    "scrape_filtech_api":        scrape_filtech_api,
    "scrape_js_infinite_scroll": scrape_js_infinite_scroll,
    "scrape_js_pagination":      scrape_js_pagination,
}

async def run(args):
    checkpoint = load_checkpoint() if args.resume else {}
    all_rows   = []

    # Filter beurzen
    fairs = FAIRS
    if args.fair:
        fairs = [f for f in fairs if args.fair.lower() in f['naam'].lower()]
    if args.method:
        methode_map = {"html": "HTML", "js": "JS"}
        fairs = [f for f in fairs if f['methode'] == methode_map.get(args.method.lower(), args.method.upper())]

    print(f"\n🚀 Starten met {len(fairs)} beurzen (HTML: {sum(1 for f in fairs if f['methode']=='HTML')}, JS: {sum(1 for f in fairs if f['methode']=='JS')})")
    print(f"📁 Output: {EXCEL_FILE}\n")

    # HTML scrapers (geen browser nodig)
    html_fairs = [f for f in fairs if f['methode'] == 'HTML']
    if html_fairs:
        print(f"── HTML Scrapers ({len(html_fairs)} beurzen) ──────────────────")
        for fair in tqdm(html_fairs, desc="HTML"):
            if fair['naam'] in checkpoint:
                rows = checkpoint[fair['naam']]
            else:
                fn = HTML_SCRAPERS.get(fair['scraper'])
                if fn:
                    rows = await fn(fair, SESSION_HEADERS)
                    checkpoint[fair['naam']] = rows
                    save_checkpoint(checkpoint)
                else:
                    rows = []
            for r in rows:
                r.update({"beurs": fair['naam'], "beurs_land": fair['land'], "platform": fair['platform'], "methode": "HTML"})
            all_rows.extend(rows)
            if rows:
                tqdm.write(f"  ✓ {fair['naam']}: {len(rows)} exposanten")
            delay(0.5, 1.5)

    # JS scrapers (Playwright vereist)
    js_fairs = [f for f in fairs if f['methode'] == 'JS']
    if js_fairs:
        print(f"\n── JS Scrapers ({len(js_fairs)} beurzen, Playwright) ──────────")
        try:
            async with async_playwright() as p:
                browser, ctx = await new_browser(p)
                for fair in tqdm(js_fairs, desc="JS"):
                    if fair['naam'] in checkpoint:
                        rows = checkpoint[fair['naam']]
                    else:
                        fn = JS_SCRAPERS.get(fair['scraper'])
                        if fn:
                            try:
                                rows = await fn(fair, ctx)
                            except Exception as e:
                                print(f"  [!] {fair['naam']}: {e}")
                                rows = []
                            checkpoint[fair['naam']] = rows
                            save_checkpoint(checkpoint)
                        else:
                            rows = []
                    for r in rows:
                        r.update({"beurs": fair['naam'], "beurs_land": fair['land'], "platform": fair['platform'], "methode": "JS"})
                    all_rows.extend(rows)
                    if rows:
                        tqdm.write(f"  ✓ {fair['naam']}: {len(rows)} exposanten")
                    delay(2, 4)
                await browser.close()
        except Exception as e:
            print(f"\n[ERROR] Playwright: {e}")
            print("→ Zorg dat Playwright geïnstalleerd is: pip install playwright && playwright install chromium")

    # Schrijf XLSX
    if all_rows:
        write_excel(all_rows, EXCEL_FILE)
    else:
        print("\n⚠️  Geen data verzameld.")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Exposanten scraper voor 172 vakbeurzen")
    parser.add_argument("--fair",    help="Filter op beursnaam (bevat tekst)")
    parser.add_argument("--method",  help="Filter op methode: html of js")
    parser.add_argument("--resume",  action="store_true", help="Hervat vanuit checkpoint")
    parser.add_argument("--workers", type=int, default=1, help="Parallelle workers (experimenteel)")
    args = parser.parse_args()
    asyncio.run(run(args))
