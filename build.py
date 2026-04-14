#!/usr/bin/env python3
"""Reads NJ_FQHC_Complete_Directory.xlsx and generates a self-contained index.html."""

import json
import re
from pathlib import Path
from urllib.parse import quote

import openpyxl

XLSX = Path(__file__).parent / "NJ_FQHC_Complete_Directory.xlsx"
OUT = Path(__file__).parent / "index.html"

VALID_COUNTIES = {
    "Atlantic", "Bergen", "Burlington", "Camden", "Cape May",
    "Cumberland", "Essex", "Gloucester", "Hudson", "Hunterdon",
    "Mercer", "Middlesex", "Monmouth", "Morris", "Ocean",
    "Passaic", "Salem", "Somerset", "Sussex", "Union", "Warren",
}


def read_sites(wb):
    ws = wb["FQHC Sites by County"]
    sites = []
    counties_ordered = []
    current_county = None
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row, values_only=True):
        vals = list(row)
        cell_a = vals[0]
        # County header row: text in col A, nothing in cols B-H
        if isinstance(cell_a, str) and not vals[1]:
            name = cell_a.replace(" County", "").strip()
            if name in VALID_COUNTIES:
                current_county = name
                counties_ordered.append(name)
            continue
        # Data row: numeric id in col A
        if isinstance(cell_a, (int, float)) and vals[1]:
            sites.append({
                "id": int(cell_a),
                "name": str(vals[1] or ""),
                "org": str(vals[2] or ""),
                "address": str(vals[3] or ""),
                "phone": str(vals[4] or ""),
                "website": str(vals[5] or ""),
                "type": str(vals[6] or ""),
                "services": str(vals[7] or ""),
                "county": current_county or "",
            })
    return sites, counties_ordered


def read_orgs(wb):
    ws = wb["Parent Organizations"]
    orgs = []
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row, values_only=True):
        vals = list(row)
        if isinstance(vals[0], (int, float)) and vals[1]:
            orgs.append({
                "id": int(vals[0]),
                "name": str(vals[1] or ""),
                "ceo": str(vals[2] or ""),
                "address": str(vals[3] or ""),
                "phone": str(vals[4] or ""),
                "website": str(vals[5] or ""),
            })
    return orgs


def read_summary(wb):
    ws = wb["County Summary"]
    rows = []
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row, values_only=True):
        vals = list(row)
        if not vals[0] or vals[0] == "TOTAL":
            continue
        # Skip formula cells — compute totals in JS
        if any(isinstance(v, str) and v.startswith("=") for v in vals):
            continue
        rows.append({
            "county": str(vals[0]),
            "main": int(vals[1] or 0),
            "satellite": int(vals[2] or 0),
            "school": int(vals[3] or 0),
            "mobile": int(vals[4] or 0),
            "total": int(vals[5] or 0),
        })
    return rows


def build_html(sites, counties, orgs, summary):
    site_types = sorted({s["type"] for s in sites if s["type"]})
    data_js = (
        f"const SITES={json.dumps(sites, ensure_ascii=False)};\n"
        f"const COUNTIES={json.dumps(counties, ensure_ascii=False)};\n"
        f"const SITE_TYPES={json.dumps(site_types, ensure_ascii=False)};\n"
        f"const ORGS={json.dumps(orgs, ensure_ascii=False)};\n"
        f"const SUMMARY={json.dumps(summary, ensure_ascii=False)};\n"
    ).replace("</", "<\\/")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>NJ FQHC Directory</title>
<style>
*, *::before, *::after {{ box-sizing: border-box; }}
:root {{
  --primary: #1a5276;
  --accent: #2e86c1;
  --bg: #f4f6f8;
  --card: #fff;
  --shadow: 0 1px 3px rgba(0,0,0,.12);
  --radius: 8px;
  --badge-main: #27ae60;
  --badge-satellite: #2e86c1;
  --badge-school: #8e44ad;
  --badge-mobile: #e67e22;
}}
body {{
  margin: 0;
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
  background: var(--bg);
  color: #222;
  line-height: 1.5;
}}
header {{
  background: var(--primary);
  color: #fff;
  padding: 24px 20px 18px;
  text-align: center;
}}
header h1 {{
  margin: 0 0 4px;
  font-size: 1.5rem;
  font-weight: 700;
}}
header p {{
  margin: 0;
  font-size: .8rem;
  opacity: .85;
}}
nav {{
  display: flex;
  justify-content: center;
  gap: 0;
  background: #fff;
  border-bottom: 2px solid #e0e0e0;
  position: sticky;
  top: 0;
  z-index: 10;
}}
nav button {{
  background: none;
  border: none;
  padding: 12px 20px;
  font-size: .95rem;
  cursor: pointer;
  color: #555;
  border-bottom: 3px solid transparent;
  font-weight: 500;
  transition: color .15s, border-color .15s;
}}
nav button:hover {{ color: var(--accent); }}
nav button.active {{
  color: var(--primary);
  border-bottom-color: var(--primary);
  font-weight: 600;
}}
.container {{ max-width: 1100px; margin: 0 auto; padding: 16px; }}

/* Filters */
.filters {{
  display: flex;
  gap: 10px;
  flex-wrap: wrap;
  margin-bottom: 12px;
}}
.filters input, .filters select {{
  padding: 10px 14px;
  border: 1px solid #ccc;
  border-radius: var(--radius);
  font-size: .9rem;
  background: #fff;
}}
.filters input {{
  flex: 1 1 250px;
  min-width: 0;
}}
.filters select {{
  flex: 0 0 auto;
  min-width: 150px;
}}
.results-count {{
  font-size: .85rem;
  color: #666;
  margin-bottom: 12px;
}}

/* Cards grid */
.cards {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(340px, 1fr));
  gap: 14px;
}}
.card {{
  background: var(--card);
  border-radius: var(--radius);
  box-shadow: var(--shadow);
  padding: 16px;
  display: flex;
  flex-direction: column;
  gap: 6px;
}}
.card-header {{
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
  gap: 8px;
}}
.card h3 {{
  margin: 0;
  font-size: 1rem;
  color: var(--primary);
  line-height: 1.3;
}}
.badge {{
  display: inline-block;
  font-size: .7rem;
  font-weight: 600;
  padding: 2px 8px;
  border-radius: 12px;
  color: #fff;
  white-space: nowrap;
  flex-shrink: 0;
}}
.badge-main {{ background: var(--badge-main); }}
.badge-satellite {{ background: var(--badge-satellite); }}
.badge-school {{ background: var(--badge-school); }}
.badge-mobile {{ background: var(--badge-mobile); }}
.card .org {{
  font-size: .85rem;
  color: #555;
  font-weight: 500;
}}
.card .meta {{
  font-size: .82rem;
  color: #444;
}}
.card .meta a {{
  color: var(--accent);
  text-decoration: none;
}}
.card .meta a:hover {{ text-decoration: underline; }}
.card .services {{
  font-size: .8rem;
  color: #666;
  margin-top: 2px;
  padding-top: 6px;
  border-top: 1px solid #eee;
}}
.county-divider {{
  grid-column: 1 / -1;
  font-size: 1.1rem;
  font-weight: 700;
  color: var(--primary);
  padding: 10px 0 2px;
  border-bottom: 2px solid var(--primary);
  margin-top: 6px;
}}

/* Tables */
.table-wrap {{
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
}}
table {{
  width: 100%;
  border-collapse: collapse;
  font-size: .88rem;
  background: #fff;
  border-radius: var(--radius);
  overflow: hidden;
  box-shadow: var(--shadow);
}}
th, td {{
  padding: 10px 14px;
  text-align: left;
  border-bottom: 1px solid #eee;
}}
th {{
  background: var(--primary);
  color: #fff;
  font-weight: 600;
  position: sticky;
  top: 0;
}}
tr:hover td {{ background: #f9fbfd; }}
td a {{ color: var(--accent); text-decoration: none; }}
td a:hover {{ text-decoration: underline; }}
tfoot td {{
  font-weight: 700;
  background: #eaf2f8;
  border-top: 2px solid var(--primary);
}}

.tab-section {{ display: none; }}
.tab-section.active {{ display: block; }}

footer {{
  text-align: center;
  padding: 20px;
  font-size: .75rem;
  color: #888;
}}

.no-results {{
  text-align: center;
  padding: 40px 20px;
  color: #888;
  font-size: 1rem;
}}

@media (max-width: 768px) {{
  header h1 {{ font-size: 1.2rem; }}
  nav button {{ padding: 10px 12px; font-size: .85rem; }}
  .filters input, .filters select {{ flex: 1 1 100%; }}
  .cards {{ grid-template-columns: 1fr; }}
  th, td {{ padding: 8px 10px; font-size: .82rem; }}
}}
</style>
</head>
<body>

<header>
  <h1>New Jersey FQHC Directory</h1>
  <p>Federally Qualified Health Centers &mdash; All Sites, Parent Organizations &amp; County Summary</p>
</header>

<nav>
  <button class="active" data-tab="sites">Sites Directory</button>
  <button data-tab="orgs">Parent Organizations</button>
  <button data-tab="summary">County Summary</button>
</nav>

<div class="container">

  <!-- SITES TAB -->
  <section id="sites" class="tab-section active">
    <div class="filters">
      <input type="text" id="search" placeholder="Search name, organization, address, or services\u2026">
      <select id="county-filter"><option value="">All Counties</option></select>
      <select id="type-filter"><option value="">All Site Types</option></select>
    </div>
    <div class="results-count" id="results-count"></div>
    <div class="cards" id="sites-list"></div>
  </section>

  <!-- ORGS TAB -->
  <section id="orgs" class="tab-section">
    <div class="table-wrap">
      <table id="orgs-table">
        <thead>
          <tr><th>#</th><th>Organization</th><th>CEO / Executive Director</th><th>Address</th><th>Phone</th><th>Website</th></tr>
        </thead>
        <tbody></tbody>
      </table>
    </div>
  </section>

  <!-- SUMMARY TAB -->
  <section id="summary" class="tab-section">
    <div class="table-wrap">
      <table id="summary-table">
        <thead>
          <tr><th>County</th><th>Main Sites</th><th>Satellites</th><th>School-Based</th><th>Mobile</th><th>Total</th></tr>
        </thead>
        <tbody></tbody>
        <tfoot><tr></tr></tfoot>
      </table>
    </div>
  </section>

</div>

<footer>
  Sources: NJ Dept. of Health (Aug 2025), HRSA, NJPCA, EndMedDebtNJ. Updated April 2026.
</footer>

<script>
{data_js}

// esc() sanitizes text for safe HTML insertion using the browser's own
// textContent -> innerHTML encoding.  This is a standard, XSS-safe pattern
// for rendering trusted application data (sourced from a local spreadsheet,
// not from arbitrary user input).
function esc(s) {{
  var d = document.createElement("div");
  d.textContent = s;
  return d.innerHTML;
}}

function phoneHref(p) {{
  var base = p.split(/\\s*x/i)[0];
  var digits = base.replace(/\\D/g, "");
  if (digits.length === 10) digits = "1" + digits;
  return "tel:+" + digits;
}}

function mapsHref(addr) {{
  return "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(addr);
}}

function websiteHref(w) {{
  if (!w) return "";
  if (!/^https?:\\/\\//i.test(w)) return "https://" + w;
  return w;
}}

function badgeClass(t) {{
  if (t === "Main Site") return "badge-main";
  if (t === "Satellite") return "badge-satellite";
  if (t === "School-Based") return "badge-school";
  if (t === "Mobile") return "badge-mobile";
  return "";
}}

/* Tabs */
document.querySelectorAll("nav button").forEach(function(btn) {{
  btn.addEventListener("click", function() {{
    document.querySelectorAll("nav button").forEach(function(b) {{ b.classList.remove("active"); }});
    document.querySelectorAll(".tab-section").forEach(function(s) {{ s.classList.remove("active"); }});
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab).classList.add("active");
  }});
}});

/* Populate filter dropdowns */
var countySelect = document.getElementById("county-filter");
COUNTIES.forEach(function(c) {{
  var o = document.createElement("option");
  o.value = c;
  o.textContent = c + " County";
  countySelect.appendChild(o);
}});
var typeSelect = document.getElementById("type-filter");
SITE_TYPES.forEach(function(t) {{
  var o = document.createElement("option");
  o.value = t;
  o.textContent = t;
  typeSelect.appendChild(o);
}});

/* Render sites */
var searchInput = document.getElementById("search");
var sitesList = document.getElementById("sites-list");
var resultsCount = document.getElementById("results-count");

function renderSites() {{
  var term = searchInput.value.toLowerCase().trim();
  var county = countySelect.value;
  var stype = typeSelect.value;

  var filtered = SITES.filter(function(s) {{
    if (county && s.county !== county) return false;
    if (stype && s.type !== stype) return false;
    if (term) {{
      var haystack = (s.name + " " + s.org + " " + s.address + " " + s.services).toLowerCase();
      if (haystack.indexOf(term) === -1) return false;
    }}
    return true;
  }});

  resultsCount.textContent = "Showing " + filtered.length + " of " + SITES.length + " sites";

  if (filtered.length === 0) {{
    sitesList.textContent = "";
    var msg = document.createElement("div");
    msg.className = "no-results";
    msg.textContent = "No sites match your search.";
    sitesList.appendChild(msg);
    return;
  }}

  // Build DOM nodes for safe rendering
  var frag = document.createDocumentFragment();
  var lastCounty = "";
  filtered.forEach(function(s) {{
    if (s.county !== lastCounty) {{
      lastCounty = s.county;
      var divider = document.createElement("div");
      divider.className = "county-divider";
      divider.textContent = s.county + " County";
      frag.appendChild(divider);
    }}

    var card = document.createElement("div");
    card.className = "card";

    // Header row: name + badge
    var hdr = document.createElement("div");
    hdr.className = "card-header";
    var h3 = document.createElement("h3");
    h3.textContent = s.name;
    var badge = document.createElement("span");
    badge.className = "badge " + badgeClass(s.type);
    badge.textContent = s.type;
    hdr.appendChild(h3);
    hdr.appendChild(badge);
    card.appendChild(hdr);

    // Org
    var org = document.createElement("div");
    org.className = "org";
    org.textContent = s.org;
    card.appendChild(org);

    // Address
    var addrDiv = document.createElement("div");
    addrDiv.className = "meta";
    addrDiv.appendChild(document.createTextNode("\\uD83D\\uDCCD "));
    var addrLink = document.createElement("a");
    addrLink.href = mapsHref(s.address);
    addrLink.target = "_blank";
    addrLink.rel = "noopener";
    addrLink.textContent = s.address;
    addrDiv.appendChild(addrLink);
    card.appendChild(addrDiv);

    // Phone
    var phoneDiv = document.createElement("div");
    phoneDiv.className = "meta";
    phoneDiv.appendChild(document.createTextNode("\\uD83D\\uDCDE "));
    var phoneLink = document.createElement("a");
    phoneLink.href = phoneHref(s.phone);
    phoneLink.textContent = s.phone;
    phoneDiv.appendChild(phoneLink);
    card.appendChild(phoneDiv);

    // Website
    if (s.website) {{
      var webDiv = document.createElement("div");
      webDiv.className = "meta";
      webDiv.appendChild(document.createTextNode("\\uD83C\\uDF10 "));
      var webLink = document.createElement("a");
      webLink.href = websiteHref(s.website);
      webLink.target = "_blank";
      webLink.rel = "noopener";
      webLink.textContent = s.website;
      webDiv.appendChild(webLink);
      card.appendChild(webDiv);
    }}

    // Services
    if (s.services) {{
      var svcDiv = document.createElement("div");
      svcDiv.className = "services";
      svcDiv.textContent = s.services;
      card.appendChild(svcDiv);
    }}

    frag.appendChild(card);
  }});

  sitesList.textContent = "";
  sitesList.appendChild(frag);
}}

var debounceTimer;
searchInput.addEventListener("input", function() {{
  clearTimeout(debounceTimer);
  debounceTimer = setTimeout(renderSites, 150);
}});
countySelect.addEventListener("change", renderSites);
typeSelect.addEventListener("change", renderSites);

renderSites();

/* Render orgs table */
(function() {{
  var tbody = document.querySelector("#orgs-table tbody");
  var frag = document.createDocumentFragment();
  ORGS.forEach(function(o) {{
    var tr = document.createElement("tr");

    var td1 = document.createElement("td");
    td1.textContent = o.id;
    tr.appendChild(td1);

    var td2 = document.createElement("td");
    td2.textContent = o.name;
    tr.appendChild(td2);

    var td3 = document.createElement("td");
    td3.textContent = o.ceo;
    tr.appendChild(td3);

    var td4 = document.createElement("td");
    var a4 = document.createElement("a");
    a4.href = mapsHref(o.address);
    a4.target = "_blank";
    a4.rel = "noopener";
    a4.textContent = o.address;
    td4.appendChild(a4);
    tr.appendChild(td4);

    var td5 = document.createElement("td");
    var a5 = document.createElement("a");
    a5.href = phoneHref(o.phone);
    a5.textContent = o.phone;
    td5.appendChild(a5);
    tr.appendChild(td5);

    var td6 = document.createElement("td");
    if (o.website) {{
      var a6 = document.createElement("a");
      a6.href = websiteHref(o.website);
      a6.target = "_blank";
      a6.rel = "noopener";
      a6.textContent = o.website;
      td6.appendChild(a6);
    }}
    tr.appendChild(td6);

    frag.appendChild(tr);
  }});
  tbody.appendChild(frag);
}})();

/* Render summary table */
(function() {{
  var tbody = document.querySelector("#summary-table tbody");
  var tfoot = document.querySelector("#summary-table tfoot tr");
  var frag = document.createDocumentFragment();
  var totals = {{ main: 0, satellite: 0, school: 0, mobile: 0, total: 0 }};
  SUMMARY.forEach(function(r) {{
    var tr = document.createElement("tr");
    var fields = [r.county, r.main, r.satellite, r.school, r.mobile, r.total];
    fields.forEach(function(v) {{
      var td = document.createElement("td");
      td.textContent = v;
      tr.appendChild(td);
    }});
    frag.appendChild(tr);
    totals.main += r.main;
    totals.satellite += r.satellite;
    totals.school += r.school;
    totals.mobile += r.mobile;
    totals.total += r.total;
  }});
  tbody.appendChild(frag);

  var footFrag = document.createDocumentFragment();
  ["Total", totals.main, totals.satellite, totals.school, totals.mobile, totals.total].forEach(function(v) {{
    var td = document.createElement("td");
    td.textContent = v;
    footFrag.appendChild(td);
  }});
  tfoot.appendChild(footFrag);
}})();
</script>
</body>
</html>"""


def main():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    sites, counties = read_sites(wb)
    orgs = read_orgs(wb)
    summary = read_summary(wb)
    html = build_html(sites, counties, orgs, summary)
    OUT.write_text(html, encoding="utf-8")
    print(f"Generated {OUT} — {len(sites)} sites, {len(orgs)} orgs, {len(summary)} counties")


if __name__ == "__main__":
    main()
