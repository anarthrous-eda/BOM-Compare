import os
import openpyxl
from datetime import datetime

# Diagnostic output is silent by default and enabled with -v/--verbose so that
# (potentially confidential) BOM contents aren't dumped to the console.
VERBOSE = False


def vlog(*args, **kwargs):
    """Print only when verbose mode is enabled (-v/--verbose)."""
    if VERBOSE:
        print(*args, **kwargs)


def read_bom_from_excel(filepath):
    """Read BOM data from Excel file starting from row 9."""
    vlog(f"\n=== Reading file: {filepath} ===")
    wb = openpyxl.load_workbook(filepath)

    # Find header row and map column names to indices
    PART_NAME_ALIASES = {'partname', 'name', 'part name', 'part number', 'mpn'}
    COL_ALIASES = {
        'designator': {'designator', 'reference', 'ref'},
        'partName':   PART_NAME_ALIASES,
        'description':{'description', 'desc'},
        'quantity':   {'quantity', 'qty', 'q'},
        'manufacturer':{'manufacturer', 'mfr', 'mfg'},
    }

    def find_headers(sheet):
        """Scan the first 20 rows of a sheet for a BOM header row.

        Returns (header_row_idx, col_map) on success, or (None, {}) if this
        sheet has no row containing a part-name column.
        """
        col_map = {}  # field -> column index
        for i, row in enumerate(sheet.iter_rows(min_row=1, max_row=20, values_only=True), start=1):
            vlog(f"Row {i}: {row}")
            if row is None:
                continue
            row_lower = [str(c).strip().lower() if c is not None else '' for c in row]
            # Check if this row contains any part-name alias
            if any(cell in PART_NAME_ALIASES for cell in row_lower):
                for field, aliases in COL_ALIASES.items():
                    for j, cell in enumerate(row_lower):
                        if cell in aliases:
                            col_map[field] = j
                            break
                if 'partName' in col_map:
                    vlog(f"  -> Found header row at row {i}, col_map: {col_map}")
                    return i, col_map
        return None, {}

    # Try the active sheet first, then the remaining sheets in workbook order.
    sheets = [wb.active] + [s for s in wb.worksheets if s is not wb.active]

    sheet = None
    header_row_idx = None
    col_map = {}
    for candidate in sheets:
        vlog(f"\nSheet name: {candidate.title}")
        vlog(f"Max row: {candidate.max_row}")
        vlog(f"Max column: {candidate.max_column}")
        vlog("Searching for header row:")
        header_row_idx, col_map = find_headers(candidate)
        if header_row_idx is not None:
            sheet = candidate
            break
        vlog(f"  -> No header row found in '{candidate.title}', trying next sheet.")

    if sheet is None or header_row_idx is None or 'partName' not in col_map:
        raise ValueError("Could not find a header row with a part name column (expected 'partName', 'Name', 'Part Name', etc.) in any worksheet")

    data_start = header_row_idx + 1
    part_col = col_map['partName']

    items = []
    row_count = 0
    for row_idx, row in enumerate(sheet.iter_rows(min_row=data_start, values_only=True), start=data_start):
        row_count += 1
        part_val = row[part_col] if part_col < len(row) else None
        if part_val is not None and str(part_val).strip():
            def get(field):
                idx = col_map.get(field)
                if idx is None or idx >= len(row):
                    return None
                return row[idx]

            qty_raw = get('quantity')
            item = {
                'designator': get('designator') or '',
                'partName': get('partName') or '',
                'description': get('description') or '',
                'quantity': int(qty_raw) if qty_raw is not None else 0,
                'manufacturer': get('manufacturer') or '',
            }
            items.append(item)
            if len(items) <= 3:
                vlog(f"Row {row_idx}: Added item - {item['partName']} (Qty: {item['quantity']})")
    
    vlog(f"\nTotal rows scanned: {row_count}")
    vlog(f"Total items extracted: {len(items)}")
    if items:
        vlog(f"First item: {items[0]['partName']} (Qty: {items[0]['quantity']})")
        vlog(f"Last item: {items[-1]['partName']} (Qty: {items[-1]['quantity']})")
    
    return items

def compare_boms(quote_items, current_items):
    """Compare two BOM lists and identify changes."""
    vlog(f"\n=== Comparing BOMs ===")
    vlog(f"Quote items: {len(quote_items)}")
    vlog(f"Current items: {len(current_items)}")

    quote_map = {item['partName']: item for item in quote_items}
    current_map = {item['partName']: item for item in current_items}

    vlog(f"Quote unique parts: {len(quote_map)}")
    vlog(f"Current unique parts: {len(current_map)}")

    # Debug: show some part names
    vlog(f"\nFirst 5 quote part names:")
    for i, part_name in enumerate(list(quote_map.keys())[:5]):
        vlog(f"  {i+1}. '{part_name}'")

    vlog(f"\nFirst 5 current part names:")
    for i, part_name in enumerate(list(current_map.keys())[:5]):
        vlog(f"  {i+1}. '{part_name}'")

    changes = []
    total_qty_change = 0  # Track total quantity change across all parts
    total_qty_positive = 0  # Track total positive quantity changes
    total_qty_negative = 0  # Track total negative quantity changes

    # Find removed items
    removed_count = 0
    for part_name, quote_item in quote_map.items():
        if part_name not in current_map:
            removed_count += 1
            qty_change = -quote_item['quantity']
            total_qty_change += qty_change
            total_qty_negative += abs(qty_change)
            change = {
                'partName': part_name,
                'manufacturer': quote_item['manufacturer'],
                'description': quote_item['description'],
                'changeType': 'REMOVED',
                'quoteQuantity': quote_item['quantity'],
                'currentQuantity': 0,
                'quantityChange': qty_change,
                'designator': quote_item['designator'],
                'quoteDesignator': quote_item['designator'],
                'currentDesignator': ''
            }
            changes.append(change)
            if removed_count <= 3:
                vlog(f"\nREMOVED: {part_name} (Qty: {quote_item['quantity']})")

    vlog(f"\nTotal removed: {removed_count}")
    
    # Find added items
    added_count = 0
    for part_name, current_item in current_map.items():
        if part_name not in quote_map:
            added_count += 1
            qty_change = current_item['quantity']
            total_qty_change += qty_change
            total_qty_positive += qty_change
            change = {
                'partName': part_name,
                'manufacturer': current_item['manufacturer'],
                'description': current_item['description'],
                'changeType': 'ADDED',
                'quoteQuantity': 0,
                'currentQuantity': current_item['quantity'],
                'quantityChange': qty_change,
                'designator': current_item['designator'],
                'quoteDesignator': '',
                'currentDesignator': current_item['designator']
            }
            changes.append(change)
            if added_count <= 3:
                vlog(f"\nADDED: {part_name} (Qty: {current_item['quantity']})")

    vlog(f"Total added: {added_count}")
    
    # Find quantity changes and designator changes
    qty_changed_count = 0
    designator_changed_count = 0
    for part_name, current_item in current_map.items():
        if part_name in quote_map:
            quote_item = quote_map[part_name]
            
            # Normalize designators for comparison (strip whitespace, sort)
            quote_des = set(d.strip() for d in str(quote_item['designator']).split(',') if d.strip())
            current_des = set(d.strip() for d in str(current_item['designator']).split(',') if d.strip())
            
            quantity_changed = quote_item['quantity'] != current_item['quantity']
            designator_changed = quote_des != current_des
            
            if quantity_changed:
                qty_changed_count += 1

                # Check if designators also changed for quantity changes
                added_des_qty = current_des - quote_des
                removed_des_qty = quote_des - current_des

                # Calculate total designator changes
                total_des_changes = len(added_des_qty) + len(removed_des_qty)
                abs_qty_change = abs(current_item['quantity'] - quote_item['quantity'])

                # Determine change type label
                if total_des_changes > abs_qty_change:
                    change_type_label = 'QUANTITY_CHANGED_WITH_DESIGNATOR'
                else:
                    change_type_label = 'QUANTITY_CHANGED'

                qty_change = current_item['quantity'] - quote_item['quantity']
                total_qty_change += qty_change
                if qty_change > 0:
                    total_qty_positive += qty_change
                else:
                    total_qty_negative += abs(qty_change)

                change = {
                    'partName': part_name,
                    'manufacturer': current_item['manufacturer'],
                    'description': current_item['description'],
                    'changeType': change_type_label,
                    'quoteQuantity': quote_item['quantity'],
                    'currentQuantity': current_item['quantity'],
                    'quantityChange': qty_change,
                    'designator': current_item['designator'],
                    'quoteDesignator': quote_item['designator'],
                    'currentDesignator': current_item['designator'],
                    'addedDesignators': ', '.join(sorted(added_des_qty)) if added_des_qty else '',
                    'removedDesignators': ', '.join(sorted(removed_des_qty)) if removed_des_qty else ''
                }
                changes.append(change)
                if qty_changed_count <= 3:
                    vlog(f"\nQUANTITY_CHANGED: {part_name}")
                    vlog(f"  Quote: {quote_item['quantity']}, Current: {current_item['quantity']}, Change: {change['quantityChange']}")
                    if added_des_qty or removed_des_qty:
                        vlog(f"  Designators also changed")
                        if added_des_qty:
                            vlog(f"    Added: {', '.join(sorted(added_des_qty))}")
                        if removed_des_qty:
                            vlog(f"    Removed: {', '.join(sorted(removed_des_qty))}")
                        if total_des_changes > abs_qty_change:
                            vlog(f"  WARNING: Designator changes ({total_des_changes}) exceed qty change ({abs_qty_change})")
            
            if designator_changed and not quantity_changed:
                designator_changed_count += 1
                # Find what was added and removed in designators
                added_des = current_des - quote_des
                removed_des = quote_des - current_des
                
                change = {
                    'partName': part_name,
                    'manufacturer': current_item['manufacturer'],
                    'description': current_item['description'],
                    'changeType': 'DESIGNATOR_CHANGED',
                    'quoteQuantity': quote_item['quantity'],
                    'currentQuantity': current_item['quantity'],
                    'quantityChange': 0,
                    'designator': current_item['designator'],
                    'quoteDesignator': quote_item['designator'],
                    'currentDesignator': current_item['designator'],
                    'addedDesignators': ', '.join(sorted(added_des)),
                    'removedDesignators': ', '.join(sorted(removed_des))
                }
                changes.append(change)
                if designator_changed_count <= 3:
                    vlog(f"\nDESIGNATOR_CHANGED: {part_name}")
                    vlog(f"  Quote designators: {quote_item['designator']}")
                    vlog(f"  Current designators: {current_item['designator']}")
                    if added_des:
                        vlog(f"  Added: {', '.join(sorted(added_des))}")
                    if removed_des:
                        vlog(f"  Removed: {', '.join(sorted(removed_des))}")
    
    vlog(f"Total quantity changes: {qty_changed_count}")
    vlog(f"Total designator changes: {designator_changed_count}")
    vlog(f"Total QTY change: +{total_qty_positive} / -{total_qty_negative} [{total_qty_change:+d}]")
    vlog(f"\nTotal changes found: {len(changes)}")

    # Sort changes
    type_order = {'REMOVED': 1, 'ADDED': 2, 'QUANTITY_CHANGED': 3, 'QUANTITY_CHANGED_WITH_DESIGNATOR': 4, 'DESIGNATOR_CHANGED': 5}
    changes.sort(key=lambda x: (type_order[x['changeType']], x['partName']))

    return changes, total_qty_change, total_qty_positive, total_qty_negative

def format_designators_with_line_breaks(designator_string, items_per_line=10):
    """Format designator string with line breaks every N items."""
    if not designator_string:
        return ''
    
    # Split by comma and strip whitespace
    designators = [d.strip() for d in str(designator_string).split(',') if d.strip()]
    
    # Build formatted string with commas
    formatted_parts = []
    for i, des in enumerate(designators):
        formatted_parts.append(des)
        
        # Add comma after each item except the last
        if i < len(designators) - 1:
            if (i + 1) % items_per_line == 0:
                formatted_parts.append(',<br>')
            else:
                formatted_parts.append(', ')
    
    return ''.join(formatted_parts)

# Sort/filter UI embedded in the generated report (kept in sync with bom_compare.html).
REPORT_TABLE_CSS = """
        .table-toolbar { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 14px; }
        .table-toolbar input[type=search] { padding: 8px 12px; border: 1px solid #d1d5db; border-radius: 6px; font-size: 14px; min-width: 280px; flex: 0 1 360px; }
        .table-toolbar input[type=search]:focus { outline: 2px solid #93c5fd; border-color: #2563eb; }
        .type-chips { display: flex; flex-wrap: wrap; gap: 6px; }
        .chip { cursor: pointer; border: 1px solid transparent; font-family: inherit; }
        .chip.off { opacity: 0.35; text-decoration: line-through; }
        .reset-btn { padding: 6px 12px; border: 1px solid #d1d5db; background: #fff; border-radius: 6px; font-size: 13px; color: #374151; cursor: pointer; font-family: inherit; }
        .reset-btn:hover { background: #f3f4f6; }
        .row-count { margin-left: auto; color: #6b7280; font-size: 13px; }
        th.sortable { cursor: pointer; user-select: none; white-space: nowrap; }
        th.sortable:hover { color: #111827; }
        .sort-arrow { margin-left: 4px; opacity: 0.35; }
        .sort-arrow.active { opacity: 1; color: #2563eb; }
        @media print { .table-toolbar > :not(.row-count) { display: none; } .sort-arrow { display: none; } }"""

REPORT_TABLE_TOOLBAR = """
        <div class="table-toolbar">
            <input type="search" id="tableSearch" placeholder="Search part, manufacturer, description, designator...">
            <div class="type-chips" id="typeChips"></div>
            <button type="button" class="reset-btn" id="resetFilters">Reset</button>
            <span class="row-count" id="rowCount"></span>
        </div>

        <table id="bomTable">"""

REPORT_TABLE_SCRIPT = """
    <script>
    (function () {
        var table = document.getElementById("bomTable");
        if (!table || !table.tBodies.length) return;
        var tbody = table.tBodies[0];
        var rows = Array.prototype.slice.call(tbody.rows);
        var search = document.getElementById("tableSearch");
        var chipBox = document.getElementById("typeChips");
        var countEl = document.getElementById("rowCount");
        var resetBtn = document.getElementById("resetFilters");
        var TYPES = [
            ["REMOVED", "Removed", "badge-removed"],
            ["ADDED", "Added", "badge-added"],
            ["QUANTITY_CHANGED", "Qty Changed", "badge-changed"],
            ["QUANTITY_CHANGED_WITH_DESIGNATOR", "Qty + Designator", "badge-changed"],
            ["DESIGNATOR_CHANGED", "Designator Changed", "badge-designator"]
        ];
        var rank = {};
        TYPES.forEach(function (t, i) { rank[t[0]] = i; });
        var NUMERIC = { 4: true, 5: true, 6: true };
        var hiddenTypes = {};
        var sortCol = -1, sortDir = 0;

        rows.forEach(function (r, i) {
            r.setAttribute("data-idx", i);
            r.setAttribute("data-search", r.textContent.toLowerCase());
        });

        function resize() {
            try {
                var f = window.frameElement;
                if (f) f.style.height = (document.body.scrollHeight + 40) + "px";
            } catch (e) {}
        }

        function apply() {
            var terms = search.value.toLowerCase().split(" ").filter(function (t) { return t; });
            var shown = 0;
            rows.forEach(function (r) {
                var ok = !hiddenTypes[r.getAttribute("data-type")];
                if (ok) {
                    var hay = r.getAttribute("data-search");
                    for (var i = 0; i < terms.length; i++) {
                        if (hay.indexOf(terms[i]) === -1) { ok = false; break; }
                    }
                }
                r.style.display = ok ? "" : "none";
                if (ok) shown++;
            });
            countEl.textContent = "Showing " + shown + " of " + rows.length + " rows";
            resize();
        }

        TYPES.forEach(function (t) {
            var n = rows.filter(function (r) { return r.getAttribute("data-type") === t[0]; }).length;
            if (!n) return;
            var chip = document.createElement("button");
            chip.type = "button";
            chip.className = "chip badge " + t[2];
            chip.textContent = t[1] + " (" + n + ")";
            chip.title = "Click to show/hide " + t[1] + " rows";
            chip.setAttribute("data-type", t[0]);
            chip.addEventListener("click", function () {
                hiddenTypes[t[0]] = !hiddenTypes[t[0]];
                chip.classList.toggle("off", !!hiddenTypes[t[0]]);
                apply();
            });
            chipBox.appendChild(chip);
        });

        function key(r, col) {
            if (col === 0) return rank[r.getAttribute("data-type")];
            var txt = r.cells[col].textContent.trim();
            if (NUMERIC[col]) {
                var v = parseFloat(txt.replace("+", ""));
                return isNaN(v) ? -Infinity : v;
            }
            return txt === "-" ? "" : txt.toLowerCase();
        }

        var headers = Array.prototype.slice.call(table.tHead.rows[0].cells);
        var arrows = headers.map(function (th, col) {
            th.classList.add("sortable");
            th.title = "Click to sort";
            var a = document.createElement("span");
            a.className = "sort-arrow";
            th.appendChild(a);
            th.addEventListener("click", function () {
                if (sortCol === col) sortDir = sortDir === 1 ? -1 : (sortDir === -1 ? 0 : 1);
                else { sortCol = col; sortDir = 1; }
                sortRows();
            });
            return a;
        });

        function sortRows() {
            var sorted = rows.slice();
            sorted.sort(function (a, b) {
                if (sortDir !== 0) {
                    var ka = key(a, sortCol), kb = key(b, sortCol), c;
                    if (typeof ka === "number") c = ka - kb;
                    else c = String(ka).localeCompare(String(kb), undefined, { numeric: true, sensitivity: "base" });
                    if (c) return c * sortDir;
                }
                return a.getAttribute("data-idx") - b.getAttribute("data-idx");
            });
            sorted.forEach(function (r) { tbody.appendChild(r); });
            arrows.forEach(function (a, i) {
                a.textContent = (i === sortCol && sortDir) ? String.fromCharCode(sortDir === 1 ? 9650 : 9660) : String.fromCharCode(8597);
                a.classList.toggle("active", i === sortCol && sortDir !== 0);
            });
        }

        search.addEventListener("input", apply);
        resetBtn.addEventListener("click", function () {
            search.value = "";
            hiddenTypes = {};
            Array.prototype.forEach.call(chipBox.children, function (c) { c.classList.remove("off"); });
            sortCol = -1; sortDir = 0;
            sortRows();
            apply();
        });

        sortRows();
        apply();
    })();
    </script>
"""


def generate_html_report(quote_file, current_file, output_file='bom_comparison_report.html'):
    """Generate HTML report comparing two BOM files."""
    
    vlog("=" * 60)
    vlog("BOM COMPARISON ANALYSIS - Version 3.0")
    vlog("=" * 60)
    
    # Read BOM data
    quote_items = read_bom_from_excel(quote_file)
    current_items = read_bom_from_excel(current_file)

    # Compare BOMs
    changes, total_qty_change, total_qty_positive, total_qty_negative = compare_boms(quote_items, current_items)

    # Calculate summary
    summary = {
        'total': len(changes),
        'removed': sum(1 for c in changes if c['changeType'] == 'REMOVED'),
        'added': sum(1 for c in changes if c['changeType'] == 'ADDED'),
        'quantityChanged': sum(1 for c in changes if c['changeType'] in ['QUANTITY_CHANGED', 'QUANTITY_CHANGED_WITH_DESIGNATOR']),
        'designatorChanged': sum(1 for c in changes if c['changeType'] in ['DESIGNATOR_CHANGED', 'QUANTITY_CHANGED_WITH_DESIGNATOR']),
        'quoteTotal': len(quote_items),
        'currentTotal': len(current_items),
        'totalQtyChange': total_qty_change,
        'totalQtyPositive': total_qty_positive,
        'totalQtyNegative': total_qty_negative
    }
    
    # Generate HTML
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>BOM Changes Analysis Report</title>
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
            line-height: 1.6;
            color: #333;
            background-color: #f5f5f5;
            padding: 20px;
        }}
        
        .container {{
            max-width: 100%;
            margin: 0 auto;
            background-color: white;
            padding: 40px;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            overflow-x: auto;
        }}
        
        h1 {{
            font-size: 28px;
            margin-bottom: 10px;
            color: #1a1a1a;
        }}
        
        .subtitle {{
            color: #666;
            margin-bottom: 30px;
            font-size: 14px;
        }}
        
        .summary {{
            background-color: #f9fafb;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }}
        
        .summary h2 {{
            font-size: 18px;
            margin-bottom: 15px;
            color: #374151;
        }}
        
        .summary-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            gap: 20px;
        }}
        
        .summary-item {{
            text-align: center;
        }}
        
        .summary-value {{
            font-size: 32px;
            font-weight: bold;
            margin-bottom: 5px;
        }}
        
        .summary-label {{
            color: #666;
            font-size: 14px;
        }}
        
        .value-total {{ color: #374151; }}
        .value-removed {{ color: #dc2626; }}
        .value-added {{ color: #16a34a; }}
        .value-changed {{ color: #2563eb; }}
        
        .insights {{
            background-color: #eff6ff;
            border: 1px solid #bfdbfe;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }}
        
        .insights h2 {{
            font-size: 18px;
            color: #1e40af;
            margin-bottom: 15px;
        }}
        
        .insights ul {{
            list-style: none;
            color: #1e40af;
        }}
        
        .insights li {{
            margin-bottom: 8px;
            padding-left: 20px;
            position: relative;
            font-size: 14px;
        }}
        
        .insights li:before {{
            content: "•";
            position: absolute;
            left: 5px;
        }}
        
        .insights strong {{
            font-weight: 600;
        }}
        
        table {{
            width: 100%;
            min-width: 1200px;
            border-collapse: collapse;
            margin-bottom: 30px;
            background-color: white;
            border-radius: 8px;
            overflow: hidden;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }}
        
        thead {{
            background-color: #f9fafb;
        }}
        
        th {{
            padding: 12px 16px;
            text-align: left;
            font-size: 11px;
            font-weight: 600;
            text-transform: uppercase;
            color: #6b7280;
            letter-spacing: 0.5px;
            border-bottom: 2px solid #e5e7eb;
        }}
        
        th.center {{
            text-align: center;
        }}
        
        td {{
            padding: 12px 16px;
            border-bottom: 1px solid #e5e7eb;
            font-size: 14px;
        }}
        
        td.center {{
            text-align: center;
        }}
        
        tr:hover {{
            background-color: #f9fafb;
        }}
        
        .badge {{
            display: inline-block;
            padding: 4px 12px;
            border-radius: 12px;
            font-size: 12px;
            font-weight: 600;
        }}
        
        .badge-removed {{
            background-color: #fee2e2;
            color: #dc2626;
        }}
        
        .badge-added {{
            background-color: #dcfce7;
            color: #16a34a;
        }}
        
        .badge-changed {{
            background-color: #dbeafe;
            color: #2563eb;
        }}
        
        .badge-designator {{
            background-color: #f3e8ff;
            color: #7c3aed;
        }}
        
        .part-name {{
            font-weight: 500;
            color: #111827;
        }}
        
        .manufacturer {{
            color: #6b7280;
        }}
        
        .description {{
            color: #6b7280;
        }}
        
        .change-positive {{
            color: #16a34a;
            font-weight: 600;
        }}
        
        .change-negative {{
            color: #dc2626;
            font-weight: 600;
        }}
        
        .footer {{
            margin-top: 30px;
            padding-top: 20px;
            border-top: 1px solid #e5e7eb;
            color: #6b7280;
            font-size: 13px;
        }}
        
        @media print {{
            body {{
                background-color: white;
                padding: 0;
            }}
            
            .container {{
                box-shadow: none;
                padding: 20px;
            }}
        }}
{REPORT_TABLE_CSS}
    </style>
</head>
<body>
    <div class="container">
        <h1>BOM Changes Analysis Report</h1>
        <div class="footer" style="margin-top: 0; margin-bottom: 30px; padding-top: 0; border-top: none;">
            Analysis performed on {datetime.now().strftime('%B %d, %Y at %I:%M %p')} comparing Bill of Materials files.<br>
            Previous file: {quote_file}<br>
            Latest file: {current_file}
        </div>
        
        <div class="summary">
            <h2>Summary</h2>
            <div class="summary-grid">
                <div class="summary-item">
                    <div class="summary-value value-total">{summary['total']}</div>
                    <div class="summary-label">Total Changes</div>
                </div>
                <div class="summary-item">
                    <div class="summary-value value-removed">{summary['removed']}</div>
                    <div class="summary-label">Line Items Removed</div>
                </div>
                <div class="summary-item">
                    <div class="summary-value value-added">{summary['added']}</div>
                    <div class="summary-label">Line Items Added</div>
                </div>
                <div class="summary-item">
                    <div class="summary-value value-changed">{summary['quantityChanged']}</div>
                    <div class="summary-label">Line Items w/ QTY Change</div>
                </div>
                <div class="summary-item">
                    <div class="summary-value" style="color: #7c3aed;">{summary['designatorChanged']}</div>
                    <div class="summary-label">Line Items w/ Designator Changes</div>
                </div>
                <div class="summary-item">
                    <div class="summary-value">"""

    # Format the Total QTY Change display
    if summary['totalQtyPositive'] > 0 and summary['totalQtyNegative'] > 0:
        # Both positive and negative changes - use colored text
        delta_color = '#16a34a' if summary['totalQtyChange'] > 0 else '#dc2626' if summary['totalQtyChange'] < 0 else '#374151'
        html += f'<span style="color: #16a34a;">+{summary["totalQtyPositive"]}</span> / <span style="color: #dc2626;">-{summary["totalQtyNegative"]}</span> <span style="color: #000000;">[</span><span style="color: {delta_color};">{summary["totalQtyChange"]:+d}</span><span style="color: #000000;">]</span>'
    elif summary['totalQtyPositive'] > 0:
        # Only positive changes
        html += f'<span style="color: #16a34a;">+{summary["totalQtyPositive"]}</span>'
    elif summary['totalQtyNegative'] > 0:
        # Only negative changes
        html += f'<span style="color: #dc2626;">-{summary["totalQtyNegative"]}</span>'
    else:
        # No changes
        html += '<span style="color: #374151;">0</span>'

    html += f"""</div>
                    <div class="summary-label">Total QTY Change</div>
                </div>
                <div class="summary-item">
                    <div class="summary-label" style="margin-top: 10px;">
                        Previous: {summary['quoteTotal']} line items<br>
                        Latest: {summary['currentTotal']} line items
                    </div>
                </div>
            </div>
        </div>
        
        <div class="insights">
            <h2>Key Insights</h2>
            <ul>
"""
    
    # Add insights based on the data
    if summary['removed'] > 0:
        html += f"                <li><strong>{summary['removed']} components completely removed</strong> in the latest version</li>\n"
    
    if summary['added'] > 0:
        html += f"                <li><strong>{summary['added']} new components added</strong></li>\n"
    
    if summary['designatorChanged'] > 0:
        html += f"                <li><strong>{summary['designatorChanged']} components have designator changes</strong> (reference designators reassigned)</li>\n"
    
    # Find the largest quantity change
    if changes:
        largest_change = max([abs(c['quantityChange']) for c in changes if c['changeType'] == 'QUANTITY_CHANGED'], default=0)
        if largest_change >= 5:
            big_changes = [c for c in changes if c['changeType'] == 'QUANTITY_CHANGED' and abs(c['quantityChange']) >= 5]
            for change in big_changes:
                html += f"                <li><strong>Significant {change['partName']} change</strong> from {change['quoteQuantity']} to {change['currentQuantity']} units ({change['quantityChange']:+d})</li>\n"
    
    html += """            </ul>
        </div>
        
""" + REPORT_TABLE_TOOLBAR + """
            <thead>
                <tr>
                    <th>Change Type</th>
                    <th>Part Name</th>
                    <th>Manufacturer</th>
                    <th>Description</th>
                    <th class="center">Previous Qty</th>
                    <th class="center">Latest Qty</th>
                    <th class="center">Change Qty</th>
                    <th>Previous Designators</th>
                    <th>Latest Designators</th>
                </tr>
            </thead>
            <tbody>
"""
    
    # Add table rows for each change
    for change in changes:
        badge_class = {
            'REMOVED': 'badge-removed',
            'ADDED': 'badge-added',
            'QUANTITY_CHANGED': 'badge-changed',
            'QUANTITY_CHANGED_WITH_DESIGNATOR': 'badge-changed',
            'DESIGNATOR_CHANGED': 'badge-designator'
        }[change['changeType']]
        
        badge_text = {
            'REMOVED': 'Removed',
            'ADDED': 'Added',
            'QUANTITY_CHANGED': 'Qty Changed',
            'QUANTITY_CHANGED_WITH_DESIGNATOR': '<span class="badge badge-changed" style="display: block; margin-bottom: 4px;">Qty Changed</span><span class="badge badge-designator" style="display: block;">Designator Changed</span>',
            'DESIGNATOR_CHANGED': 'Designator Changed'
        }[change['changeType']]
        
        change_class = 'change-positive' if change['quantityChange'] > 0 else ('change-negative' if change['quantityChange'] < 0 else '')
        change_sign = '+' if change['quantityChange'] > 0 else ''
        
        # Set color based on change value
        if change['quantityChange'] == 0:
            change_style = 'color: #2563eb; font-weight: 600;'
        elif change['quantityChange'] > 0:
            change_style = 'color: #16a34a; font-weight: 600;'
        else:
            change_style = 'color: #dc2626; font-weight: 600;'
        
        manufacturer = change['manufacturer'] if change['manufacturer'] else '-'
        
        quote_des = change.get('quoteDesignator', change['designator'])
        current_des = change.get('currentDesignator', change['designator'])
        
        # Format designators with line breaks every 10 items
        quote_des_formatted = format_designators_with_line_breaks(quote_des)
        current_des_formatted = format_designators_with_line_breaks(current_des)
        
        # Highlight designator changes
        if change['changeType'] == 'DESIGNATOR_CHANGED':
            # Get the removed and added designators
            removed_des_list = [d.strip() for d in change.get('removedDesignators', '').split(',') if d.strip()]
            removed_des_set = set(removed_des_list)
            
            # Split previous designators and highlight the ones that were removed
            prev_des_list = [d.strip() for d in str(quote_des).split(',') if d.strip()]
            
            # Format with line breaks every 10 items, highlighting removed ones in blue
            formatted_parts = []
            for i, des in enumerate(prev_des_list):
                if des in removed_des_set:
                    formatted_parts.append(f'<span style="color: #2563eb; font-weight: 600;">{des}</span>')
                else:
                    formatted_parts.append(f'<span style="color: #6b7280;">{des}</span>')
                
                # Add comma or line break
                if i < len(prev_des_list) - 1:
                    if (i + 1) % 10 == 0:
                        formatted_parts.append(',<br>')
                    else:
                        formatted_parts.append(', ')
            
            designator_cell = ''.join(formatted_parts)
            current_designator_cell = f'<div class="description" title="{current_des}">{current_des_formatted}</div>'
        elif change['changeType'] == 'REMOVED':
            # For removed items, highlight all designators in red in Previous Designators
            prev_des_list = [d.strip() for d in str(quote_des).split(',') if d.strip()]
            formatted_parts = []
            for i, des in enumerate(prev_des_list):
                formatted_parts.append(f'<span style="color: #dc2626; font-weight: 600;">{des}</span>')
                
                # Add comma or line break
                if i < len(prev_des_list) - 1:
                    if (i + 1) % 10 == 0:
                        formatted_parts.append(',<br>')
                    else:
                        formatted_parts.append(', ')
            
            designator_cell = ''.join(formatted_parts)
            current_designator_cell = f'<div class="description" title="{current_des}">{current_des_formatted}</div>'
        elif change['changeType'] == 'ADDED':
            # For added items, highlight all designators in green in Latest Designators
            designator_cell = f'<div class="description" title="{quote_des}">{quote_des_formatted}</div>'
            
            curr_des_list = [d.strip() for d in str(current_des).split(',') if d.strip()]
            formatted_parts_curr = []
            for i, des in enumerate(curr_des_list):
                formatted_parts_curr.append(f'<span style="color: #16a34a; font-weight: 600;">{des}</span>')
                
                # Add comma or line break
                if i < len(curr_des_list) - 1:
                    if (i + 1) % 10 == 0:
                        formatted_parts_curr.append(',<br>')
                    else:
                        formatted_parts_curr.append(', ')
            
            current_designator_cell = ''.join(formatted_parts_curr)
        elif change['changeType'] == 'QUANTITY_CHANGED' or change['changeType'] == 'QUANTITY_CHANGED_WITH_DESIGNATOR':
            # For quantity changes, highlight changed designators in blue if any
            added_des_list = [d.strip() for d in change.get('addedDesignators', '').split(',') if d.strip()]
            removed_des_list = [d.strip() for d in change.get('removedDesignators', '').split(',') if d.strip()]
            changed_des_set = set(added_des_list + removed_des_list)
            added_des_set = set(added_des_list)
            
            if changed_des_set:
                # Determine color for Previous Designators: red for negative qty change (ONLY qty changed), blue for combined changes
                if change['changeType'] == 'QUANTITY_CHANGED' and change['quantityChange'] < 0:
                    highlight_color = '#dc2626'  # Red for removed
                else:
                    highlight_color = '#2563eb'  # Blue for other cases
                
                # Highlight changed designators in Previous Designators column
                prev_des_list = [d.strip() for d in str(quote_des).split(',') if d.strip()]
                formatted_parts = []
                for i, des in enumerate(prev_des_list):
                    if des in changed_des_set:
                        formatted_parts.append(f'<span style="color: {highlight_color}; font-weight: 600;">{des}</span>')
                    else:
                        formatted_parts.append(f'<span style="color: #6b7280;">{des}</span>')
                    
                    # Add comma or line break
                    if i < len(prev_des_list) - 1:
                        if (i + 1) % 10 == 0:
                            formatted_parts.append(',<br>')
                        else:
                            formatted_parts.append(', ')
                
                designator_cell = ''.join(formatted_parts)
                
                # For Latest Designators: highlight added ones in green if ONLY Qty Changed and positive
                if change['changeType'] == 'QUANTITY_CHANGED' and change['quantityChange'] > 0 and added_des_set:
                    curr_des_list = [d.strip() for d in str(current_des).split(',') if d.strip()]
                    formatted_parts_curr = []
                    for i, des in enumerate(curr_des_list):
                        if des in added_des_set:
                            formatted_parts_curr.append(f'<span style="color: #16a34a; font-weight: 600;">{des}</span>')
                        else:
                            formatted_parts_curr.append(f'<span style="color: #6b7280;">{des}</span>')
                        
                        # Add comma or line break
                        if i < len(curr_des_list) - 1:
                            if (i + 1) % 10 == 0:
                                formatted_parts_curr.append(',<br>')
                            else:
                                formatted_parts_curr.append(', ')
                    
                    current_designator_cell = ''.join(formatted_parts_curr)
                elif change['changeType'] == 'QUANTITY_CHANGED_WITH_DESIGNATOR' and added_des_set:
                    # For combined changes, highlight added designators in blue in Latest Designators
                    curr_des_list = [d.strip() for d in str(current_des).split(',') if d.strip()]
                    formatted_parts_curr = []
                    for i, des in enumerate(curr_des_list):
                        if des in added_des_set:
                            formatted_parts_curr.append(f'<span style="color: #2563eb; font-weight: 600;">{des}</span>')
                        else:
                            formatted_parts_curr.append(f'<span style="color: #6b7280;">{des}</span>')
                        
                        # Add comma or line break
                        if i < len(curr_des_list) - 1:
                            if (i + 1) % 10 == 0:
                                formatted_parts_curr.append(',<br>')
                            else:
                                formatted_parts_curr.append(', ')
                    
                    current_designator_cell = ''.join(formatted_parts_curr)
                else:
                    current_designator_cell = f'<div class="description" title="{current_des}">{current_des_formatted}</div>'
            else:
                # No designator changes, show normally
                designator_cell = f'<div class="description" title="{quote_des}">{quote_des_formatted}</div>'
                current_designator_cell = f'<div class="description" title="{current_des}">{current_des_formatted}</div>'
        else:
            # For other change types, show quote and current designators
            designator_cell = f'<div class="description" title="{quote_des}">{quote_des_formatted}</div>'
            current_designator_cell = f'<div class="description" title="{current_des}">{current_des_formatted}</div>'
        
        html += f"""                <tr data-type="{change['changeType']}">
                    <td>{badge_text if change['changeType'] == 'QUANTITY_CHANGED_WITH_DESIGNATOR' else f'<span class="badge {badge_class}">{badge_text}</span>'}</td>
                    <td class="part-name">{change['partName']}</td>
                    <td class="manufacturer">{manufacturer}</td>
                    <td class="description" title="{change['description']}">{change['description']}</td>
                    <td class="center">{change['quoteQuantity']}</td>
                    <td class="center">{change['currentQuantity']}</td>
                    <td class="center"><span style="{change_style}">{change_sign}{change['quantityChange']}</span></td>
                    <td>{designator_cell}</td>
                    <td>{current_designator_cell}</td>
                </tr>
"""
    
    html += f"""            </tbody>
        </table>
    </div>
{REPORT_TABLE_SCRIPT}
</body>
</html>
"""
    
    # Write to file
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    
    vlog("\n" + "=" * 60)
    vlog("REPORT GENERATION COMPLETE")
    vlog("=" * 60)
    vlog(f"HTML report generated: {output_file}")
    vlog(f"Total changes found: {summary['total']}")
    vlog(f"  - Removed: {summary['removed']}")
    vlog(f"  - Added: {summary['added']}")
    vlog(f"  - Quantity Changed: {summary['quantityChanged']}")
    vlog(f"  - Designator Changed: {summary['designatorChanged']}")
    vlog(f"  - Total QTY Change: {summary['totalQtyChange']:+d}")
    vlog("=" * 60)

    # Always-on confirmation (independent of verbose mode).
    print(f"Report written to {output_file} ({summary['total']} changes).")

# Example usage
if __name__ == '__main__':
    import sys

    USAGE = "Usage: python bom_compare.py <old.xlsx> <new.xlsx> [output.html] [-v|--verbose]"

    args = [a for a in sys.argv[1:] if a not in ('-v', '--verbose')]
    VERBOSE = ('-v' in sys.argv[1:]) or ('--verbose' in sys.argv[1:])

    # Default file names (resolved relative to this script's directory)
    _script_dir = os.path.dirname(os.path.abspath(__file__))
    quote_file =   os.path.join(_script_dir, 'v1.0.xlsx')
    current_file = os.path.join(_script_dir, 'v2.0.xlsx')
    output_file = os.path.join(_script_dir, 'bom_comparison_report.html')

    # Check for command line arguments
    if len(args) >= 2:
        quote_file = args[0]
        current_file = args[1]
        if len(args) >= 3:
            output_file = args[2]
    elif len(args) == 1:
        print(USAGE)
        sys.exit(1)

    vlog(f"Previous file: {quote_file}")
    vlog(f"Latest file: {current_file}")
    vlog(f"Output file: {output_file}")

    generate_html_report(quote_file, current_file, output_file)