from flask import Flask, render_template, request, redirect, url_for
import math
import requests
from bs4 import BeautifulSoup
import re
import pandas as pd
import os

EXCEL_FILE = "orders.xlsx"
def log_order_to_excel(company, products, truck_name, total_price, distance):
    # Convert products to string
    products_str = "; ".join([f"{p['name']} x{p['quantity']}" for p in products])
    
    row = {
        "Company": company.get("company_name"),
        "Manager": company.get("manager_name"),
        "Phone": company.get("manager_phone"),
        "Products": products_str,
        "Truck": truck_name,
        "Total Price": total_price,
        "Distance": distance
    }
    
    # If file exists, append, else create new
    if os.path.exists(EXCEL_FILE):
        df = pd.read_excel(EXCEL_FILE)
        df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    else:
        df = pd.DataFrame([row])
    
    df.to_excel(EXCEL_FILE, index=False)
    print("Order logged to Excel.")
app = Flask(__name__)

# -----------------------------
# TELEGRAM CONFIG
# -----------------------------
BOT_TOKEN = "8066860530:AAFUjB2IrF9W37jttZnpNmsStNCwvwFvfXg"
TELEGRAM_API_URL = f"https://api.telegram.org/bot{BOT_TOKEN}/sendMessage"

def send_telegram_message(chat_id, text):
    """Send a Telegram message to manager."""
    payload = {"chat_id": chat_id, "text": text}
    try:
        requests.post(TELEGRAM_API_URL, data=payload, timeout=5)
        print("Telegram message sent.")
    except Exception as e:
        print("Telegram send error:", e)
@app.route("/product_test")
def product_test():
    sample_products = [
        {"name": "Test Liquid", "shape": "cylinder", "quantity": 2, "vol_item": 1.5, 
         "total_volume": 3.0, "density": 800, "total_mass": 2400}
    ]
    return render_template("product.html", test_mode=True, products=sample_products)
@app.route("/result_test")
def result_test():
    # sample products
    products = [
        {"name": "Test Liquid", "shape": "cylinder", "quantity": 2, "vol_item": 1.5,
         "total_volume": 3.0, "density": 800, "total_mass": 2400}
    ]
    total_vol = sum(p["total_volume"] for p in products)
    total_mass = sum(p["total_mass"] for p in products)
    distance = 150  # km
    
    # sample truck options calculation
    truck_options = choose_trucks_for_load(total_vol, total_mass)
    for opt in truck_options:
        opt["estimated_total_price"] = round(opt["cost_per_km_total"] * distance, 2)
        opt["truck_name"] = opt["truck"]["name"]
        opt["num_needed"] = opt["num_needed"]
        opt["price_per_km_each"] = opt["truck"]["price_per_km"]
    
    company = {"company_name": "Demo Company"}

    return render_template("result.html",
                           company=company,
                           products=products,
                           total_volume=total_vol,
                           total_mass=total_mass,
                           truck_options=truck_options,
                           distance=distance,
                           test_mode=True)


# -----------------------------
# DATA
# -----------------------------
DENSITY_DB = {
    "water": 1000, "oil": 900, "gasoline": 750, "diesel": 830,
    "milk": 1030, "honey": 1420, "sand": 1600, "cement": 1500,
    "brick": 1800, "iron": 7874, "steel": 7850, "wood": 700,
    "concrete": 2400, "glass": 2500, "plastic": 950
}

TRUCKS = [
    {"name": "Truck 1 - Mini",    "max_volume": 4,   "max_mass": 2000,  "price_per_km": 0.5,  "profit": 0.10},
    {"name": "Truck 2 - Small",   "max_volume": 8,   "max_mass": 4000,  "price_per_km": 0.8,  "profit": 0.12},
    {"name": "Truck 3 - Van",     "max_volume": 12,  "max_mass": 6000,  "price_per_km": 1.0,  "profit": 0.12},
    {"name": "Truck 4 - Medium",  "max_volume": 18,  "max_mass": 9000,  "price_per_km": 1.3,  "profit": 0.15},
    {"name": "Truck 5 - Large",   "max_volume": 28,  "max_mass": 15000, "price_per_km": 1.6,  "profit": 0.18},
    {"name": "Truck 6 - XL",      "max_volume": 40,  "max_mass": 22000, "price_per_km": 2.0,  "profit": 0.20},
    {"name": "Truck 7 - Mega",    "max_volume": 60,  "max_mass": 35000, "price_per_km": 2.8,  "profit": 0.22},
    {"name": "Truck 8 - Jumbo",   "max_volume": 80,  "max_mass": 50000, "price_per_km": 3.5,  "profit": 0.25},
    {"name": "Truck 9 - Flatbed", "max_volume": 25,  "max_mass": 18000, "price_per_km": 1.9,  "profit": 0.17},
    {"name": "Truck 10 - Trailer","max_volume": 120, "max_mass": 90000, "price_per_km": 5.0,  "profit": 0.30},
]

# -----------------------------
# GLOBAL STORAGE
# -----------------------------
GLOBAL = {"company": {}, "products": []}

# -----------------------------
# UTILS
# -----------------------------
def lookup_density_online(name):
    try:
        q = name.strip().replace(" ", "_")
        url = f"https://en.wikipedia.org/wiki/{q}"
        resp = requests.get(url, timeout=6)
        if resp.status_code != 200:
            return None
        soup = BeautifulSoup(resp.text, "html.parser")
        text = soup.get_text(separator="\n")
        m = re.search(r"density[^0-9\n\r]*([0-9]+(?:\.[0-9]+)?)\s*(g\/cm3|g/cm³|kg\/m3|kg/m³)?", text, re.IGNORECASE)
        if m:
            val = float(m.group(1))
            unit = m.group(2)
            if unit and "g/cm" in unit.lower():
                return val * 1000.0
            return val
    except Exception:
        pass
    return None

def choose_trucks_for_load(total_vol, total_mass):
    candidates = []
    for t in TRUCKS:
        num_by_vol = math.ceil(total_vol / t["max_volume"]) if t["max_volume"] else 9999
        num_by_mass = math.ceil(total_mass / t["max_mass"]) if t["max_mass"] else 9999
        num_needed = max(num_by_vol, num_by_mass)
        cost_per_km = t["price_per_km"] * (1 + t["profit"]) * num_needed
        candidates.append({
            "truck": t,
            "num_needed": num_needed,
            "cost_per_km_total": round(cost_per_km, 3)
        })
    candidates.sort(key=lambda x: x["cost_per_km_total"])
    return candidates[:2]

def send_order_confirmation(manager_phone, company_name, total_volume, total_mass, truck_choice, distance, total_price):
    """Send order confirmation via Telegram + mock SMS."""
    message = f"""
📦 ORDER CONFIRMATION

🏢 Company: {company_name}

📏 Total Volume: {total_volume} m³
⚖️ Total Mass: {total_mass} kg

🚚 Selected Truck: {truck_choice}
📍 Distance: {distance} km

💰 TOTAL PRICE: {total_price}
"""
    print(f"Sending confirmation to phone {manager_phone}:\n{message}")
    chat_id = GLOBAL["company"].get("manager_chat_id")
    if chat_id:
        send_telegram_message(chat_id, message)
    return True

# -----------------------------
# ROUTES
# -----------------------------

# 1️⃣ Main landing page
@app.route("/")
def main_page():
    return render_template("main.html")

# 2️⃣ Customer info page
@app.route("/customer", methods=["GET"])
def customer_page():
    return render_template("index.html", company=GLOBAL["company"])

@app.route("/save_company", methods=["POST"])
def save_company():
    c = {
        "company_name": request.form.get("company_name", ""),
        "company_description": request.form.get("company_description", ""),
        "type_of_load": request.form.get("type_of_load", ""),
        "pickup_city": request.form.get("pickup_city", ""),
        "pickup_street": request.form.get("pickup_street", ""),
        "delivery_city": request.form.get("delivery_city", ""),
        "delivery_street": request.form.get("delivery_street", ""),
        "distance_km": float(request.form.get("distance_km", "0") or 0),
        "manager_name": request.form.get("manager_name", ""),
        "manager_phone": request.form.get("manager_phone", ""),
        "manager_chat_id": request.form.get("manager_chat_id", "")
    }
    GLOBAL["company"] = c
    GLOBAL["products"] = []
    return redirect(url_for("product_page"))

# 3️⃣ Product input page
@app.route("/product", methods=["GET"])
def product_page():
    return render_template("product.html", products=GLOBAL["products"])

@app.route("/add_product", methods=["POST"])
def add_product():
    name = request.form.get("product_name", "").strip().lower()
    shape = request.form.get("shape", "box")
    quantity = int(request.form.get("quantity", "1") or 1)

    if shape == "cylinder":
        try:
            r = float(request.form.get("radius", "0") or 0)
            h = float(request.form.get("cyl_height", "0") or 0)
            vol_item = math.pi * (r ** 2) * h
        except:
            vol_item = 0.0
    else:
        try:
            L = float(request.form.get("length", "0") or 0)
            W = float(request.form.get("width", "0") or 0)
            H = float(request.form.get("height", "0") or 0)
            vol_item = L * W * H
        except:
            vol_item = 0.0

    dens_input = request.form.get("density", "").strip()
    density = None
    if dens_input:
        try:
            density = float(dens_input)
        except:
            density = None
    if density is None:
        density = DENSITY_DB.get(name)
    if density is None:
        density = lookup_density_online(name)
    if density is None:
        density = 1000.0

    total_volume = vol_item * quantity
    total_mass = total_volume * density

    GLOBAL["products"].append({
        "name": name,
        "shape": shape,
        "quantity": quantity,
        "vol_item": round(vol_item, 6),
        "total_volume": round(total_volume, 6),
        "density": round(density, 3),
        "total_mass": round(total_mass, 3)
    })

    return redirect(url_for("product_page"))

@app.route("/remove_product/<int:idx>", methods=["GET"])
def remove_product(idx):
    try:
        GLOBAL["products"].pop(idx)
    except:
        pass
    return redirect(url_for("product_page"))

# 4️⃣ Truck page
@app.route("/trucks")
def trucks_page():
    return render_template("trucks.html", trucks=TRUCKS)

# 5️⃣ Finish & Result
@app.route("/finish", methods=["POST"])
def finish():
    products = GLOBAL["products"]
    if not products:
        return redirect(url_for("product_page"))

    total_vol = sum(p["total_volume"] for p in products)
    total_mass = sum(p["total_mass"] for p in products)
    company = GLOBAL["company"]
    distance = float(company.get("distance_km", 0) or 0)

    truck_options = choose_trucks_for_load(total_vol, total_mass)

    for opt in truck_options:
        opt["estimated_total_price"] = round(opt["cost_per_km_total"] * distance, 2)
        opt["truck_name"] = opt["truck"]["name"]
        opt["num_needed"] = opt["num_needed"]
        opt["price_per_km_each"] = opt["truck"]["price_per_km"]
        # profit calculated internally but **not sent to template**

    return render_template("result.html",
                           company=company,
                           products=products,
                           total_volume=round(total_vol, 4),
                           total_mass=round(total_mass, 2),
                           truck_options=truck_options,
                           distance=distance)

# 6️⃣ Confirm order and send Telegram
@app.route("/confirm_order", methods=["POST"])
def confirm_order():
    selected_truck_index = int(request.form.get("selected_truck", 0))
    products = GLOBAL["products"]
    company = GLOBAL["company"]
    total_vol = sum(p["total_volume"] for p in products)
    total_mass = sum(p["total_mass"] for p in products)
    distance = float(company.get("distance_km", 0) or 0)

    truck_options = choose_trucks_for_load(total_vol, total_mass)
    chosen = truck_options[selected_truck_index]

    chosen_truck = chosen["truck"]["name"]
    total_price = round(chosen["cost_per_km_total"] * distance, 2)

    send_order_confirmation(
        manager_phone=company["manager_phone"],
        company_name=company["company_name"],
        total_volume=round(total_vol, 2),
        total_mass=round(total_mass, 2),
        truck_choice=chosen_truck,
        distance=distance,
        total_price=total_price
    )
    log_order_to_excel(
    company=company,
    products=products,
    truck_name=chosen_truck,
    total_price=total_price,
    distance=distance
)


    return render_template("order_confirmed.html", company=company, truck=chosen_truck, total_price=total_price)

# -----------------------------
# RUN APP
# -----------------------------
if __name__ == "__main__":
    app.run(debug=True)

