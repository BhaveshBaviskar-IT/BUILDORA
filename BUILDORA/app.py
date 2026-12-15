from flask import Flask, request, jsonify, render_template_string, redirect, url_for, session
from openpyxl import Workbook, load_workbook
from datetime import datetime, timedelta
import os, uuid, urllib.parse

app = Flask(__name__)
app.secret_key = os.environ.get('BUILDORA_SECRET_KEY', 'CHANGE_THIS_BUILDORA_SECRET_KEY')

# ================= ADMIN LOGIN =================
# Change these two values before launching your real website.
ADMIN_USERNAME = os.environ.get('BUILDORA_ADMIN_USER', 'bhavesh')
ADMIN_PASSWORD = os.environ.get('BUILDORA_ADMIN_PASSWORD', 'Buildora@123')
ADMIN_PATH = '/buildora-control'

def admin_required(fn):
    from functools import wraps
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get('buildora_admin_logged_in'):
            return redirect(url_for('admin_login', next=request.path))
        return fn(*args, **kwargs)
    return wrapper
BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, 'database.xlsx')
WHATSAPP = '917498440760'  # CHANGE THIS
COMMISSION = 0.10

PRODUCTS = [
 (1,'ESP32 DevKit V1','Microcontrollers','WiFi + Bluetooth development board',50,300,4,'https://images.unsplash.com/photo-1608564697071-ddf911d998a7?w=800'),
 (2,'Arduino UNO','Microcontrollers','Popular Arduino development board',40,250,1,'https://images.unsplash.com/photo-1553406830-ef2513450d76?w=800'),
 (3,'ESP8266','Microcontrollers','WiFi development board',40,250,1,'https://images.unsplash.com/photo-1558494949-ef010cbdcc31?w=800'),
 (4,'IR Sensor','Sensors','Infrared obstacle detection sensor',15,100,3,'https://images.unsplash.com/photo-1518770660439-4636190af475?w=800'),
 (5,'Soil Moisture Sensor','Sensors','Soil moisture detection module',20,100,2,'https://images.unsplash.com/photo-1535378917042-10a22c95931a?w=800'),
 (6,'Sound Sensor','Sensors','Sound detection module',20,100,1,'https://images.unsplash.com/photo-1518779578993-ec3579fee39f?w=800'),
 (7,'Ultrasonic HC-SR04','Sensors','Distance measurement sensor',20,120,3,'https://images.unsplash.com/photo-1581091226825-a6a2a5aee158?w=800'),
 (8,'Relay Module','Modules','1-channel relay module',20,100,1,'https://images.unsplash.com/photo-1581092795360-fd1ca04f0952?w=800'),
 (9,'SG90 Servo Motor','Motors','Mini servo motor for prototypes',25,150,2,'https://images.unsplash.com/photo-1581092918056-0c4c3acd3789?w=800'),
 (10,'16x2 LCD','Displays','Character LCD display',25,150,2,'https://images.unsplash.com/photo-1518770660439-4636190af475?w=800'),
 (11,'OLED SSD1306','Displays','0.96 inch I2C OLED',30,200,2,'https://images.unsplash.com/photo-1517077304055-6e89abbf09b0?w=800'),
 (12,'Breadboard','Basic Electronics','Solderless prototyping board',15,80,4,'https://images.unsplash.com/photo-1518770660439-4636190af475?w=800')]

def init_db():
 if os.path.exists(DB):
  wb=load_workbook(DB)
  if 'Users' not in wb.sheetnames:
   ws=wb.create_sheet('Users'); ws.append(['UserID','Name','Phone','Email','Password','College','CreatedAt']); wb.save(DB)
  return
 wb=Workbook(); ws=wb.active; ws.title='Products'
 ws.append(['ProductID','Name','Category','Description','PricePerDay','Deposit','Quantity','Available','OwnerID','OwnerType','ImageURL','Status','RentalCount'])
 for p in PRODUCTS: ws.append([*p[:6],p[6],p[6],'BUILDORA','Buildora',p[7],'Active',0])
 ws=wb.create_sheet('Orders'); ws.append(['OrderID','Date','CustomerName','Phone','College','Project','Items','RentalDays','RentalTotal','DepositTotal','GrandTotal','Status','ReturnDue','Commission','OwnerPayout'])
 ws=wb.create_sheet('Owners'); ws.append(['OwnerID','Name','Phone','Email','Status','CommissionRate','TotalEarnings'])
 ws=wb.create_sheet('Returns'); ws.append(['ReturnID','OrderID','Date','Condition','DamageCharge','Status','Notes'])
 ws=wb.create_sheet('Users'); ws.append(['UserID','Name','Phone','Email','Password','College','CreatedAt'])
 wb.save(DB)

def read(sheet):
 wb=load_workbook(DB); ws=wb[sheet]; heads=[c.value for c in ws[1]]
 return [dict(zip(heads,r)) for r in ws.iter_rows(min_row=2,values_only=True) if any(x is not None for x in r)]

def product(pid): return next((p for p in read('Products') if int(p['ProductID'])==int(pid)),None)

def add(sheet,row):
 wb=load_workbook(DB); wb[sheet].append(row); wb.save(DB)

def update_product(pid, **changes):
 wb=load_workbook(DB); ws=wb['Products']; heads={c.value:i+1 for i,c in enumerate(ws[1])}
 for r in range(2,ws.max_row+1):
  if ws.cell(r,heads['ProductID']).value==pid:
   for k,v in changes.items(): ws.cell(r,heads[k]).value=v
   break
 wb.save(DB)

def find_user(phone):
 for u in read('Users'):
  if str(u.get('Phone','')).strip() == str(phone).strip():
   return u
 return None


CSS=r'''
*{box-sizing:border-box}body{margin:0;background:#f6f8fc;color:#172033;font-family:Inter,Arial,sans-serif}a{text-decoration:none;color:inherit}.nav{background:#111c31;color:#fff;display:flex;align-items:center;gap:24px;padding:15px 5%;position:sticky;top:0;z-index:10}.logo{font-size:28px;font-weight:950;letter-spacing:-2px}.logo span{color:#ffd43b}.search{display:flex;flex:1;max-width:650px}.search input{flex:1;padding:14px;border:0;border-radius:5px 0 0 5px;font-size:15px}.search button{width:52px;border:0;background:#fff;border-radius:0 5px 5px 0;font-size:20px}.links{display:flex;gap:22px;font-weight:800}.links a:hover{color:#ffd43b}.cat{background:#fff;border-bottom:1px solid #ddd;padding:16px;text-align:center;display:flex;gap:55px;justify-content:center;font-weight:800;overflow:auto}.hero{max-width:1400px;margin:auto;min-height:510px;padding:70px 7%;display:grid;grid-template-columns:1.1fr .9fr;align-items:center;background:linear-gradient(110deg,#eaf3ff,#fff)}.pill{background:#dbeafe;color:#205bc8;padding:9px 15px;border-radius:25px;font-size:12px;font-weight:900}.hero h1{font-size:76px;line-height:.95;letter-spacing:-5px;margin:22px 0}.hero h1 span{color:#2878ee}.hero p{font-size:19px;line-height:1.6;color:#64748b;max-width:620px}.btn{display:inline-block;padding:13px 20px;border:1px solid #d5dbe5;border-radius:7px;background:#fff;font-weight:850;cursor:pointer}.primary{background:#2878ee;color:#fff;border-color:#2878ee}.actions{display:flex;gap:12px;margin-top:28px}.visual{height:330px;display:grid;place-items:center;position:relative}.board{height:205px;width:300px;background:#17243b;color:#fff;border-radius:22px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;font-size:32px;letter-spacing:5px;transform:rotate(-5deg);box-shadow:0 25px 50px #11182755}.float{position:absolute;background:#fff;padding:15px 22px;border-radius:14px;box-shadow:0 12px 35px #0002;font-weight:900;top:15px;right:20px}.float.two{top:auto;bottom:15px;right:10px}.benefits,.section,.how,.owner,.admin,.cart,.detail{max-width:1320px;margin:auto}.benefits{display:grid;grid-template-columns:repeat(4,1fr);background:#fff}.benefits div{padding:25px;border-right:1px solid #ddd}.benefits small{display:block;color:#64748b;margin-top:5px}.section,.how,.owner,.admin,.cart,.detail{padding:55px 20px}.section h2,.how h2,.owner h2{font-size:36px;margin:8px 0 25px}.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:18px}.card{background:#fff;border:1px solid #e1e5ec;border-radius:12px;overflow:hidden}.pic{height:190px;background:#f1f4f8;position:relative;padding:10px}.pic img{width:100%;height:100%;object-fit:contain}.verified{position:absolute;top:10px;left:10px;background:#e8f8ef;color:#13864d;padding:5px 8px;border-radius:5px;font-size:11px;font-weight:900}.body{padding:17px}.body small{color:#64748b}.body h3{margin:7px 0;font-size:18px}.rating{font-size:13px;color:#f59e0b}.price{font-size:25px;font-weight:950;margin-top:10px}.deposit{font-size:12px;color:#64748b}.full{width:100%;text-align:center;margin-top:8px}.steps{display:grid;grid-template-columns:repeat(4,1fr);gap:15px}.step{background:#fff;padding:24px;border:1px solid #e1e5ec;border-radius:12px}.step i{display:grid;place-items:center;width:38px;height:38px;border-radius:50%;background:#eaf2ff;color:#1769e0;font-style:normal;font-weight:900}.owner{background:#111c31;color:#fff;border-radius:18px;margin-top:20px;margin-bottom:50px;display:flex;justify-content:space-between;align-items:center}.owner p{color:#bac6d9;max-width:700px}.listinghead{display:flex;justify-content:space-between;align-items:end}.filters{display:flex;gap:8px;overflow:auto;margin:25px 0}.filters a{background:#fff;border:1px solid #ddd;padding:10px 16px;border-radius:22px;white-space:nowrap}.filters .active{background:#2878ee;color:#fff}.detail{display:grid;grid-template-columns:1fr 1fr;gap:55px}.detailimg{height:520px;background:#fff;border-radius:16px;display:grid;place-items:center}.detailimg img{max-width:90%;max-height:90%;object-fit:contain}.detail h1,.cart h1,.admin h1{font-size:45px;margin:8px 0}.bigprice{font-size:30px;font-weight:950;margin:20px 0}.box{background:#edf5ff;padding:15px;border-radius:8px;margin:15px 0}.duration{display:flex;gap:8px;margin:10px 0 20px}.duration button{padding:10px 14px;background:#fff;border:1px solid #ddd;border-radius:7px}.duration .sel{background:#2878ee;color:#fff}.cart{display:grid;grid-template-columns:1fr 370px;gap:25px}.cartitem,.fixed-duration{padding:12px 14px;border:1px solid #d7deea;border-radius:10px;background:#f7f9fc;font-weight:700;margin:8px 0 16px}.fixed-duration::before{content:'✓ ';} .checkout,.panel,.stat{background:#fff;border:1px solid #ddd;border-radius:12px;padding:20px;margin:12px 0}.cartitem{display:flex;gap:15px;align-items:center}.cartitem img{width:80px;height:80px;object-fit:contain;background:#f5f7fa}.checkout input,.checkout select,.panel input,.panel textarea{width:100%;padding:12px;margin:6px 0;border:1px solid #d8dee8;border-radius:7px}.summary{display:grid;grid-template-columns:1fr auto;gap:12px;margin:18px 0}.summary strong{font-size:22px}.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:15px}.stat b{display:block;font-size:27px;margin-top:8px}.field{display:flex;flex-direction:column;gap:7px}.field label{font-weight:800;font-size:14px;color:#17233d}.full-field{grid-column:1/-1}.field input,.field select,.field textarea{width:100%;box-sizing:border-box}.rental-note{display:block;color:#667085;font-size:13px;margin:4px 0 8px}.price span{font-size:.55em;color:#667085}.adminGrid{display:grid;grid-template-columns:1fr 1fr;gap:18px}.table{overflow:auto;background:#fff;border:1px solid #ddd;border-radius:12px;margin:20px 0}table{width:100%;border-collapse:collapse;min-width:850px}th,td{text-align:left;padding:12px;border-bottom:1px solid #eee;font-size:13px}th{background:#f7f9fc}td small{display:block;color:#64748b}.status{background:#edf4ff;padding:5px 10px;border-radius:999px;font-weight:800;font-size:12px;display:inline-block;white-space:nowrap;border:1px solid transparent}.status-placed{background:#edf4ff;color:#1d4ed8;border-color:#bfdbfe}.status-confirm,.status-btn.confirm{background:#cfe5d3;color:#14532d;border-color:#96c39f}.status-rented,.status-btn.rented{background:#ff6347;color:#ffffff;border-color:#e04d34}.status-returned,.status-btn.returned{background:#fde047;color:#422006;border-color:#eab308}.status-actions{display:inline-flex;gap:6px;flex-wrap:nowrap;align-items:center}.status-btn{display:inline-flex;align-items:center;gap:4px;padding:6px 10px;border-radius:7px;font-size:12px;font-weight:800;border:1px solid transparent;cursor:pointer;white-space:nowrap;transition:transform .12s ease,box-shadow .12s ease}.status-btn:hover{transform:translateY(-1px);box-shadow:0 3px 8px rgba(17,28,49,.12)}.status-btn.confirm:hover{background:#bde0c4}.status-btn.rented:hover{background:#ea5237}.status-btn.returned:hover{background:#facc15}.status-btn.active{box-shadow:0 0 0 2px #111c31;font-weight:900}.nowrap{white-space:nowrap}tr.row-placed td{background:#f5f8ff}tr.row-confirm td{background:#edf6ef}tr.row-rented td{background:#fff1ee}tr.row-returned td{background:#fefce8}tr.row-placed td:first-child{border-left:4px solid #93c5fd}tr.row-confirm td:first-child{border-left:4px solid #7ab887}tr.row-rented td:first-child{border-left:4px solid #ff6347}tr.row-returned td:first-child{border-left:4px solid #eab308}td.update-cell{background:#ffffff !important;border-left:2px solid #e2e8f0;white-space:nowrap}.tracking-head{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;padding:20px 20px 10px}.tracking-head h2{margin:0}.tracking-summary{display:flex;gap:8px;flex-wrap:wrap}footer{background:#111c31;color:#b8c5d9;padding:50px 7%;display:grid;grid-template-columns:2fr 1fr 1fr 1fr;gap:25px}footer b{color:#fff}.menu{display:none}
@media(max-width:900px){.nav{flex-wrap:wrap}.search{order:3;flex-basis:100%}.links{display:none}.menu{display:block}.hero{grid-template-columns:1fr;padding:50px 25px}.hero h1{font-size:55px}.visual{display:none}.benefits{grid-template-columns:1fr 1fr}.grid{grid-template-columns:1fr 1fr}.steps,.stats{grid-template-columns:1fr 1fr}.detail,.cart,.adminGrid{grid-template-columns:1fr}.checkout{position:static}.owner{display:block;margin:20px}.owner .btn{margin-top:15px}footer{grid-template-columns:1fr 1fr}}
@media(max-width:550px){.grid{gap:10px}.pic{height:145px}.body{padding:12px}.body h3{font-size:15px}.price{font-size:20px}.benefits,.steps,.stats{grid-template-columns:1fr}.hero h1{font-size:47px}.detail h1,.cart h1,.admin h1{font-size:34px}.detailimg{height:350px}.cat{justify-content:flex-start}.owner{padding:25px}.logo{font-size:24px}footer{grid-template-columns:1fr}}
'''

BASE=r'''<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{{title or 'Buildora'}}</title><style>''' + CSS + r'''</style></head><body><header class="nav"><a class="logo" href="/">BUILD<span>ORA</span></a><form class="search" action="/products"><input name="q" placeholder="Search ESP32, Arduino, sensors..." value="{{q or ''}}"><button>⌕</button></form><nav class="links"><a href="/">Home</a><a href="/products">Components</a><a href="/cart">🛒 Cart <b id="count">0</b></a>{% if session.get("customer_id") %}<a href="/account">👤 Account</a>{% else %}<a href="/login">Login</a>{% endif %}</nav><button class="menu" onclick="document.querySelector('.links').style.display='flex'">☰</button></header><div class="cat"><a href="/products">All Components</a><a href="/products?category=Microcontrollers">Microcontrollers</a><a href="/products?category=Sensors">Sensors</a><a href="/products?category=Modules">Modules</a><a href="/products?category=Displays">Displays</a><a href="/products?category=Motors">Motors</a></div>{{body|safe}}<script>window.BUILDORA_LOGGED_IN={{ 'true' if session.get('customer_id') else 'false' }};</script><footer><div><div class="logo">BUILD<span>ORA</span></div><p>Build More. Buy Less.</p></div><div><b>Platform</b><p>Components<br>Rentals<br>WhatsApp Ordering</p></div><div><b>For Owners</b><p>List unused hardware<br>Earn from rentals</p></div><div><b>Support</b><p>Tested hardware<br>Secure returns</p></div></footer><script>function cart(){return JSON.parse(localStorage.getItem('buildora')||'[]')}function save(c){localStorage.setItem('buildora',JSON.stringify(c));document.getElementById('count').textContent=c.reduce((a,b)=>a+b.qty,0)}function add(id,name,package7Price,deposit,image,qty=1){let c=cart(),days=+(localStorage.getItem('buildoraDays')||7),packagePrice=package7Price*(days/7),x=c.find(a=>a.id==id);if(x){x.qty+=qty;x.basePrice=package7Price;x.days=days;x.price=packagePrice;}else c.push({id,name,basePrice:package7Price,price:packagePrice,days,deposit,image,qty});save(c);alert(name+' added to cart');}save(cart());</script></body></html>'''

def page(body,title='',q=''): return render_template_string(BASE,body=body,title=title,q=q)

@app.route('/')
def home():
 ps=[p for p in read('Products') if p['Status']=='Active'][:8]
 cards=''.join(card(p) for p in ps)
 body=f'''<section class="hero"><div><span class="pill">ENGINEERING HARDWARE RENTAL</span><h1>Build More.<br><span>Buy Less.</span></h1><p>Rent Arduino, ESP32, sensors, modules and electronics components for your college projects.</p><div class="actions"><a class="btn primary" href="/products">Explore Components →</a><a class="btn" href="#how">How It Works</a></div></div><div class="visual"><div class="float">⚡ ESP32</div><div class="board">ESP32<small>BUILDORA</small></div><div class="float two">🌱 Sensors</div></div></section><section class="benefits"><div>💰 <b>Save Money</b><small>Rent instead of buying.</small></div><div>⚡ <b>Ready Hardware</b><small>Tested components.</small></div><div>♻️ <b>Reuse</b><small>One component, many projects.</small></div><div>💬 <b>Easy Ordering</b><small>Order through WhatsApp.</small></div></section><section class="section"><span class="pill">POPULAR</span><h2>Most Rented Components</h2><div class="grid">{cards}</div></section><section class="how" id="how"><span class="pill">SIMPLE PROCESS</span><h2>Rent hardware in 4 steps.</h2><div class="steps"><div class="step"><i>1</i><h3>Choose</h3><p>Find your component.</p></div><div class="step"><i>2</i><h3>Add to Cart</h3><p>Select quantity and duration.</p></div><div class="step"><i>3</i><h3>WhatsApp</h3><p>Place the order with Buildora.</p></div><div class="step"><i>4</i><h3>Build & Return</h3><p>Use it and return safely.</p></div></div></section><section class="owner"><div><span class="pill">FOR COMPONENT OWNERS</span><h2>Have unused electronics?</h2><p>List your hardware. Buildora manages the customer relationship, rental and return process. Owner identity stays private.</p></div><a class="btn primary" href="/login">Join Buildora →</a></section>'''
 return page(body,'Buildora — Engineering Hardware Rental')

def card(p):
 return f'''<div class="card"><a href="/product/{p['ProductID']}"><div class="pic"><img src="{p['ImageURL']}" onerror="this.style.display='none'"><span class="verified">✓ Tested</span></div></a><div class="body"><small>{p['Category']}</small><h3>{p['Name']}</h3><div class="rating">★ 4.8 • {'Available' if int(p['Available'])>0 else 'Unavailable'}</div><div class="price">₹{int(p['PricePerDay'])} <small>/ 7 Days</small></div><div class="deposit">₹{int(p['Deposit'])} refundable deposit</div><button class="btn primary full" onclick="add({p['ProductID']},{p['Name']!r},{p['PricePerDay']},{p['Deposit']},{p['ImageURL']!r})">Add to Cart</button></div></div>'''

@app.route('/products')
def products():
 q=request.args.get('q','').lower(); cat=request.args.get('category','')
 ps=[p for p in read('Products') if p['Status']=='Active']
 if q: ps=[p for p in ps if q in str(p['Name']).lower() or q in str(p['Category']).lower() or q in str(p['Description']).lower()]
 if cat: ps=[p for p in ps if p['Category']==cat]
 cats=sorted(set(p['Category'] for p in read('Products')))
 filters='<a class="active" href="/products">All</a>'+''.join(f'<a href="/products?category={c}">{c}</a>' for c in cats)
 body=f'''<section class="section"><div class="listinghead"><div><span class="pill">BUILDORA STORE</span><h1>Engineering Components</h1><p>{len(ps)} components available for rental.</p></div></div><div class="filters">{filters}</div><div class="grid">{''.join(card(p) for p in ps) or '<div class="card"><div class="body"><h2>No components found</h2></div></div>'}</div></section>'''
 return page(body,'Components — Buildora',q)

@app.route('/product/<int:pid>')
def detail(pid):
 p=product(pid)
 if not p:return 'Product not found',404
 body=f'''<section class="detail"><div class="detailimg"><img src="{p['ImageURL']}" onerror="this.style.display='none'"></div><div><span class="pill">{p['Category']}</span><h1>{p['Name']}</h1><div class="rating">★ 4.8 • ✓ Buildora Tested</div><p>{p['Description']}</p><div class="bigprice">₹<span id="price">{int(p['PricePerDay'])}</span> <small>/ 7 Days</small></div><div class="box">Security deposit: <b>₹{int(p['Deposit'])}</b><br><small>Refundable after successful return.</small></div><b>Rental duration</b><div class="duration"><button class="sel" onclick="days=7;calc()">7 Days</button><button onclick="days=14;calc()">14 Days</button><button onclick="days=21;calc()">21 Days</button><button onclick="days=30;calc()">30 Days</button></div><div class="box">Estimated rental: <b id="estimate">₹{int(p['PricePerDay'])*7}</b></div><button class="btn primary" onclick="add({p['ProductID']},{p['Name']!r},{p['PricePerDay']},{p['Deposit']},{p['ImageURL']!r});localStorage.setItem('buildoraDays',days);location='/cart'">Add to Cart</button> <a class="btn" href="/cart">Go to Cart</a><hr><h3>What's included</h3><p>1 × {p['Name']} • Tested before dispatch • Rental support</p><h3>Return</h3><p>Return by the due date in good condition.</p><h3>Datasheet</h3><p>Datasheet / pinout available through Buildora support.</p></div></section><script>let days=7;function calc(){{document.getElementById('estimate').textContent='₹'+Math.round(({p['PricePerDay']}*days)/7);}}</script>'''
 return page(body,f"{p['Name']} — Buildora")

@app.route('/cart')
def cart():
 name = session.get('customer_name','')
 phone = ''
 college = ''
 if session.get('customer_id'):
  u=next((x for x in read('Users') if x['UserID']==session['customer_id']),None)
  if u:
   phone=u.get('Phone','')
   college=u.get('College','')
 logged_in=bool(session.get('customer_id'))
 readonly='readonly' if logged_in else ''
 body=f'''<section class="cart"><div><span class="pill">YOUR RENTAL</span><h1>Shopping Cart</h1><div id="items"></div></div><aside class="checkout"><h2>Order Summary</h2><label>Rental duration</label><small class="rental-note">Buildora rentals are package-only. Choose 7, 14, 21 or 30 Days.</small><select id="days" onchange="setDays(this.value)"><option value="7">7 Days</option><option value="14">14 Days</option><option value="21">21 Days</option><option value="30">30 Days</option></select><div class="summary"><span>Rental Package</span><b id="rent">₹0</b><span>Deposit</span><b id="dep">₹0</b><hr><span>Total</span><strong id="total">₹0</strong></div><h3>Customer Details</h3><input id="name" placeholder="Full name" value="{name}" {readonly}><input id="phone" placeholder="Mobile number" value="{phone}" {readonly}><input id="college" placeholder="College name" value="{college}"><input id="project" placeholder="Project name"><button class="btn primary full" onclick="order()">Place Order on WhatsApp</button><small>Order is saved in Buildora before WhatsApp opens.</small></aside></section><script>function get(){{return JSON.parse(localStorage.getItem('buildora')||'[]')}}function setDays(v){{localStorage.setItem('buildoraDays',v);render()}}function render(){{let c=get(),d=+(localStorage.getItem('buildoraDays')||7),r=0,p=0,e=document.getElementById('items');document.getElementById('days').value=String(d);if(!c.length){{e.innerHTML='<div class="panel"><h2>Your cart is empty</h2><a class="btn primary" href="/products">Browse Components</a></div>';return}}e.innerHTML=c.map(x=>{{let base=+(x.basePrice||x.price),packagePrice=base*(d/7);x.basePrice=base;x.price=packagePrice;x.days=d;r+=packagePrice*x.qty;p+=x.deposit*x.qty;return `<div class="cartitem"><img src="${{x.image}}"><div><h3>${{x.name}}</h3><p>₹${{Math.round(packagePrice)}} / ${{d}} Days × ${{x.qty}}</p><button class="btn" onclick="removeItem(${{x.id}})">Remove</button></div></div>`}}).join('');localStorage.setItem('buildora',JSON.stringify(c));document.getElementById('rent').textContent='₹'+Math.round(r);document.getElementById('dep').textContent='₹'+Math.round(p);document.getElementById('total').textContent='₹'+Math.round(r+p)}}function removeItem(id){{localStorage.setItem('buildora',JSON.stringify(get().filter(x=>x.id!=id)));render();save(get())}}async function order(){{if(!window.BUILDORA_LOGGED_IN){{location='/login?next=/cart';return}}let c=get();if(!c.length){{alert('Cart is empty');return}}render();c=get();let customer={{name:document.getElementById('name').value,phone:document.getElementById('phone').value,college:document.getElementById('college').value,project:document.getElementById('project').value}};if(!customer.name||!customer.phone){{alert('Enter name and phone');return}}let btn=document.querySelector('.checkout .btn.primary');if(btn){{btn.disabled=true;btn.textContent='Creating Order...'}}try{{let res=await fetch('/api/order',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{items:c,customer,days:+document.getElementById('days').value}})}});let raw=await res.text();let x;try{{x=JSON.parse(raw)}}catch(e){{throw new Error('Server error ('+res.status+'). Check the Flask terminal.')}}if(!res.ok||!x.ok){{throw new Error(x.message||'Order failed')}}localStorage.removeItem('buildora');location.assign(x.whatsapp)}}catch(err){{alert(err.message);if(btn){{btn.disabled=false;btn.textContent='Place Order on WhatsApp'}}}}}}render()</script>'''
 return page(body,'Cart — Buildora')


@app.post('/api/order')
def order_api():
 try:
  if not session.get('customer_id'):
   return jsonify(ok=False,message='Please login first'),401

  d=request.get_json(silent=True) or {}
  items=d.get('items',[])
  days=int(d.get('days',7))
  if days not in (7,14,21,30): days=7
  cust=d.get('customer',{}) or {}

  u=next((x for x in read('Users') if x['UserID']==session['customer_id']),None)
  if not u:
   session.clear()
   return jsonify(ok=False,message='Login session expired. Please login again.'),401

  cust={
   'name':u.get('Name',''),
   'phone':u.get('Phone',''),
   'college':u.get('College',''),
   'project':cust.get('project','')
  }

  if not items:
   return jsonify(ok=False,message='Cart is empty.'),400

  rental=0
  deposit=0
  names=[]

  for it in items:
   p=product(it.get('id'))
   if not p:
    continue
   q=max(1,int(it.get('qty',1)))
   rental += float(p['PricePerDay']) * (days / 7) * q
   deposit += float(p['Deposit']) * q
   names.append(f"{p['Name']} x{q}")
   update_product(p['ProductID'], RentalCount=(p['RentalCount'] or 0)+q)

  if not names:
   return jsonify(ok=False,message='No valid products found in cart.'),400

  oid='BLD-'+uuid.uuid4().hex[:7].upper()
  due=(datetime.now()+timedelta(days=days)).strftime('%d-%m-%Y')
  comm=round(rental*COMMISSION,2)
  payout=round(rental-comm,2)
  total=rental+deposit

  add('Orders',[
   oid,datetime.now().strftime('%Y-%m-%d %H:%M'),
   cust.get('name',''),cust.get('phone',''),cust.get('college',''),
   cust.get('project',''),' | '.join(names),days,rental,deposit,total,
   'Order Placed',due,comm,payout
  ])

  message = (
   "Hello Buildora 👋\n\n"
   "New Rental Order\n"
   f"Order ID: {oid}\n"
   f"Customer: {cust.get('name','')}\n"
   f"Phone: {cust.get('phone','')}\n"
   f"College: {cust.get('college','')}\n"
   f"Project: {cust.get('project','')}\n"
   f"Items: {' | '.join(names)}\n"
   f"Rental Days: {days}\n"
   f"Rental: ₹{rental:.0f}\n"
   f"Deposit: ₹{deposit:.0f}\n"
   f"Total: ₹{total:.0f}\n"
   f"Return Due: {due}"
  )

  whatsapp_url='https://wa.me/'+WHATSAPP+'?'+urllib.parse.urlencode({'text':message})
  return jsonify(ok=True,order_id=oid,total=total,due=due,whatsapp=whatsapp_url)

 except Exception as e:
  print("ORDER ERROR:",repr(e))
  return jsonify(ok=False,message='Order could not be created. Check the terminal for the error.'),500


@app.route('/register', methods=['GET','POST'])
def register():
 error=''
 next_url=request.args.get('next','/account')
 if request.method=='POST':
  name=request.form.get('name','').strip(); phone=request.form.get('phone','').strip()
  email=request.form.get('email','').strip(); password=request.form.get('password',''); college=request.form.get('college','').strip()
  if not name or not phone or not password: error='Name, phone and password are required.'
  elif find_user(phone): error='An account with this mobile number already exists.'
  else:
   uid='USR-'+uuid.uuid4().hex[:7].upper()
   add('Users',[uid,name,phone,email,password,college,datetime.now().strftime('%Y-%m-%d %H:%M')])
   session['customer_id']=uid; session['customer_name']=name
   return redirect(next_url)
 body=f"""<section class="admin" style="max-width:520px;margin:60px auto"><div class="panel">
 <span class="pill">BUILDORA ACCOUNT</span><h1>Create Account</h1><p>Save your details and place rentals faster.</p>
 {f"<div class='box' style='color:#b91c1c'>{error}</div>" if error else ""}
 <form method="post"><input name="name" placeholder="Full name" required><input name="phone" placeholder="Mobile number" required>
 <input name="email" type="email" placeholder="Email"><input name="college" placeholder="College name">
 <input name="password" type="password" placeholder="Password" required><button class="btn primary full">Create Account</button></form>
 <p>Already have an account? <a style="color:#1769e0;font-weight:800" href="/login">Login</a></p></div></section>"""
 return page(body,'Create Account — Buildora')

@app.route('/login', methods=['GET','POST'])
def login():
 error=''; next_url=request.args.get('next','/account')
 if request.method=='POST':
  phone=request.form.get('phone','').strip(); password=request.form.get('password',''); u=find_user(phone) or next((x for x in read('Users') if str(x.get('Email','')).strip().lower()==phone.lower()),None)
  if u and str(u.get('Password',''))==password:
   session['customer_id']=u['UserID']; session['customer_name']=u['Name']; return redirect(next_url)
  error='Invalid mobile number or password.'
 body=f"""<section class="admin" style="max-width:520px;margin:60px auto"><div class="panel">
 <span class="pill">WELCOME BACK</span><h1>Customer Login</h1><p>Login to manage rentals and place orders.</p>
 {f"<div class='box' style='color:#b91c1c'>{error}</div>" if error else ""}
 <form method="post"><input name="phone" placeholder="Mobile number or email" required><input name="password" type="password" placeholder="Password" required>
 <button class="btn primary full">Login</button></form>
 <p>New to Buildora? <a style="color:#1769e0;font-weight:800" href="/register">Create an account</a></p></div></section>"""
 return page(body,'Customer Login — Buildora')

@app.route('/logout')
def customer_logout():
 session.pop('customer_id',None); session.pop('customer_name',None); return redirect('/')

ORDER_STATUS_CLASSES={
 'Order Placed':'status-placed',
 'Confirmed':'status-confirm',
 'Rented':'status-rented',
 'Returned':'status-returned',
}

ORDER_ROW_CLASSES={
 'Order Placed':'row-placed',
 'Confirmed':'row-confirm',
 'Rented':'row-rented',
 'Returned':'row-returned',
}

def order_status_badge(status):
 cls=ORDER_STATUS_CLASSES.get(status,'status-placed')
 return f"<span class='status {cls}'>{status}</span>"

def order_action_btn(oid,target,label,cls,current):
 active=' active' if current==target else ''
 prefix='✓ ' if current==target else ''
 return f"<a class='status-btn {cls}{active}' href='/admin/order/{oid}/{target}'>{prefix}{label}</a>"

@app.route('/account')
def account():
 if not session.get('customer_id'): return redirect('/login?next=/account')
 u=next((x for x in read('Users') if x['UserID']==session['customer_id']),None)
 orders=[o for o in read('Orders') if u and str(o.get('Phone',''))==str(u.get('Phone',''))]
 order_html=''.join(f"<div class='cartitem'><div><b>{o['OrderID']}</b><p>{o['Items']}</p><small>Status: {order_status_badge(o['Status'])} • Return due: {o['ReturnDue']}</small></div><strong>₹{int(o['GrandTotal'])}</strong></div>" for o in reversed(orders)) or "<div class='panel'><p>No rentals yet.</p><a class='btn primary' href='/products'>Browse Components</a></div>"
 body=f"""<section class="admin"><span class="pill">MY BUILDORA</span><h1>Hello, {u['Name']} 👋</h1><p>{u.get('College','')}</p>
 <div class="panel"><h2>My Profile</h2><p><b>Mobile:</b> {u['Phone']}</p><p><b>Email:</b> {u.get('Email','')}</p><a class="btn" href="/logout">Logout</a></div>
 <h2>My Rentals</h2>{order_html}</section>"""
 return page(body,'My Account — Buildora')

@app.route(ADMIN_PATH, methods=['GET','POST'])
def admin_login():
    if session.get('buildora_admin_logged_in'):
        return redirect(url_for('admin'))
    error = ''
    if request.method == 'POST':
        username = request.form.get('username','')
        password = request.form.get('password','')
        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session['buildora_admin_logged_in'] = True
            return redirect(request.args.get('next') or url_for('admin'))
        error = 'Invalid username or password'
    body=f'''<section class="admin" style="max-width:520px;margin:70px auto"><div class="panel"><span class="pill">PRIVATE ACCESS</span><h1>Buildora Admin Login</h1><p>Only the Buildora owner can access this control panel.</p>{f'<div class="box" style="color:#b91c1c">{error}</div>' if error else ''}<form method="post"><input name="username" placeholder="Admin username" autocomplete="username" required><input name="password" type="password" placeholder="Admin password" autocomplete="current-password" required><button class="btn primary full" type="submit">Login to Admin</button></form><p><small>Public users cannot see the admin panel link.</small></p></div></section>'''
    return page(body,'Private Admin Login')

@app.route('/admin/logout')
def admin_logout():
    session.pop('buildora_admin_logged_in', None)
    return redirect(url_for('admin_login'))

@app.route('/admin')
@admin_required
def admin():
 ps=read('Products'); orders=read('Orders')
 rev=sum(float(o['RentalTotal'] or 0) for o in orders)
 com=sum(float(o['Commission'] or 0) for o in orders)
 active=sum(o['Status'] in ['Order Placed','Confirmed','Rented'] for o in orders)

 rows=''
 for p in ps:
  toggle='Inactive' if p['Status']=='Active' else 'Active'
  rows += f"""<tr>
  <td>{p['ProductID']}</td>
  <td><b>{p['Name']}</b><small>{p['Category']}</small></td>
  <td>{p['OwnerType']}</td>
  <td>₹{int(p['PricePerDay'])}</td>
  <td>{p['Available']}/{p['Quantity']}</td>
  <td><span class='status'>{p['Status']}</span></td>
  <td><a class='btn' href='/admin/product/{p['ProductID']}/edit'>Edit</a>
      <a href='/admin/product-status/{p['ProductID']}/{toggle}'>{'Disable' if p['Status']=='Active' else 'Enable'}</a></td>
  </tr>"""

 ors=''
 for o in reversed(orders):
  row_cls=ORDER_ROW_CLASSES.get(o.get('Status'),'row-placed')
  actions=''.join([
   order_action_btn(o['OrderID'],'Confirmed','Confirm','confirm',o['Status']),
   order_action_btn(o['OrderID'],'Rented','Rented','rented',o['Status']),
   order_action_btn(o['OrderID'],'Returned','Returned','returned',o['Status']),
  ])
  ors += f"""<tr class='{row_cls}'><td class='nowrap'>{o['OrderID']}</td><td class='nowrap'>{o['CustomerName']}<small>{o['Phone']}</small></td>
  <td>{o['Items']}</td><td class='nowrap'>₹{int(o['GrandTotal'])}</td><td class='nowrap'>{o['ReturnDue']}</td><td>{order_status_badge(o['Status'])}</td>
  <td class='update-cell'><div class='status-actions'>{actions}</div></td></tr>"""
 if not ors:
  ors="<tr><td colspan='7' style='text-align:center;color:#64748b;padding:24px'>No rental orders yet.</td></tr>"

 status_counts={s:sum(1 for o in orders if o.get('Status')==s) for s in ORDER_STATUS_CLASSES}
 tracking_summary=''.join(
  f"<span class='status {cls}'>{s}: {status_counts[s]}</span>"
  for s,cls in ORDER_STATUS_CLASSES.items()
 )

 body=f"""<section class="admin">
 <span class="pill">PRIVATE CONTROL CENTER</span>
 <h1>Buildora Admin</h1>
 <p>Inventory • rental tracking • returns • commission</p>
 <a class="btn" href="/admin/logout">Logout</a>

 <div class="stats">
  <div class="stat"><small>Rental Revenue</small><b>₹{int(rev)}</b></div>
  <div class="stat"><small>Buildora Commission</small><b>₹{int(com)}</b></div>
  <div class="stat"><small>Active Rentals</small><b>{active}</b></div>
  <div class="stat"><small>Products</small><b>{len(ps)}</b></div>
 </div>

 <div class="panel">
  <h2>Add Buildora Component</h2>
  <form method="post" action="/admin/product" class="adminGrid">
   <div class="field"><label>Product Name</label><input name="name" placeholder="e.g. ESP32 DevKit V1" required></div>
   <div class="field"><label>Category</label><input name="category" placeholder="e.g. Microcontrollers" required></div>
   <div class="field"><label>7-Day Rental Package Price (₹)</label><input name="price" type="number" placeholder="e.g. 66" required></div>
   <div class="field"><label>Security Deposit (₹)</label><input name="deposit" type="number" placeholder="e.g. 300" required></div>
   <div class="field"><label>Total Stock / Quantity</label><input name="quantity" type="number" value="1" min="1" required></div>
   <div class="field"><label>Product Image URL</label><input name="image" placeholder="https://..."></div>
   <div class="field full-field"><label>Product Description</label><textarea name="description" placeholder="Describe the component, specifications and usage"></textarea></div>
   <button class="btn primary">Add Component</button>
  </form>
 </div>

 <div class="table">
  <h2 style="padding:20px 20px 0">Products — Edit & Stock Management</h2>
  <table><tr><th>ID</th><th>Product</th><th>Owner</th><th>Price</th><th>Stock</th><th>Status</th><th>Actions</th></tr>{rows}</table>
 </div>

 <div class="table" id="rental-tracking">
  <div class="tracking-head">
   <h2>Rental Tracking</h2>
   <div class="tracking-summary">{tracking_summary}</div>
  </div>
  <table><tr><th>Order</th><th>Customer</th><th>Items</th><th>Total</th><th>Return Due</th><th>Status</th><th>Update</th></tr>{ors}</table>
 </div>
</section>"""
 return page(body,'Admin — Buildora')

@app.route('/admin/product/<int:pid>/edit', methods=['GET','POST'])
@admin_required
def edit_product(pid):
 p=product(pid)
 if not p:return 'Product not found',404
 if request.method=='POST':
  d=request.form
  quantity=max(0,int(d.get('quantity',p['Quantity'])))
  available=max(0,min(quantity,int(d.get('available',p['Available']))))
  update_product(pid, Name=d.get('name',p['Name']), Category=d.get('category',p['Category']),
   Description=d.get('description',p['Description']), PricePerDay=float(d.get('price',p['PricePerDay'])),
   Deposit=float(d.get('deposit',p['Deposit'])), Quantity=quantity, Available=available,
   ImageURL=d.get('image',p['ImageURL']), Status=d.get('status',p['Status']))
  return redirect('/admin')

 body=f"""<section class="admin" style="max-width:800px">
 <span class="pill">EDIT INVENTORY</span><h1>Edit Product</h1>
 <div class="panel"><form method="post">
  <div class="field"><label>Product Name</label><input name="name" value="{p['Name']}" placeholder="Product name" required></div>
  <div class="field"><label>Category</label><input name="category" value="{p['Category']}" placeholder="Category" required></div>
  <div class="field"><label>7-Day Rental Package Price (₹)</label><input name="price" type="number" value="{p['PricePerDay']}" placeholder="Price/day" required></div>
  <div class="field"><label>Security Deposit (₹)</label><input name="deposit" type="number" value="{p['Deposit']}" placeholder="Deposit" required></div>
  <div class="field"><label>Total Stock / Quantity</label><input name="quantity" type="number" min="0" value="{p['Quantity']}" placeholder="Total quantity" required></div>
  <div class="field"><label>Available Stock</label><input name="available" type="number" min="0" value="{p['Available']}" placeholder="Available stock" required></div>
  <div class="field"><label>Product Status</label><select name="status"><option {'selected' if p['Status']=='Active' else ''}>Active</option><option {'selected' if p['Status']=='Inactive' else ''}>Inactive</option><option {'selected' if p['Status']=='Pending' else ''}>Pending</option></select></div>
  <div class="field"><label>Product Image URL</label><input name="image" value="{p['ImageURL']}" placeholder="Image URL"></div>
  <div class="field full-field"><label>Product Description</label><textarea name="description" rows="5" placeholder="Description">{p['Description']}</textarea></div>
  <button class="btn primary">Save Changes</button> <a class="btn" href="/admin">Cancel</a>
 </form></div></section>"""
 return page(body,'Edit Product — Buildora')


@app.route('/admin/product-status/<int:pid>/<status>')
@admin_required
def pstatus(pid,status): update_product(pid,Status=status); return redirect('/admin')
@app.route('/admin/order/<oid>/<status>')
@admin_required
def ostatus(oid,status):
 if status not in ORDER_STATUS_CLASSES:
  return redirect('/admin#rental-tracking')
 wb=load_workbook(DB);ws=wb['Orders']; heads={c.value:i+1 for i,c in enumerate(ws[1])}
 for r in range(2,ws.max_row+1):
  if ws.cell(r,heads['OrderID']).value==oid: ws.cell(r,heads['Status']).value=status; break
 wb.save(DB); return redirect('/admin#rental-tracking')

if __name__=='__main__':
 init_db(); app.run(debug=True,host='0.0.0.0',port=5000)
