import React, { useMemo, useState } from "react";
import { createRoot } from "react-dom/client";
import {
  Plus, Pencil, Trash2, Copy, X, Search, Download, ImagePlus, PackageCheck,
  Eye, Archive, Clock, Star, Users, FileText, Mail, Upload, Filter, CheckCircle,
  XCircle, RefreshCcw, History, Truck, FileSpreadsheet, Zap
} from "lucide-react";
import * as XLSX from "xlsx";
import "./styles.css";

const defaultPhotos = {
  Copper: "https://images.unsplash.com/photo-1615531098611-39f813d8cb40?auto=format&fit=crop&w=1200&q=80",
  Aluminum: "https://images.unsplash.com/photo-1604335399105-a0c585fd81a1?auto=format&fit=crop&w=1200&q=80",
  Brass: "https://images.unsplash.com/photo-1518709268805-4e9042af2176?auto=format&fit=crop&w=1200&q=80",
  Wire: "https://images.unsplash.com/photo-1558618666-fcd25c85cd64?auto=format&fit=crop&w=1200&q=80"
};

const initialCustomers = [
  { id: 1, company: "ABC Metals", contact: "Mike Buyer", email: "buyer@abc.com", phone: "248-555-0140", status: "Approved", terms: "Net 7", creditLimit: 50000, preferred: "Copper, Wire" },
  { id: 2, company: "XYZ Recycling", contact: "Sarah Kim", email: "buyer@xyz.com", phone: "313-555-0199", status: "Approved", terms: "COD", creditLimit: 25000, preferred: "Aluminum, Brass" },
  { id: 3, company: "Premier Metals", contact: "Tom Davis", email: "tom@premier.com", phone: "586-555-0122", status: "Pending", terms: "Review", creditLimit: 0, preferred: "Copper" }
];

const initialInventory = [
  {
    id: 1024, inventoryNo: "INV-1024", category: "Copper", material: "Bare Bright Copper", grade: "Bare Bright",
    weight: 25000, location: "Detroit, MI", closeDate: "Friday 3:00 PM", status: "Open", targetPrice: 3.65,
    pickupNotes: "Dock pickup available 8am–3pm. Buyer responsible for freight.",
    internalNotes: "Priority lot. Check customer credit before award.",
    attachments: "Scale ticket.pdf\nInspection photos.zip",
    description: "Clean bare bright copper. No attachments. Free of steel, lead, aluminum, or plastic.",
    mainPhoto: defaultPhotos.Copper, photoUrls: [defaultPhotos.Copper, defaultPhotos.Copper],
    createdAt: "Today", views: 42, watched: true
  },
  {
    id: 2021, inventoryNo: "INV-2021", category: "Aluminum", material: "Aluminum Wheels", grade: "Auto Cast",
    weight: 7200, location: "Cleveland, OH", closeDate: "Wednesday 4:00 PM", status: "Open", targetPrice: 0.78,
    pickupNotes: "Truckload lot. Appointment required.",
    internalNotes: "Confirm final tare weight.",
    attachments: "Manifest.pdf",
    description: "Truckload lot of aluminum wheels. Sorted and ready for pickup.",
    mainPhoto: defaultPhotos.Aluminum, photoUrls: [defaultPhotos.Aluminum],
    createdAt: "Yesterday", views: 18, watched: false
  },
  {
    id: 3011, inventoryNo: "INV-3011", category: "Brass", material: "Brass Turnings", grade: "Mixed Brass",
    weight: 5500, location: "Milwaukee, WI", closeDate: "Thursday 10:00 AM", status: "Open", targetPrice: 2.05,
    pickupNotes: "Loose turnings. Flatbed or roll-off recommended.",
    internalNotes: "Good candidate for counteroffer.",
    attachments: "",
    description: "Loose brass turnings. Buyer responsible for freight.",
    mainPhoto: defaultPhotos.Brass, photoUrls: [defaultPhotos.Brass],
    createdAt: "Yesterday", views: 13, watched: false
  },
  {
    id: 4012, inventoryNo: "INV-4012", category: "Wire", material: "Insulated Copper Wire", grade: "ICW",
    weight: 9800, location: "Detroit, MI", closeDate: "Friday 1:00 PM", status: "Draft", targetPrice: 1.32,
    pickupNotes: "Staged indoors.",
    internalNotes: "Needs better photos before going live.",
    attachments: "",
    description: "Mixed insulated copper wire available for bid.",
    mainPhoto: defaultPhotos.Wire, photoUrls: [defaultPhotos.Wire],
    createdAt: "Today", views: 0, watched: false
  }
];

const initialBids = [
  { id: 1, lotId: 1024, material: "Bare Bright Copper", company: "ABC Metals", email: "buyer@abc.com", phone: "248-555-0140", price: 3.72, weightChoice: "All", desiredWeight: 25000, notes: "Can pick up tomorrow.", status: "New", submittedAt: "Today 10:32 AM" },
  { id: 2, lotId: 3011, material: "Brass Turnings", company: "XYZ Recycling", email: "buyer@xyz.com", phone: "313-555-0199", price: 2.11, weightChoice: "Custom", desiredWeight: 3000, notes: "Need pictures before pickup.", status: "Under Review", submittedAt: "Today 9:15 AM" }
];

const auditSeed = [
  "Created INV-1024 Bare Bright Copper",
  "ABC Metals submitted bid on INV-1024",
  "Created customer XYZ Recycling",
  "Updated status for INV-4012 to Draft"
];

function currency(v) { return `$${Number(v || 0).toFixed(2)}`; }
function number(v) { return Number(v || 0).toLocaleString(); }
function todayStamp() { return new Date().toLocaleString(); }
function id() { return Date.now(); }

function blankLot(category = "Copper") {
  return {
    id: id(),
    inventoryNo: `INV-${String(id()).slice(-5)}`,
    category,
    material: "",
    grade: "",
    weight: 0,
    location: "Detroit, MI",
    closeDate: "",
    status: "Draft",
    targetPrice: 0,
    pickupNotes: "",
    internalNotes: "",
    attachments: "",
    description: "",
    mainPhoto: defaultPhotos[category],
    photoUrls: [defaultPhotos[category]],
    createdAt: "Today",
    views: 0,
    watched: false
  };
}

function App() {
  const [loggedIn, setLoggedIn] = useState(false);
  const [role, setRole] = useState("admin");
  const [view, setView] = useState("dashboard");
  const [inventory, setInventory] = useState(initialInventory);
  const [customers, setCustomers] = useState(initialCustomers);
  const [bids, setBids] = useState(initialBids);
  const [audit, setAudit] = useState(auditSeed);
  const [selectedLot, setSelectedLot] = useState(initialInventory[0]);
  const [editingLot, setEditingLot] = useState(null);
  const [quickLot, setQuickLot] = useState(false);
  const [filters, setFilters] = useState({ category: "All", status: "All", query: "", sort: "Newest" });
  const [bidWeightChoice, setBidWeightChoice] = useState("All");

  const filteredInventory = useMemo(() => {
    let rows = inventory.filter((lot) => {
      const categoryOk = filters.category === "All" || lot.category === filters.category;
      const statusOk = filters.status === "All" || lot.status === filters.status;
      const queryOk = `${lot.inventoryNo} ${lot.material} ${lot.grade} ${lot.location} ${lot.status}`.toLowerCase().includes(filters.query.toLowerCase());
      return categoryOk && statusOk && queryOk;
    });

    if (filters.sort === "Weight High") rows = [...rows].sort((a, b) => b.weight - a.weight);
    if (filters.sort === "Weight Low") rows = [...rows].sort((a, b) => a.weight - b.weight);
    if (filters.sort === "Closing Soon") rows = [...rows].sort((a, b) => String(a.closeDate).localeCompare(String(b.closeDate)));
    if (filters.sort === "Newest") rows = [...rows].sort((a, b) => b.id - a.id);

    return rows;
  }, [inventory, filters]);

  function log(message) {
    setAudit((current) => [`${todayStamp()}: ${message}`, ...current].slice(0, 30));
  }

  function saveLot(lot) {
    const clean = {
      ...lot,
      weight: Number(lot.weight || 0),
      targetPrice: Number(lot.targetPrice || 0),
      mainPhoto: lot.mainPhoto || defaultPhotos[lot.category] || defaultPhotos.Copper,
      photoUrls: lot.photoUrls?.length ? lot.photoUrls : [lot.mainPhoto || defaultPhotos[lot.category] || defaultPhotos.Copper]
    };

    const exists = inventory.some((item) => item.id === clean.id);
    setInventory((current) => exists ? current.map((item) => item.id === clean.id ? clean : item) : [clean, ...current]);
    if (selectedLot?.id === clean.id) setSelectedLot(clean);
    log(`${exists ? "Updated" : "Created"} ${clean.inventoryNo} ${clean.material || "Untitled Lot"}`);
    setEditingLot(null);
    setQuickLot(false);
    setRole("admin");
    setView("admin");
  }

  function deleteLot(lot) {
    if (!confirm(`Delete ${lot.inventoryNo}? Use Archive instead if you may need history later.`)) return;
    setInventory((current) => current.filter((item) => item.id !== lot.id));
    log(`Deleted ${lot.inventoryNo}`);
  }

  function archiveLot(lot) {
    setInventory((current) => current.map((item) => item.id === lot.id ? { ...item, status: "Archived" } : item));
    log(`Archived ${lot.inventoryNo}`);
  }

  function duplicateLot(lot) {
    const copy = { ...lot, id: id(), inventoryNo: `INV-${String(id()).slice(-5)}`, material: `${lot.material} Copy`, status: "Draft", views: 0 };
    setInventory((current) => [copy, ...current]);
    log(`Duplicated ${lot.inventoryNo} as ${copy.inventoryNo}`);
  }

  function updateLotStatus(lot, status) {
    setInventory((current) => current.map((item) => item.id === lot.id ? { ...item, status } : item));
    log(`Changed ${lot.inventoryNo} status to ${status}`);
  }

  function openLot(lot) {
    const updated = { ...lot, views: lot.views + 1 };
    setSelectedLot(updated);
    setInventory((current) => current.map((item) => item.id === lot.id ? updated : item));
    setView("detail");
  }

  function submitBid(e, lot) {
    e.preventDefault();
    const form = new FormData(e.currentTarget);
    const weightChoice = form.get("weightChoice");
    const bid = {
      id: id(),
      lotId: lot.id,
      material: lot.material,
      company: form.get("company"),
      email: form.get("email"),
      phone: form.get("phone"),
      price: Number(form.get("price")),
      weightChoice,
      desiredWeight: weightChoice === "All" ? lot.weight : Number(form.get("desiredWeight") || 0),
      notes: form.get("notes"),
      status: "New",
      submittedAt: todayStamp()
    };
    setBids((current) => [bid, ...current]);
    log(`${bid.company} submitted bid on ${lot.inventoryNo}`);
    alert("Bid submitted in prototype mode. Next step is database storage + email confirmations.");
    e.currentTarget.reset();
  }

  function setBidStatus(bidId, status) {
    setBids((current) => current.map((bid) => bid.id === bidId ? { ...bid, status } : bid));
    log(`Bid ${bidId} marked ${status}`);
  }

  function exportBids() {
    const rows = bids.map((bid) => ({
      "Bid ID": bid.id,
      "Lot ID": bid.lotId,
      Material: bid.material,
      Company: bid.company,
      Email: bid.email,
      Phone: bid.phone,
      "Bid Price / lb": bid.price,
      "Weight Choice": bid.weightChoice,
      "Desired Weight": bid.desiredWeight,
      Notes: bid.notes,
      Status: bid.status,
      Submitted: bid.submittedAt
    }));
    const sheet = XLSX.utils.json_to_sheet(rows);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Bids");
    XLSX.writeFile(book, "metalco-bid-report.xlsx");
  }

  function exportInventory() {
    const rows = inventory.map((lot) => ({
      InventoryNo: lot.inventoryNo,
      Category: lot.category,
      Material: lot.material,
      Grade: lot.grade,
      Weight: lot.weight,
      Location: lot.location,
      Status: lot.status,
      CloseDate: lot.closeDate,
      TargetPrice: lot.targetPrice,
      Description: lot.description,
      PickupNotes: lot.pickupNotes,
      InternalNotes: lot.internalNotes
    }));
    const sheet = XLSX.utils.json_to_sheet(rows);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Inventory");
    XLSX.writeFile(book, "metalco-inventory.xlsx");
  }

  if (!loggedIn) return <Login role={role} setRole={setRole} setLoggedIn={setLoggedIn} />;

  return (
    <div className="app">
      <aside className="sidebar">
        <div>
          <div className="logo"><span>METAL</span>CO</div>
          <p>Trading Portal</p>
        </div>

        <nav>
          <NavButton active={view === "dashboard"} onClick={() => setView("dashboard")}>Dashboard</NavButton>
          <NavButton active={view === "inventory"} onClick={() => setView("inventory")}>Inventory</NavButton>
          <NavButton active={view === "admin"} onClick={() => { setRole("admin"); setView("admin"); }}>Admin</NavButton>
          <NavButton active={view === "bids"} onClick={() => setView("bids")}>Bids</NavButton>
          <NavButton active={view === "customers"} onClick={() => setView("customers")}>Customers</NavButton>
          <NavButton active={view === "reports"} onClick={() => setView("reports")}>Reports</NavButton>
        </nav>

        <div className="sidebarBottom">
          <label>Mode</label>
          <select value={role} onChange={(e) => setRole(e.target.value)}>
            <option value="buyer">Buyer</option>
            <option value="admin">Admin</option>
          </select>
          <button onClick={() => setLoggedIn(false)}>Logout</button>
        </div>
      </aside>

      <main className="main">
        {view === "dashboard" && <Dashboard inventory={inventory} bids={bids} customers={customers} audit={audit} setView={setView} setFilters={setFilters} />}
        {view === "inventory" && <Inventory inventory={filteredInventory} filters={filters} setFilters={setFilters} role={role} openLot={openLot} setEditingLot={setEditingLot} setQuickLot={setQuickLot} />}
        {view === "detail" && selectedLot && <LotDetail lot={selectedLot} role={role} submitBid={submitBid} bidWeightChoice={bidWeightChoice} setBidWeightChoice={setBidWeightChoice} setEditingLot={setEditingLot} />}
        {view === "admin" && <Admin inventory={inventory} bids={bids} setEditingLot={setEditingLot} setQuickLot={setQuickLot} deleteLot={deleteLot} duplicateLot={duplicateLot} updateLotStatus={updateLotStatus} archiveLot={archiveLot} exportInventory={exportInventory} />}
        {view === "bids" && <Bids bids={bids} setBidStatus={setBidStatus} exportBids={exportBids} />}
        {view === "customers" && <Customers customers={customers} setCustomers={setCustomers} />}
        {view === "reports" && <Reports inventory={inventory} bids={bids} customers={customers} audit={audit} exportBids={exportBids} exportInventory={exportInventory} />}
      </main>

      {editingLot && <InventoryEditor lot={editingLot} onClose={() => setEditingLot(null)} onSave={saveLot} full />}
      {quickLot && <QuickCreateLot onClose={() => setQuickLot(false)} onSave={saveLot} />}
    </div>
  );
}

function Login({ role, setRole, setLoggedIn }) {
  return (
    <div className="login">
      <section>
        <div className="loginBrand"><span>METAL</span>CO</div>
        <h1>Private inventory, auction, and bidding portal for metal trading.</h1>
        <p>Manage lots, buyers, bids, photos, reports, and inventory workflow from one place.</p>
      </section>
      <form className="loginCard" onSubmit={(e) => { e.preventDefault(); setLoggedIn(true); }}>
        <h2>Portal Login</h2>
        <p>Demo mode: enter anything and continue.</p>
        <label>Email</label><input placeholder="buyer@company.com" />
        <label>Password</label><input type="password" placeholder="Password" />
        <label>View As</label>
        <select value={role} onChange={(e) => setRole(e.target.value)}><option value="admin">Admin</option><option value="buyer">Buyer</option></select>
        <button>Login</button>
      </form>
    </div>
  );
}

function Dashboard({ inventory, bids, customers, audit, setView, setFilters }) {
  const categories = ["Copper", "Aluminum", "Brass", "Wire"];
  return (
    <>
      <Header title="Dashboard" subtitle="A practical operating view for inventory, customers, and bid activity." />
      <section className="stats">
        <Card title="Open Lots" value={inventory.filter((x) => x.status === "Open").length} />
        <Card title="Total Weight" value={`${number(inventory.reduce((s, x) => s + Number(x.weight || 0), 0))} lbs`} />
        <Card title="Submitted Bids" value={bids.length} />
        <Card title="Approved Customers" value={customers.filter((x) => x.status === "Approved").length} />
      </section>

      <section className="categoryGrid">
        {categories.map((cat) => (
          <button key={cat} className="categoryCard" onClick={() => { setFilters((f) => ({ ...f, category: cat })); setView("inventory"); }}>
            <img src={defaultPhotos[cat]} alt={cat} />
            <h3>{cat}</h3>
            <p>{inventory.filter((x) => x.category === cat && x.status === "Open").length} open lots</p>
          </button>
        ))}
      </section>

      <section className="twoColumn section">
        <div className="panel">
          <h2>Closing Soon</h2>
          <table><tbody>{inventory.filter((x) => x.status === "Open").slice(0, 5).map((lot) => <tr key={lot.id}><td>{lot.inventoryNo}</td><td>{lot.material}</td><td>{lot.closeDate || "TBD"}</td></tr>)}</tbody></table>
        </div>
        <div className="panel">
          <h2>Audit Log</h2>
          <div className="audit">{audit.slice(0, 6).map((item, i) => <p key={i}><History size={14} /> {item}</p>)}</div>
        </div>
      </section>
    </>
  );
}

function Inventory({ inventory, filters, setFilters, role, openLot, setEditingLot, setQuickLot }) {
  return (
    <>
      <Header title="Inventory" subtitle="Search, filter, view, and bid on available metal lots." />
      <Toolbar filters={filters} setFilters={setFilters}>
        {role === "admin" && <button className="primary" onClick={() => setQuickLot(true)}><Zap size={16} /> Quick Create</button>}
      </Toolbar>
      <section className="inventoryGrid">
        {inventory.map((lot) => (
          <article className="lotCard" key={lot.id}>
            <div className="photo">
              <img src={lot.mainPhoto} alt={lot.material} />
              <span className={`badge ${lot.status.toLowerCase()}`}>{lot.status}</span>
              {lot.watched && <span className="watch"><Star size={14} /> Watched</span>}
            </div>
            <div className="lotBody">
              <h2>{lot.material || "Untitled Lot"}</h2>
              <p className="muted">{lot.inventoryNo} • {lot.grade} • {lot.location}</p>
              <p>{lot.description}</p>
              <div className="facts">
                <div><span>Weight</span><b>{number(lot.weight)} lbs</b></div>
                <div><span>Target</span><b>{currency(lot.targetPrice)}/lb</b></div>
                <div><span>Closes</span><b>{lot.closeDate || "TBD"}</b></div>
              </div>
              <div className="actions">
                <button onClick={() => openLot(lot)}><Eye size={15} /> View / Bid</button>
                {role === "admin" && <button onClick={() => setEditingLot(lot)}><Pencil size={15} /> Edit</button>}
              </div>
            </div>
          </article>
        ))}
      </section>
    </>
  );
}

function LotDetail({ lot, role, submitBid, bidWeightChoice, setBidWeightChoice, setEditingLot }) {
  const attachments = String(lot.attachments || "").split("\n").filter(Boolean);
  return (
    <>
      <Header title={lot.material} subtitle={`${lot.inventoryNo} • ${lot.grade} • ${lot.location}`} />
      <section className="detail">
        <div>
          <img className="heroPhoto" src={lot.mainPhoto} alt={lot.material} />
          <div className="thumbs">{lot.photoUrls.map((url, i) => <img src={url} key={i} alt="" />)}</div>

          <div className="panel">
            <div className="panelHead"><h2>Lot Details</h2>{role === "admin" && <button onClick={() => setEditingLot(lot)}><Pencil size={16}/> Edit Lot</button>}</div>
            <table><tbody>
              <Row label="Inventory #" value={lot.inventoryNo} />
              <Row label="Category" value={lot.category} />
              <Row label="Grade" value={lot.grade} />
              <Row label="Weight" value={`${number(lot.weight)} lbs`} />
              <Row label="Location" value={lot.location} />
              <Row label="Closes" value={lot.closeDate || "TBD"} />
              <Row label="Pickup / Freight" value={lot.pickupNotes} />
              <Row label="Description" value={lot.description} />
              {role === "admin" && <Row label="Internal Notes" value={lot.internalNotes || "None"} />}
            </tbody></table>
          </div>

          <div className="panel">
            <h2>Attachments</h2>
            {attachments.length ? attachments.map((file, i) => <p className="fileLine" key={i}><FileText size={16}/> {file}</p>) : <p className="muted">No attachments yet.</p>}
          </div>
        </div>

        <form className="bidPanel" onSubmit={(e) => submitBid(e, lot)}>
          <h2>Place Bid</h2>
          <label>Company</label><input name="company" placeholder="ABC Metals" required />
          <label>Email</label><input name="email" type="email" placeholder="buyer@company.com" required />
          <label>Phone</label><input name="phone" placeholder="248-555-0140" />
          <label>Bid Price per lb</label><input name="price" type="number" step="0.01" placeholder={currency(lot.targetPrice)} required />
          <label>Desired Weight</label>
          <div className="radioRow">
            <label><input type="radio" name="weightChoice" value="All" checked={bidWeightChoice === "All"} onChange={() => setBidWeightChoice("All")} /> All available</label>
            <label><input type="radio" name="weightChoice" value="Custom" checked={bidWeightChoice === "Custom"} onChange={() => setBidWeightChoice("Custom")} /> Or custom lbs</label>
          </div>
          {bidWeightChoice === "Custom" && <input name="desiredWeight" type="number" placeholder={`Max ${number(lot.weight)} lbs`} />}
          <label>Notes / Conditions</label><textarea name="notes" placeholder="Pickup timing, freight terms, conditions..." />
          <button className="primary"><Mail size={16}/> Submit Bid</button>
          <p className="muted small">Prototype mode. In production this will save, email your team, and confirm with the buyer.</p>
        </form>
      </section>
    </>
  );
}

function Admin({ inventory, bids, setEditingLot, setQuickLot, deleteLot, duplicateLot, updateLotStatus, archiveLot, exportInventory }) {
  return (
    <>
      <Header title="Admin Inventory Manager" subtitle="Add, edit, archive, duplicate, close, sell, and manage every lot." />
      <section className="toolbar">
        <button className="primary" onClick={() => setQuickLot(true)}><Zap size={16}/> Quick Create Lot</button>
        <button onClick={() => setEditingLot(blankLot())}><Plus size={16}/> Full Create</button>
        <button onClick={exportInventory}><FileSpreadsheet size={16}/> Export Inventory</button>
      </section>

      <section className="panel tablePanel">
        <table>
          <thead><tr><th>Photo</th><th>Inventory</th><th>Material</th><th>Weight</th><th>Status</th><th>Views</th><th>Actions</th></tr></thead>
          <tbody>
            {inventory.map((lot) => (
              <tr key={lot.id}>
                <td><img className="tablePhoto" src={lot.mainPhoto} alt="" /></td>
                <td><b>{lot.inventoryNo}</b><br/><span className="muted">{lot.createdAt}</span></td>
                <td><b>{lot.material || "Untitled Lot"}</b><br/><span className="muted">{lot.category} • {lot.grade}</span></td>
                <td>{number(lot.weight)} lbs</td>
                <td><span className={`badge ${lot.status.toLowerCase()}`}>{lot.status}</span></td>
                <td>{lot.views}</td>
                <td><div className="actions">
                  <button onClick={() => setEditingLot(lot)}>Edit</button>
                  <button onClick={() => duplicateLot(lot)}>Duplicate</button>
                  <button onClick={() => updateLotStatus(lot, lot.status === "Open" ? "Sold" : "Open")}>{lot.status === "Open" ? "Sold" : "Open"}</button>
                  <button onClick={() => archiveLot(lot)}><Archive size={15}/> Archive</button>
                  <button className="danger" onClick={() => deleteLot(lot)}><Trash2 size={15}/> Delete</button>
                </div></td>
              </tr>
            ))}
          </tbody>
        </table>
      </section>
    </>
  );
}

function Bids({ bids, setBidStatus, exportBids }) {
  return (
    <>
      <Header title="Bid Management" subtitle="Review, accept, reject, counter, award, and export customer bids." />
      <section className="toolbar"><button className="primary" onClick={exportBids}><Download size={16}/> Export Today's Bids</button></section>
      <section className="panel tablePanel">
        <table>
          <thead><tr><th>Lot</th><th>Company</th><th>Bid</th><th>Weight</th><th>Status</th><th>Actions</th></tr></thead>
          <tbody>{bids.map((bid) => (
            <tr key={bid.id}>
              <td>#{bid.lotId}<br/><span className="muted">{bid.material}</span></td>
              <td><b>{bid.company}</b><br/><span className="muted">{bid.email} • {bid.phone}</span></td>
              <td><b>{currency(bid.price)}/lb</b></td>
              <td>{number(bid.desiredWeight)} lbs<br/><span className="muted">{bid.weightChoice}</span></td>
              <td><span className="badge">{bid.status}</span></td>
              <td><div className="actions">
                <button onClick={() => setBidStatus(bid.id, "Accepted")}><CheckCircle size={15}/> Accept</button>
                <button onClick={() => setBidStatus(bid.id, "Rejected")}><XCircle size={15}/> Reject</button>
                <button onClick={() => setBidStatus(bid.id, "Countered")}><RefreshCcw size={15}/> Counter</button>
                <button onClick={() => setBidStatus(bid.id, "Awarded")}>Award</button>
              </div></td>
            </tr>
          ))}</tbody>
        </table>
      </section>
    </>
  );
}

function Customers({ customers, setCustomers }) {
  function addCustomer() {
    setCustomers((current) => [{ id: id(), company: "New Customer", contact: "", email: "", phone: "", status: "Pending", terms: "Review", creditLimit: 0, preferred: "" }, ...current]);
  }
  return (
    <>
      <Header title="Customer Accounts" subtitle="Track approved buyers, contacts, terms, preferences, and status." />
      <section className="toolbar"><button className="primary" onClick={addCustomer}><Users size={16}/> Add Customer</button></section>
      <section className="panel tablePanel">
        <table><thead><tr><th>Company</th><th>Contact</th><th>Status</th><th>Terms</th><th>Credit Limit</th><th>Preferred Materials</th></tr></thead>
        <tbody>{customers.map((c) => <tr key={c.id}><td><b>{c.company}</b></td><td>{c.contact}<br/><span className="muted">{c.email} • {c.phone}</span></td><td><span className="badge">{c.status}</span></td><td>{c.terms}</td><td>{currency(c.creditLimit)}</td><td>{c.preferred}</td></tr>)}</tbody></table>
      </section>
    </>
  );
}

function Reports({ inventory, bids, customers, audit, exportBids, exportInventory }) {
  const totalBidValue = bids.reduce((sum, bid) => sum + bid.price * bid.desiredWeight, 0);
  return (
    <>
      <Header title="Reports" subtitle="Bid exports, inventory exports, activity, and operational reporting." />
      <section className="stats">
        <Card title="Estimated Bid Value" value={currency(totalBidValue)} />
        <Card title="Most Viewed Lot" value={inventory.sort((a,b)=>b.views-a.views)[0]?.inventoryNo || "N/A"} />
        <Card title="Customer Count" value={customers.length} />
        <Card title="Archived/Sold" value={inventory.filter((x) => ["Archived", "Sold", "Closed"].includes(x.status)).length} />
      </section>
      <section className="toolbar">
        <button className="primary" onClick={exportBids}><Download size={16}/> Export Bid Report</button>
        <button onClick={exportInventory}><Download size={16}/> Export Inventory Report</button>
      </section>
      <section className="twoColumn">
        <div className="panel"><h2>Production Next Steps</h2><p><b>V1.1:</b> Database storage for real inventory and bids.</p><p><b>V1.2:</b> Real photo/PDF uploads.</p><p><b>V1.3:</b> Email notifications and buyer confirmations.</p></div>
        <div className="panel"><h2>Audit Log</h2><div className="audit">{audit.map((item,i)=><p key={i}><History size={14}/> {item}</p>)}</div></div>
      </section>
    </>
  );
}

function Toolbar({ filters, setFilters, children }) {
  return (
    <section className="toolbar">
      <div className="searchBox"><Search size={16}/><input value={filters.query} onChange={(e) => setFilters((f) => ({...f, query: e.target.value}))} placeholder="Search material, grade, location, inventory #..." /></div>
      <select value={filters.category} onChange={(e) => setFilters((f) => ({...f, category: e.target.value}))}><option>All</option><option>Copper</option><option>Aluminum</option><option>Brass</option><option>Wire</option></select>
      <select value={filters.status} onChange={(e) => setFilters((f) => ({...f, status: e.target.value}))}><option>All</option><option>Open</option><option>Draft</option><option>Closed</option><option>Sold</option><option>Archived</option></select>
      <select value={filters.sort} onChange={(e) => setFilters((f) => ({...f, sort: e.target.value}))}><option>Newest</option><option>Closing Soon</option><option>Weight High</option><option>Weight Low</option></select>
      {children}
    </section>
  );
}

function InventoryEditor({ lot, onClose, onSave, full }) {
  const [draft, setDraft] = useState({ ...lot, photoText: (lot.photoUrls || []).join("\n") });
  function update(field, value) {
    const next = { ...draft, [field]: value };
    if (field === "category" && (!draft.mainPhoto || Object.values(defaultPhotos).includes(draft.mainPhoto))) {
      next.mainPhoto = defaultPhotos[value];
      next.photoText = defaultPhotos[value];
    }
    setDraft(next);
  }
  function save(e) {
    e.preventDefault();
    const urls = draft.photoText.split("\n").map((x) => x.trim()).filter(Boolean);
    const main = draft.mainPhoto || defaultPhotos[draft.category];
    onSave({ ...draft, mainPhoto: main, photoUrls: urls.includes(main) ? urls : [main, ...urls] });
  }
  return (
    <div className="modalBackdrop">
      <form className="modal" onSubmit={save}>
        <div className="modalHead"><h2>{draft.material ? "Edit Inventory Lot" : "Add Inventory Lot"}</h2><button type="button" onClick={onClose}><X size={18}/></button></div>
        <div className="two"><Field label="Inventory #"><input value={draft.inventoryNo} onChange={(e)=>update("inventoryNo", e.target.value)} /></Field><Field label="Material"><input value={draft.material} onChange={(e)=>update("material", e.target.value)} required /></Field></div>
        <div className="two"><Field label="Category"><select value={draft.category} onChange={(e)=>update("category", e.target.value)}><option>Copper</option><option>Aluminum</option><option>Brass</option><option>Wire</option></select></Field><Field label="Grade"><input value={draft.grade} onChange={(e)=>update("grade", e.target.value)} required /></Field></div>
        <div className="two"><Field label="Weight lbs"><input type="number" value={draft.weight} onChange={(e)=>update("weight", e.target.value)} /></Field><Field label="Target Price / lb"><input type="number" step="0.01" value={draft.targetPrice} onChange={(e)=>update("targetPrice", e.target.value)} /></Field></div>
        <div className="two"><Field label="Location"><input value={draft.location} onChange={(e)=>update("location", e.target.value)} /></Field><Field label="Status"><select value={draft.status} onChange={(e)=>update("status", e.target.value)}><option>Open</option><option>Draft</option><option>Closed</option><option>Sold</option><option>Archived</option></select></Field></div>
        <Field label="Close Date / Time"><input value={draft.closeDate} onChange={(e)=>update("closeDate", e.target.value)} placeholder="Friday 3:00 PM" /></Field>
        <Field label="Description"><textarea rows="4" value={draft.description} onChange={(e)=>update("description", e.target.value)} /></Field>
        <Field label="Pickup / Freight Notes"><textarea rows="3" value={draft.pickupNotes} onChange={(e)=>update("pickupNotes", e.target.value)} /></Field>
        <Field label="Internal Notes - Admin Only"><textarea rows="3" value={draft.internalNotes} onChange={(e)=>update("internalNotes", e.target.value)} /></Field>
        <Field label="Attachments / PDFs - Names for Prototype"><textarea rows="3" value={draft.attachments} onChange={(e)=>update("attachments", e.target.value)} placeholder="One file name per line" /></Field>
        <Field label="Main Photo URL"><input value={draft.mainPhoto} onChange={(e)=>update("mainPhoto", e.target.value)} /></Field>
        <Field label="Additional Photo URLs"><textarea rows="4" value={draft.photoText} onChange={(e)=>update("photoText", e.target.value)} placeholder="One image URL per line" /></Field>
        <div className="photoPreview">{draft.mainPhoto ? <img src={draft.mainPhoto} alt="" /> : <div><ImagePlus/> No photo</div>}</div>
        <div className="modalActions"><button type="button" onClick={onClose}>Cancel</button><button className="primary">Save Inventory</button></div>
      </form>
    </div>
  );
}

function QuickCreateLot({ onClose, onSave }) {
  const [draft, setDraft] = useState(blankLot());
  function update(field, value) {
    const next = { ...draft, [field]: value };
    if (field === "category") {
      next.mainPhoto = defaultPhotos[value];
      next.photoUrls = [defaultPhotos[value]];
    }
    setDraft(next);
  }
  function save(e) {
    e.preventDefault();
    onSave({ ...draft, status: "Open" });
  }
  return (
    <div className="modalBackdrop">
      <form className="modal smallModal" onSubmit={save}>
        <div className="modalHead"><h2>Quick Create Lot</h2><button type="button" onClick={onClose}><X size={18}/></button></div>
        <p className="muted">Create a live inventory lot in under 30 seconds. You can add details later.</p>
        <Field label="Category"><select value={draft.category} onChange={(e)=>update("category", e.target.value)}><option>Copper</option><option>Aluminum</option><option>Brass</option><option>Wire</option></select></Field>
        <Field label="Material"><input value={draft.material} onChange={(e)=>update("material", e.target.value)} placeholder="Bare Bright Copper" required /></Field>
        <Field label="Weight lbs"><input type="number" value={draft.weight} onChange={(e)=>update("weight", e.target.value)} required /></Field>
        <Field label="Close Date / Time"><input value={draft.closeDate} onChange={(e)=>update("closeDate", e.target.value)} placeholder="Friday 3:00 PM" /></Field>
        <Field label="Photo URL"><input value={draft.mainPhoto} onChange={(e)=>update("mainPhoto", e.target.value)} /></Field>
        <div className="modalActions"><button type="button" onClick={onClose}>Cancel</button><button className="primary">Create Lot</button></div>
      </form>
    </div>
  );
}

function Header({ title, subtitle }) { return <header className="header"><h1>{title}</h1><p>{subtitle}</p></header>; }
function Card({ title, value }) { return <div className="card"><p>{title}</p><h2>{value}</h2></div>; }
function NavButton({ active, onClick, children }) { return <button className={active ? "active" : ""} onClick={onClick}>{children}</button>; }
function Field({ label, children }) { return <label className="field"><span>{label}</span>{children}</label>; }
function Row({ label, value }) { return <tr><th>{label}</th><td>{value}</td></tr>; }

createRoot(document.getElementById("root")).render(<App />);
