# app.py
import os
from datetime import datetime
from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware

# Excel support
from openpyxl import Workbook, load_workbook

# ---------- Configuration ----------
EXCEL_PATH = "messages.xlsx"

# ---------- FastAPI App ----------
app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ---------- Ensure Excel Exists ----------
def ensure_excel_file():
    if not os.path.exists(EXCEL_PATH):
        wb = Workbook()
        ws = wb.active
        ws.title = "Messages"
        ws.append(["ID", "Timestamp", "Name", "Email", "Message"])
        wb.save(EXCEL_PATH)

ensure_excel_file()

# ---------- Append to Excel ----------
def save_to_excel(name, email, message):
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    next_id = ws.max_row  # Auto increment ID
    timestamp = datetime.utcnow().isoformat()

    ws.append([next_id, timestamp, name, email, message])
    wb.save(EXCEL_PATH)
    return next_id


# ---------- FRONTEND HTML ----------
HTML = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>Simple Landing Page</title>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <style>
    body { font-family: Arial; background:#f5f6fa; }
    .container { max-width:500px; margin:60px auto; background:white; padding:25px;
                 border-radius:10px; box-shadow:0 4px 12px rgba(0,0,0,0.1); }
    input, textarea {
      width:100%; padding:10px; margin-top:10px; border:1px solid #ccc; border-radius:6px;
    }
    button {
      margin-top:15px; padding:10px 15px; background:#0078ff; color:white;
      border:none; border-radius:6px; cursor:pointer; font-size:16px;
    }
  </style>
</head>
<body>

<div class="container">
  <h2>Contact Us</h2>
  <p>Fill the form below. Your details will be saved into an Excel file.</p>

  <form id="form">
    <input id="name" placeholder="Your Name" required>
    <input id="email" type="email" placeholder="Your Email" required>
    <textarea id="message" placeholder="Your Message" rows="5" required></textarea>
    <button type="submit">Submit</button>
  </form>

  <p id="status" style="color:green; margin-top:15px;"></p>
</div>

<script>
document.getElementById("form").addEventListener("submit", async function(e){
    e.preventDefault();

    const data = {
        name: document.getElementById("name").value,
        email: document.getElementById("email").value,
        message: document.getElementById("message").value
    };

    const status = document.getElementById("status");
    status.innerText = "Saving...";

    const res = await fetch("/contact", {
        method: "POST",
        headers: {"Content-Type":"application/json"},
        body: JSON.stringify(data)
    });

    const json = await res.json();

    if (res.ok) {
        status.innerText = "Saved! Thank you.";
        document.getElementById("form").reset();
    } else {
        status.innerText = "Error: " + json.detail;
    }
});
</script>

</body>
</html>
"""


# ---------- ROUTES ----------

@app.get("/", response_class=HTMLResponse)
async def home():
    return HTML


@app.post("/contact")
async def contact(request: Request):
    data = await request.json()

    name = data.get("name", "").strip()
    email = data.get("email", "").strip()
    message = data.get("message", "").strip()

    if not name or not email or not message:
        raise HTTPException(status_code=400, detail="Name, email, message required")

    entry_id = save_to_excel(name, email, message)

    return {"message": "Saved", "id": entry_id}


@app.get("/download", response_class=FileResponse)
async def download_excel():
    """Download the Excel file."""
    return FileResponse(EXCEL_PATH, filename="messages.xlsx")


@app.get("/health")
async def health():
    return {"status": "ok"}


# ---------- Run app ----------
if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=8000, reload=True)
