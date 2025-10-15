## 📘 README.md – DSC Judging System

### 🏫 Overview

This is a **local judging system** built for recruiting members into your DSC (Developer Student Club).
It helps judges evaluate candidates for four divisions:

* 💻 **Technical Team**
* ✍️ **Editorial Team**
* 🎨 **Design Team**
* 📢 **Promotional Team**

Each division has its own **custom evaluation criteria**, interactive **point sliders**, and a **real-time leaderboard with charts**.
All submissions are saved into a single **`judging.xlsx`** file (one sheet per division).
If the file is open or locked, the system automatically creates **backup files** and later merges them back safely.

---

### ⚙️ Features

✅ 4 Division-specific judging pages
✅ Interactive sliders for each criterion
✅ Notes section for comments
✅ Auto-calculated total & percentage
✅ Real-time leaderboard + chart
✅ Automatic backup & merge if Excel is locked
✅ Export to Excel (summary + all data)
✅ Delete recent submissions
✅ “Close Excel” button (force closes Excel on host if locked)
✅ Works fully offline or on LAN

---

### 🖥️ Requirements

* **Node.js** (v18 or later)
* **npm** (comes with Node)
* Windows/macOS/Linux

Optional (for chart & Excel export features):

* Excel (Microsoft 365 or desktop app)
* Internet connection (only for installing dependencies)

---

### 📦 Installation

1. **Clone or download** this repository

   ```bash
   git clone https://github.com/<yourusername>/<yourrepo>.git
   cd <yourrepo>
   ```

2. **Install dependencies**

   ```bash
   npm install
   ```

   *(This installs Express, ExcelJS, Chart.js, and other required modules.)*

3. **Start the server**

   ```bash
   npm start
   ```

4. **Open the judging dashboard**
   Visit:
   👉 `http://localhost:3000`

---

### 👥 Multi-System Usage (Optional)

If judges are on **the same Wi-Fi / LAN** and want to connect from their laptops:

1. On the **host system**, open `server.js` and ensure this line is present:

   ```js
   app.listen(PORT, '0.0.0.0', () => console.log(`✅ Server running...`));
   ```
2. Start the server with `npm start`.
3. Find the host’s IP using:

   ```bash
   ipconfig
   ```

   (look for “IPv4 Address”, e.g. `192.168.1.42`)
4. Judges can open:

   ```
   http://192.168.1.42:3000
   ```

   on their browsers (same Wi-Fi only).
5. (Windows users) Allow port 3000 through the firewall:

   ```powershell
   netsh advfirewall firewall add rule name="DSC Judging" dir=in action=allow protocol=TCP localport=3000
   ```

---

### 🗂️ File Storage

* All data is stored in **`judging.xlsx`** at the project root.
* The file has **4 sheets**:

  * `technical`
  * `editorial`
  * `design`
  * `promotional`
* If Excel is open and file is locked:

  * The system writes to `judging_backup_<timestamp>.xlsx`.
  * On restart, backups are **automatically merged** into the main file.

---

### ⚡ Shortcuts

| Action             | Description                                   |
| ------------------ | --------------------------------------------- |
| 🟢 **Submit**      | Saves scores + notes                          |
| 🔄 **Export**      | Downloads summary Excel file                  |
| ❌ **Delete**       | Removes recent entry (and from Excel)         |
| 💀 **Close Excel** | Force closes Excel app on host (unlocks file) |

---

### 📊 Leaderboard

* Displays **top candidates** in each division with scores.
* Real-time updates after each submission.
* Smooth gradient bar chart and percentage tooltip.

---

### 🚨 Common Issues

| Problem                             | Fix                                                                  |
| ----------------------------------- | -------------------------------------------------------------------- |
| `npm error ENOENT: no package.json` | Run commands **inside project folder** (where `package.json` is).    |
| Port 3000 already in use            | Stop other running Node apps or change the port in `server.js`.      |
| Excel locked (EBUSY error)          | Click **“Close Excel”** button or close Excel manually, then retry.  |
| Can’t access from other PCs         | Use host’s IP, not `localhost`. Make sure firewall allows port 3000. |
| Backups not merging                 | Restart the server — it merges backups automatically.                |

---

### 🧠 Tips for Event Usage

* Run this app on **one host machine** (with stable internet or LAN).
* Judges connect to host’s IP via browser.
* Keep `judging.xlsx` **closed** while judging is ongoing.
* Use **Export** button after the event to download full results.

---

### 🧰 Tech Stack

* **Backend:** Node.js (Express)
* **Frontend:** HTML, Tailwind CSS, JavaScript, Chart.js
* **Storage:** ExcelJS (`judging.xlsx`)
* **Visualization:** Chart.js

---

### 🧑‍💻 Developer Notes

* To edit criteria: open `server.js` and scroll to `const CRITERIA = { ... }`.
  Each team’s scoring fields and weights are listed there.
* To reset all data: delete or rename `judging.xlsx` (a new one will be created automatically).

---

### 🏁 License

This project is open-source for educational use under the **MIT License**.
Feel free to modify and reuse for your own club recruitments.

---

