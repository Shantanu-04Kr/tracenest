# 🧩 TRACE NEST  
### **A Smart Registration and Live Chat Portal using Excel Backend**

---

## 🧠 **Overview**  
**TRACE NEST** is a lightweight, user-friendly web platform designed for easy registration, login, and communication without requiring complex databases or cloud hosting.  
It uses **Microsoft Excel** as a backend data store, enabling **offline accessibility** and **local data management**, ideal for rural or small-scale deployments.

---

## 🚩 **Problem Statement**  
In many rural or small organizations, maintaining a database-driven web application is difficult due to:  
- Limited internet access.  
- Lack of database setup knowledge.  
- High maintenance cost of cloud-based systems.  

There is a need for a **simple, secure, and easily manageable** user registration and chat system that can function locally and without external dependencies.

---

## 💡 **Solution**  
TRACE NEST provides a **registration and chat interface** with:  
- Excel file backend for storing user details.  
- Automatic creation and updating of Excel sheets.  
- Verification to prevent duplicate registration.  
- Clean and responsive front-end interface with user feedback.  
- Multiple interfaces — Registration, Login, Complaint, and Chat.  

---

## 🧬 **Key Features**
- 🧾 **Excel Database:** Uses `openpyxl` to handle user data storage locally.  
- 🔍 **Search Algorithm:** Checks for existing users in Excel before registration.  
- ⚡ **Dynamic Redirects:** Redirects users based on authentication results.  
- 🎨 **Modern UI:** Orange container, green buttons, and blue text boxes.  
- 🧱 **Scalable Design:** Can be extended to Google Sheets or SQL later.  

---

## 🛠️ **Tech Stack**
| Component | Technology Used | Description |
|------------|----------------|--------------|
| Frontend | HTML, CSS, JavaScript | User interface and client-side logic |
| Backend | Python (Flask) | Handles server requests and Excel interactions |
| Database | Microsoft Excel (.xlsx) | Stores user credentials and registration data |
| Libraries | `openpyxl`, `flask`, `json` | Backend logic and data processing |

---

## 🧮 **System Workflow**
1. User opens the **Registration Page**.  
2. On clicking **Sign Up**, the system:  
   - Checks if the Excel file exists — if not, it creates one.  
   - Searches for the entered Gmail in the sheet.  
   - If not found → adds new entry.  
   - If found → displays message "User already registered."  
3. On **Sign In**, credentials are verified from the same Excel file.  
4. Users are redirected to a dashboard or chat page upon success.  

---

## 🧰 **Installation & Setup**

### **1. Prerequisites**
- Install [Python 3.10+](https://www.python.org/downloads/)
- Install Flask and openpyxl:
  ```bash
  pip install flask openpyxl
  ```

### **2. Run the Backend**
```bash
python app.py
```

### **3. Open the Frontend**
- Launch `signup.html` or `index.html` in your browser.  
- Ensure `app.py` (Flask backend) is running in the background.  

---

## 🧪 **Example Directory Structure**
```
TRACE_NEST/
│
├── app.py               # Backend (Flask + Excel logic)
├── index.html           # Main Registration Interface
├── signup.html          # Sign Up Window
├── complaint.html       # Complaint Section
├── static/
│   ├── style.css        # Optional CSS file
│   └── trace.jpg        # Background image
└── users.xlsx           # Auto-created Excel file (database)
```

---

## 🌱 **Future Enhancements**
- Live chat using WebSockets for real-time communication.  
- Multi-language support (English, Hindi, Kannada).  
- Cloud backup for Excel files.  
- OTP-based verification via email.  

---

## 👤 **Author**
**Dr. Shantanu Kumar**  
Rural Innovator | Doctor | Technologist  
Focused on digital tools for social and medical empowerment.

---

## ⚖️ **License**
This project is open-source under the **MIT License** — free for educational and non-commercial use.

