# 📄 PDF Data Extractor with Gemini AI

## 🧩 Project Overview

This project is a **full-stack web application** designed to automate the extraction of structured data from PDF documents.  
Users can upload PDF files (such as financial reports or invoices), select a predefined extraction template, and receive a **multi-sheet Excel (.xlsx)** file containing the extracted data, powered by **Google's Gemini AI**.

The application features a **clean React.js frontend** and a **robust FastAPI (Python) backend** for seamless performance and scalability.

---

## 🚀 Features

- **Intuitive User Interface:** Simple, clean UI for uploading files and selecting templates.  
- **Dynamic Template Selection:** Choose from multiple data schemas for different document types.  
- **Powerful AI Extraction:** Uses the **Google Gemini model** for context-aware, structured data extraction.  
- **Multi-Sheet Excel Export:** Automatically organizes hierarchical data into multiple labeled sheets.  
- **Real-time Feedback:** Displays progress, success, and error states clearly.  
- **Scalable Backend:** Asynchronous and efficient, built using **FastAPI (Python)**.

---

## 🧠 Tech Stack

| Component | Technology |
|------------|-------------|
| **Frontend** | React.js, Axios |
| **Backend** | FastAPI, Python |
| **AI Model** | Google Gemini |
| **PDF Parsing** | PyMuPDF (fitz) |
| **Excel Generation** | Openpyxl |

---

## 📁 Project Structure

```

.
├── backend/
│   ├── main.py
│   ├── requirements.txt
│   └── .env.example
├── frontend/
│   ├── public/
│   ├── src/
│   │   ├── App.js
│   │   ├── App.css
│   │   └── ...
│   └── package.json
└── README.md

````

---

## ⚙️ Setup and Installation

Run the backend and frontend in **separate terminals**.

### 🖥️ 1. Backend Setup (FastAPI - Python)

```bash
# Navigate to the backend directory
cd backend

# Create and activate a virtual environment
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt

# Setup environment variables
cp .env.example .env
# Edit .env to include:
# GOOGLE_API_KEY="YOUR_API_KEY_HERE"

# Run the server
uvicorn main:app --reload
````

Backend will run at: **[http://localhost:8000](http://localhost:8000)**

---

### 🌐 2. Frontend Setup (React.js - JavaScript)

```bash
# Navigate to the frontend directory
cd frontend

# Install npm packages
npm install

# Start the React development server
npm start
```

Frontend will open at: **[http://localhost:3000](http://localhost:3000)**

---

## 🧭 How to Use

1. **Select a Template:** Choose an extraction template from the dropdown.
2. **Upload a PDF:** Click **"Choose File"** to upload your document.
3. **Extract & Download:** Click **"Extract & Download"** to process and receive a structured Excel file.

---

## 📡 API Endpoint Documentation

### **POST** `/extract/`

**Description:**
Receives a PDF and template ID, extracts structured data, and returns an Excel file.

**Content-Type:** `multipart/form-data`

#### **Form Fields**

| Field         | Type   | Description                                                   |
| ------------- | ------ | ------------------------------------------------------------- |
| `file`        | File   | PDF file to be processed                                      |
| `template_id` | String | Extraction schema identifier (e.g., `template1`, `template2`) |

---

### ✅ **Success Response**

* **Status Code:** `200 OK`
* **Content-Type:** `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
* **Body:** Binary Excel (.xlsx) file

### ❌ **Error Response**

* **Status Code:** `4xx` or `5xx`
* **Content-Type:** `application/json`
* **Body:**

  ```json
  {
    "detail": "Error message description"
  }
  ```

---

**Preferred Languages:**

* **JavaScript (React.js for frontend)**
* **Python (FastAPI for backend)**

