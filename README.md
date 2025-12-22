# Engineering Document Inspector 📄

A Python-based desktop application designed to streamline the review process of engineering documents (PDFs). Developed to assist in managing comments on P&ID, Loop Drawings, and Wiring Diagrams at **PT Yokogawa Indonesia**.

## 🚀 Key Features

* **Deep PDF Scanning**: Automatically extracts comments, annotations, and markup info from PDF files.
* **Modern Dashboard**: Built with `CustomTkinter` for a clean, dark/light mode compatible interface.
* **Search & Filter**: Quickly find specific comments by user or keyword.
* **Automated Reporting**:
    * Export findings to **Excel** (custom formatted log).
    * Export findings to **Word** (formal report format).
* **Statistics**: View "Top Reviewer" and "Busiest Page" metrics instantly.

## 🛠 Technology Stack

* **Language**: Python 3.10+
* **GUI**: CustomTkinter
* **PDF Engine**: PyMuPDF (Fitz)
* **Data Handling**: Pandas, OpenPyXL
* **Reporting**: Python-Docx

## 📦 Installation

1.  Clone the repository:
    ```bash
    git clone [https://github.com/username-anda/yokogawa-pdf-inspector.git](https://github.com/username-anda/yokogawa-pdf-inspector.git)
    cd yokogawa-pdf-inspector
    ```

2.  Install dependencies:
    ```bash
    pip install -r requirements.txt
    ```

3.  Run the application:
    ```bash
    python main.py
    ```

## 📷 Screenshots

*(Optional: Anda bisa memasukkan screenshot aplikasi di sini nanti)*

## 👤 Author

**Wisnu Fitra Rachman**
* Electronics Instrumentation Student at Politeknik Teknologi Nuklir Indonesia
* Intern at PT Yokogawa Indonesia (Project Engineer Division)

---
*Disclaimer: This tool is developed for internal productivity enhancement and educational purposes.*