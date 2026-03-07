# Cloud-Based Stock Management System

## 📦 Project Overview
This project is a cloud-deployed Stock Management System designed to manage paper reel inventory efficiently.  
The application allows users to add stock, sell reels, track sold records, and export reports.

The system is deployed on **AWS EC2** using **Flask, Gunicorn, and Nginx**, with a **Railway MySQL database** and a **custom domain secured using HTTPS (Let's Encrypt)**.

---

## 🌐 Live Demo
https://kraftreel.duckdns.org

---

## 🚀 Features
- Add new paper reel stock
- Sell reels and track sales
- Inventory management dashboard
- Export stock data to Excel
- Cloud-based database storage
- Secure HTTPS access

---

## ☁️ Cloud Architecture

User Browser  
↓  
DuckDNS Domain  
↓  
Nginx Reverse Proxy  
↓  
Gunicorn Server  
↓  
Flask Application  
↓  
Railway MySQL Database  
↓  
AWS EC2 Cloud Server  

---

## 🛠 Technologies Used

Backend:
- Python
- Flask

Database:
- MySQL (Railway)

Cloud & DevOps:
- AWS EC2
- Nginx
- Gunicorn
- Let's Encrypt SSL
- DuckDNS

Tools:
- Git
- GitHub
- Linux (Ubuntu)

---

## ⚙️ Installation

Clone the repository:

git clone https://github.com/tejateju69/Stock-Management-System.git

Navigate to project folder:

cd Stock-Management-System

Create virtual environment:

python -m venv venv

Activate environment:

source venv/bin/activate

Install dependencies:

pip install -r requirements.txt

Run the application:

python app.py

---

## 👨‍💻 Author
B.Teja 
GitHub: https://github.com/tejateju69