# Product Requirements Document (PRD)
## Smart Home Dashboard - Version 2.0

### 1. Overview
The Smart Home Dashboard is a web application designed to give users control over their connected smart devices from a single, unified interface.

### 2. Authentication
* Users must be able to create an account using an email address and password.
* Users must be able to log in securely using their email and password credentials.
* **[NEW]** Users must be able to log in using Single Sign-On (SSO) providers, specifically Google and Apple.
* The system should support basic password recovery via an email link.

### 3. Dashboard Features
* **Environment Monitoring:** The main dashboard must display the current temperature, humidity, and **[NEW] Air Quality Index (AQI)** of the primary zone.
* **Lighting Control:** Users must have the ability to toggle connected smart lights ON and OFF, **[NEW] and adjust the color and brightness of RGB-enabled lights**.
* **Device Status:** The system must show a list of all connected devices and their current online/offline status.
* **[NEW] Theme:** The application must include a user-selectable Dark Mode toggle.

### 4. Localization
* The release will support **English and Spanish** languages.

### 5. Non-Functional Requirements
* The dashboard should load in under **2 seconds** on standard broadband connections.
* The application must be fully responsive, working on both desktop and mobile web browsers.
