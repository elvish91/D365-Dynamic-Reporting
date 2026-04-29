# Dynamics 365 Dynamic Reporting Solution

This repository contains a plugin-based solution for dynamic PDF/DOCX report generation in Microsoft Dynamics 365 Online.

The solution is demonstrated in the following video:

▶ https://www.youtube.com/watch?v=HJUfZ9CymAE

---

## 🚀 Overview

This solution enables dynamic report generation directly from the current form context in Dynamics 365.

It is built using:

- Custom API
- Plugin (sandbox execution)
- WebResource (UI layer)
- ILMerge (for third-party dependency handling)

---

## 🧩 Components

### 🔹 Plugin
- Elvis_PluginDownloadReport_PDF_DOCX
- Handles report generation logic
- Executes in Dynamics 365 sandbox

### 🔹 WebResource
- elvis_dynamic_report_viewer.html
- Provides UI for triggering report generation

---

## ⚙️ Modes

### Mode 1 – Form-based reporting
- Filters reports based on current entity form
- Retrieves related reports for selected entity
- Generates PDF or DOCX dynamically

### Mode 2 – Entity-based reporting
- Works on any record dynamically
- Fully generic implementation
- Supports multiple entities (Account, Contact, etc.)

---

## 🧱 Architecture

WebResource (UI)
        ↓
Custom API (Dataverse)
        ↓
Plugin Execution (Sandbox)
        ↓
Report Generator (PDF / DOCX)
        ↓
Result stored as Annotation or returned to UI

---

## ⚙️ Tech Stack

- Microsoft Dynamics 365 Online
- Custom API (Dataverse)
- Plugin Registration Tool
- .NET Framework 4.6.2
- OpenXML (DOCX generation)
- PDF library (PdfSharp / iText7)
- ILMerge (for dependency merging)

---

## 🔧 Prerequisites

- Visual Studio 2019+
- .NET Framework 4.6.2
- Microsoft Dynamics 365 SDK tools
- ILMerge installed and added to Windows Environment Variables (PATH)
- Build configuration: Release only

---

## ⚙️ Important Notes

- Plugin assembly targets .NET Framework 4.6.2
- Solution is configured for Release build only
- Dynamics 365 sandbox requires single assembly deployment
- ILMerge is required only when using third-party libraries

---

## 📌 Purpose

This project demonstrates a real-world implementation of dynamic report generation inside Microsoft Dynamics 365 using plugin-based architecture.

It is intended for:

- Dynamics 365 developers
- CRM solution architects
- Plugin-based automation scenarios

---

## 📺 Demo

▶ https://www.youtube.com/watch?v=HJUfZ9CymAE