# OpenAccess Studio

**A standalone, native 64-bit & 32-bit Windows desktop database IDE and runtime for Microsoft Access (`.accdb` / `.mdb`) — built with zero dependency on Microsoft Access, ACE, or Jet DLLs.**

---

## Quick Links & Download

* **Project Page & Releases:** [github.com/ayamnash/OpenAccess](https://github.com/ayamnash/OpenAccess/releases/tag/V1.0.0)
* **Companion AI MCP Server:** [github.com/ayamnash/OpenAccess-and-MS-Access-MCP-Server](https://github.com/ayamnash/OpenAccess-and-MS-Access-MCP-Server)
* **Videos:** [English Walkthrough](https://youtu.be/uYl2YtOOiTE) ·

Download the **64-bit (`win64`)** or **32-bit (`win32`)** Windows installer from the **Releases** section on GitHub. Each installer supports both *Install for all users* and *Install for me only*, and bundles Microsoft Edge WebView2 Runtime and `psqlODBC` drivers for a smooth, ready-to-use setup.

---

## Project Vision & Architecture

**OpenAccess Studio** is a standalone, modern desktop database development platform that runs parallel to Microsoft Access. Its native 64-bit and 32-bit database engine is built with [twinBASIC](https://twinbasic.com/), paired with a modern **Microsoft Edge WebView2** desktop IDE communicating over high-speed **Named Pipes IPC**.

Its goal is to read, create, query, and manipulate native Microsoft Access database files (`.accdb` and `.mdb`) directly at the 4096-byte binary page level — while delivering modern desktop analytics, cloud integration, PostgreSQL scale-up, and AI-assisted app generation unconstrained by 1990s binary form formats.

### Strategic Architecture

To eliminate the fragility of mutating undocumented Microsoft Access form binaries and compiled VBA p-code caches, OpenAccess Studio is built on a clean separation of layers:

* **100% Binary Interoperability at the Data & Query Layer:** Tables, Indexes, Relationships, and Saved Queries are read and written natively in `MSysObjects`, `MSysQueries`, `MSysRelationships`, and `MSysACEs`. Databases can be opened, edited, split, and compacted interchangeably between Microsoft Access and OpenAccess Studio.
* **Clean Studio Application Catalog (`USysOA_*`):** OpenAccess Forms, Reports, Dashboards, VBA modules, Snapshots, Embedded Attachments, and Users are stored in dedicated `USysOA_*` catalog tables (`USysOA_AppStore`, `USysOA_Snapshots`, `USysOA_Attachments`, `USysOA_Users`). These tables auto-hide in Microsoft Access when *Show System Objects* is unchecked, survive Access *Compact & Repair*, and leave existing native MS Access objects (`MSysAccessStorage`) 100% untouched.

---

## 100% Standalone Native Database Engine (Zero ACE / Jet Dependency)

OpenAccess Studio does **not** require Microsoft Access, Microsoft Office, the Microsoft Access Database Engine Redistributable (`ACE.OLEDB` / `ACE DAO`), or Windows Jet DLLs to be installed on the machine.

### Core Engine Capabilities

* **Direct Binary Page I/O:** Opens `.accdb` (ACE 12/14/16) and `.mdb` (Jet 4) files directly via low-level 4096-byte page reads and writes, supporting files up to the 2 GB `.accdb` format limit (plus Front-End / Back-End linked `.accdb` splitting).
* **Native Page & LVAL Decoding:** Parses Page 0 database headers, RC4 page encryption headers, Table Definition (TDEF) pages, Data pages, B-Tree Index pages, Usage Maps (inline and reference bitmaps), and single-chunk / multi-chunk LVAL chains for Memo and LongBinary (BLOB) columns.
* **Native Row Packing, Indexing & LVAL Writing:** Handles fixed-length columns, variable-length offset tables, null bitmasks, AutoNumber counters, Jet 4 / ACE per-column LVAL UsageMap entries (for full bidirectional Memo compatibility with MS Access 16.0), and B-Tree leaf index keys (both Jet 4 Legacy and Access 2010+ General sort weights) with transaction rollback support.
* **Self-Contained DAO & SQL Engine:** Implements a native DAO object model (`DBEngine`, `Workspace`, `Database`, `TableDefs`, `Fields`, `Indexes`, `QueryDefs`, `Relations`, `Recordset`) and an internal SQL engine supporting `SELECT`, `INNER`/`LEFT`/`RIGHT JOIN` (multi-table hash joins), `UNION` / `UNION ALL`, `WHERE`, `GROUP BY`, `HAVING`, `ORDER BY`, `IsNull()` / `Not IsNull()`, `IIf()`, `Nz()`, `INSERT`, `UPDATE`, `DELETE`, `CREATE TABLE`, and `ALTER TABLE`.
* **Native Access Stream Inspection:** Read-only decoding of native MS Access `MSysAccessStorage` forms, reports, `ColComplex` attachments, and MS-OVBA compressed VBA modules.

---

## Engine QA Certification (Verified Against Microsoft Access 16.0)

OpenAccess Studio's standalone 64-bit engine has been audited end-to-end against real Microsoft Access 16.0 (`ACE 16.0`) across automated verification suites:

| Verification Area | Result | Verified Scope |
| :--- | :--- | :--- |
| **Zero MS Access / ACE DLLs** | **0 / 32 DLLs** | Native 64-bit Core process loads zero ACE, Jet, or Office database DLLs |
| **Core Engine QA Suite** | **31 / 31 PASS** | 6/6 on 51 MB production DB (`55 tables`, `158,522 rows`) + 25/25 full CRUD/DDL/SQL suite |
| **Bidirectional Unicode & Long Memo** | **2 / 2 PASS** | Exact code-point parity (`Core → Access` & `Access → Core`) including Arabic & 28,000-char Memos |
| **Large-DB Writes & Isolation** | **PASS** | 300 inserts, 100 updates, 60 deletes on 51 MB DB; all 56 untouched tables verified intact + Access Compact OK |
| **Crash-Recovery Stress Test** | **3 / 3 PASS** | Mid-write process termination with `verifyOnly=0` and clean MS Access open & compact |
| **Concurrent Access + Core** | **PASS** | Interleaved multi-client writes (`ace-1`, `core-1`, `core-2`) with zero corruption |
| **Native MS Access Object Preservation** | **PASS** | `257` native Forms/Reports/Macros/Modules, `204` Queries, and `31` Relations 100% unchanged after Core writes |

---

## Core IDE & Application Features

### Tables, Relationships & Visual QBE Query Designer

* **Table Design & Datasheet View:** Full visual schema editor (Primary Keys, AutoNumber, `Required`, `AllowZeroLength`, `DefaultValue`, `ValidationRule`), inline datasheet editing, and automatic Foreign Key Lookup ComboBox resolution.
* **Embedded `Attachment` Columns:** Store and manage binary attachments (up to 10 MB per file in `USysOA_Attachments`) with live preview and download in Datasheet and Form View, plus read-only decoding of native MS Access `ColComplex` attachments.
* **Visual Relationships:** Interactive diagram reading and writing `MSysRelationships` with referential integrity (`Cascade Update` and `Cascade Delete`).
* **Visual QBE Query Designer:**
  * Draggable table cards with PK icons, auto-drawn relationship join lines, drag-to-join, and click-to-cycle `INNER` / `LEFT` / `RIGHT JOIN`.
  * **Access-Style `Σ Totals` Row:** Toggle `Σ Totals` directly in the QBE toolbar to aggregate with `Group By`, `Sum`, `Avg`, `Min`, `Max`, `Count`, `First`, `Last`, `Expression`, and `Where` — with automatic `WHERE` vs. `HAVING` SQL generation and full SQL-to-QBE round-trip parsing.
  * **`UNION` / `UNION ALL` & Parameterized Queries:** Native `MSysQueries` persistence for `UNION` queries, interactive `[Parameter]` prompts, and live `Forms!FormName!ControlName` criteria resolution.

### Modern Forms, Dashboards & UI Controls

* **Form Designer & Runtime:** Single Form, Continuous Forms, Subforms / Master-Detail forms, Hierarchical TreeView (e.g., Chart of Accounts), Startup Form & Application Options, and Protected Client Runtime mode (`.oade`) with duplicate-name overwrite guards and Snapshots / Undo History.
* **Form RTL/LTR & Responsive Anchoring:** One-click LTR / RTL layout mirroring in Form Designer (with automatic directional anchor and alignment flipping) plus live responsive anchoring supporting all 9 MS Access anchoring presets in Single and Continuous Forms.
* **Rounded Corners & Modern DatePicker:** `Border Radius (px)` property (`0–64px`) across form controls with multi-select and Format Painter support, plus a dedicated `DatePicker` control and automatic *Show Date Picker* calendar popover featuring instant Month/Year jump (`1900–2100`), Today / Clear actions, theme awareness, and full RTL/LTR support.
* **Executive Dashboards & Multi-Series Analytics:**
  * One-click Dashboard Wizard with live KPI summary cards (`=Count(*)`, `=Sum`, `=Avg`, `=Max`, `=Min`) and interactive charts (**Bar**, **Stacked Bar**, **Multi-Line**, and **Pie**).
  * Built-in **Date Grouping** (`Day`, `Month`, `Quarter`, `Year`) and **Series / Split By** breakdown (e.g., monthly sales per product) with automatic Top-N + `Other` legend, hover tooltips, and a live Client Self-Service Analytics Bar for runtime filtering and axis switching.
* **Zero-Key Google Maps & Directions QR:** Native map control displaying live map pins on forms, an interactive Map Picker with multilingual/Arabic street search, scannable Directions QR cards on reports, and built-in VBA map helpers (`OpenGoogleMaps`, `OpenGoogleMapsDirections`, `MapsBuildUrl`, `MapsExtractCoords`, `MapsDistanceKm`).

### Reports & Formatted Excel (`.xlsx`) Export

* **Visual Report Designer & Print Preview:** Grouped reports with headers, footers, running subtotals, grand totals, printable TreeView hierarchies, and Directions QR cards.
* **Formatted Report-to-Excel (`.xlsx`) Export:** Built-in *Export Excel* button in Report Print Preview outputting genuinely styled `.xlsx` workbooks — preserving report titles, headers, group headers, subtotals and grand totals with accounting borders, numeric/currency formats, frozen headers, RTL sheet layout, and hierarchical tree indentation with zero external dependencies.

### Upgraded VBA IDE & Modern Runtime Extensions

* **Upgraded VBA Code Editor:** Multi-line block `Tab` / `Shift+Tab` indenting, smart auto-indent on `Enter`, productivity editing shortcuts (`Ctrl+D` duplicate line, `Ctrl+/` toggle comment, `Alt+Up/Down` move lines, `Ctrl+S` save), built-in Find & Replace (`Ctrl+F` / `Ctrl+H`), and expanded IntelliSense for `Err.*`, `Http*`, `Json*`, and `GetCallStack`.
* **Built-in HTTP/REST, JSON, `Try/Catch`, and Call Stack:** Native `HttpGet`, `HttpPost`, `HttpRequest`, `HttpLastStatus` (with UTF-8 decoding and custom headers), `JsonGet`, `JsonSet`, `JsonCount`, `JsonEscape`, full nested `Try ... Catch [ex] ... Finally ... End Try` error handling, and `Err.CallStack` / `Err.Source` / `GetCallStack()` diagnostics alongside core `DoCmd` actions.

### Cloud Integration: Google Drive Backup & Gmail

* **Google Drive Backup:** Save and manage database backups directly to Google Drive from within OpenAccess Studio.
* **Send Gmail from Tables & Queries:** Compose and send emails directly from Table or Query records (ideal for invoices, customer notifications, and operational alerts).

---

## PostgreSQL Scale-Up & Live ODBC Integration

OpenAccess Studio includes an end-to-end **PostgreSQL Scale-Up Wizard**, **Live ODBC Frontend Linking**, **Automated Access-to-PostgreSQL View Publishing**, and a **Pass-Through SQL Console** (verified on PostgreSQL 17+):

1. **PostgreSQL Scale-Up Wizard:**
   * Inspects `.accdb` schemas, primary keys, AutoNumbers, relationships, and installed `psqlODBC` drivers (`x64`/`x86`).
   * Tests local or cloud PostgreSQL connectivity with SSL modes (`prefer`, `disable`, `require`).
   * Migrates full schema, data (UTF-8 streaming with full Arabic/Unicode preservation), primary keys, unique/secondary indexes, foreign keys (`ON UPDATE/DELETE CASCADE`), and `IDENTITY` sequences (`setval`) with exact `COUNT(*)` parity verification, plus one-click `.sql` script preview/export.
2. **Live PostgreSQL Frontend Linking & Encrypted Credentials:**
   * Routes Tables, Forms, Saved Queries, and Reports live to PostgreSQL via `ADODB` + `psqlODBC` (including `INSERT ... RETURNING` for `IDENTITY` keys) and lets you revert to local `.accdb` at any time.
   * Link state lives in an adjacent `<db>.pglinks.json` sidecar file (zero modification to `.accdb` binary internals), with passwords protected using authenticated salted encryption (`OAENC1`).
3. **Access-to-PostgreSQL SQL Translator, View Publishing & Pass-Through Console:**
   * Automatically translates Access SQL (`[Identifiers]`, `Nz()`, `IsNull()`, `IIf()`, `Format()`, `Year/Month/Day()`, `SELECT TOP N`, `&`, `LIKE '*'`, `CCur`/`CDbl`/`CLng`, `UNION ALL`, and case-insensitive table aliases) and publishes multi-pass dependent PostgreSQL Views.
   * Includes a live **Pass-Through SQL Console** and `-- PG_PASSTHROUGH` support inside saved queries.

| PostgreSQL Integration Verification | Result |
| :--- | :--- |
| Base Tables & Data Migration | **12 / 12 Tables** verified in pgAdmin 4 (PostgreSQL 17.0) with exact row parity |
| Live Frontend CRUD | **100% Passed** (reads, inserts, updates, deletes via ADODB + `psqlODBC`) |
| Access Queries → PostgreSQL Views | **9 / 9 Views** published cleanly across multi-pass dependency chains |
| Credential Storage | Encrypted (`OAENC1` authenticated ciphertext in `.pglinks.json`) |

---

## Companion AI MCP Server

OpenAccess Studio pairs with the **[OpenAccess & MS Access MCP Server (v2.2)](https://github.com/ayamnash/OpenAccess-and-MS-Access-MCP-Server)**, allowing AI agents (such as Antigravity, Claude, or Gemini) to build complete Northwind-grade applications directly inside `.accdb` files — creating normalized tables, foreign keys, rich seed data, verified saved queries, modern forms, interactive dashboards, grouped reports, and VBA logic automatically.

---

## Official twinBASIC Roadmap Context

OpenAccess Studio's native engine is built on [twinBASIC](https://twinbasic.com/roadmap). According to the official TWINBASIC LTD roadmap and [July 2026 strategic investment announcement](https://twinbasic.com/news/twinbasic-investment-july2026):

* **2026 Q2–Q4 (v1.0 Milestone):** General stability and compatibility refinements, external source-file linking for clean Git workflows, partial recompilation for faster builds on large projects, LLVM-optimized compilation, and the twinBASIC v1.0 Release Candidate (November 2026) and v1.0 release (December 2026).
* **2027 Q1:** IDE rename-refactoring, Test Explorer, Analysis Extension API, full `vbWatchdog` global error handling, multi-threading syntax, and initial cross-platform compilation for **x86/x64 Linux and macOS**.
* **2027 Q2 Onwards:** Cross-platform compilation for **ARM Linux, macOS, and Android**, enabling future cross-platform expansion of OpenAccess Studio's native engine.
