# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**FunUpv2** - Sistema de Gestión Operativa de Funerarias (Funeral Home Operations Management System)

- **Language**: Visual Basic 6 (VB6)
- **Database**: Microsoft Access (.accdb) via ADO
- **Author**: Marcos Daniel Tisera
- **Architecture**: Multi-user client-server application over network shares

## Project Structure

| File | Purpose |
|------|---------|
| `FunUpv2.vbp` | VB6 project file - entry point |
| `Module4.bas` | **Core module**: Database connection, constants, cache system, combo loading |
| `Module1.bas` | Excel automation for "Changas" payroll operations |
| `Module2.bas` | Word document printing/mail merge, utility functions |
| `Module3.bas` | Excel report generation (Seguimiento, Crematorio, Descuentos) |
| `Form1.frm` | Main application form |
| `Form2.frm` | Secondary form (Tiritas/payments) |
| `Form3.frm` | Coberturas (Coverage) form |
| `Form4.frm` | Additional form |

## Key Configuration (Module4.bas)

All network paths are centralized as constants:
```vb
Public Const RUTA_SERVIDOR As String = "\\server2\allusers\sistware\PD01\Support\"
Public Const RUTA_CHANGAS As String = "\\server2\allusers\claudia\claudia\Nueva Changas\"
Public Const RUTA_REPORTES_WORD As String = "\\server2\allusers\claudia\claudia\Reportes\"
Public Const RUTA_REPORTES_EXCEL As String = "\\server2\allusers\Jorge\"
Public Const USAR_CACHE_LOCAL As Boolean = False  ' Disabled for multi-user
```

## Database

- **File**: `MiBase.accdb` (Access database)
- **Location**: Network share at `RUTA_SERVIDOR`
- **Connection**: ADO with `Microsoft.ACE.OLEDB.12.0` provider
- **Main table**: `MiTabla` (services/operations)
- **Auxiliary tables**: `tblAux*` (lookup tables for combos)

## Performance Optimizations

The codebase includes WiFi performance optimizations:

1. **Client-side cursors**: `adUseClient` instead of `adUseServer`
2. **Static cursors**: `adOpenStatic` instead of `adOpenDynamic`
3. **ComboBox cache**: In-memory Collection caches combo data to avoid repeated DB queries
4. **Local cache option**: `USAR_CACHE_LOCAL` (disabled for multi-user environments)

## Dependencies

- Microsoft Office 16.0 (Word & Excel automation)
- Microsoft Access Database Engine (ACE.OLEDB.12.0)
- ADO 2.8 Library
- Common Controls (mscomctl.ocx, mscomct2.ocx, TabCtl32.ocx, ComDlg32.ocx, msmask32.ocx)

## Application Entry Point

`Sub Main()` in Module4.bas:
1. Creates `C:\temp` directory if needed
2. Opens database connection
3. Initializes ComboBox cache
4. Shows Form1

## Important Notes

- Application has a hardcoded expiration date check (see `Sub Main`)
- Executable is deployed to network share: `\\server2\allusers\sistware\PD01\Support`
- Multiple users access the application simultaneously - avoid local caching of database
