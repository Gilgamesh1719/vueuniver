<template>
    <div class="wrapper">
  
      <div class="toolbar">
  
        <button @click="createSheet">
          Новая таблица
        </button>
  
        <input type="file" @change="importExcel" />
  
        <button @click="exportExcel">
          Скачать Excel
        </button>
  
      </div>
  
      <div ref="container" class="excel"></div>
  
    </div>
  </template>
  
  <script>
  
  import * as XLSX from "xlsx"
  
  import { createUniver, LocaleType, mergeLocales } from "@univerjs/presets"
  import { UniverSheetsCorePreset } from "@univerjs/preset-sheets-core"
  import SheetsEnUS from "@univerjs/preset-sheets-core/locales/en-US"
  
  import "@univerjs/preset-sheets-core/lib/index.css"
  
  export default {
  
    name: "ExcelEditor",
  
    data() {
      return {
        univerAPI: null
      }
    },
  
    mounted() {
  
      const { univerAPI } = createUniver({
  
        locale: LocaleType.EN_US,
  
        locales: {
          [LocaleType.EN_US]: mergeLocales(SheetsEnUS)
        },
  
        presets: [
          UniverSheetsCorePreset({
            container: this.$refs.container
          })
        ]
  
      })
  
      univerAPI.createWorkbook({})
  
      this.univerAPI = univerAPI
  
    },
  
    methods: {
  
      createSheet() {
        this.univerAPI.createWorkbook({})
      },
  
      importExcel(event) {
  
        const file = event.target.files[0]
        if (!file) return
  
        const reader = new FileReader()
  
        reader.onload = (e) => {
  
          const data = new Uint8Array(e.target.result)
  
          const workbook = XLSX.read(data, { type: "array" })
  
          const sheetName = workbook.SheetNames[0]
  
          const sheet = workbook.Sheets[sheetName]
  
          const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 })
  
          const rowCount = rows.length
          const columnCount = Math.max(...rows.map(r => r.length))
  
          const cellData = {}
  
          for (let r = 0; r < rowCount; r++) {
  
            cellData[r] = {}
  
            for (let c = 0; c < columnCount; c++) {
  
              cellData[r][c] = {
                v: rows[r]?.[c] ?? ""
              }
  
            }
  
          }
  
          this.univerAPI.createWorkbook({
  
            id: "excel-import",
  
            sheets: {
              sheet1: {
                id: "sheet1",
                name: "Sheet1",
                rowCount: rowCount || 20,
                columnCount: columnCount || 10,
                cellData
              }
            }
  
          })
  
        }
  
        reader.readAsArrayBuffer(file)
  
      },
  
      exportExcel() {
  
        const workbook = this.univerAPI.getActiveWorkbook()
        const sheet = workbook.getActiveSheet()
  
        const matrix = sheet.getCellMatrix()
  
        const data = []
  
        const rowIndexes = Object.keys(matrix)
  
        rowIndexes.forEach(r => {
  
          const row = matrix[r]
  
          const newRow = []
  
          const colIndexes = Object.keys(row)
  
          colIndexes.forEach(c => {
  
            newRow[c] = row[c]?.v ?? ""
  
          })
  
          data[r] = newRow
  
        })
  
        const ws = XLSX.utils.aoa_to_sheet(data)
  
        const wb = XLSX.utils.book_new()
  
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1")
  
        XLSX.writeFile(wb, "excel-export.xlsx")
  
      }
  
    }
  
  }
  
  </script>
  
  <style scoped>
  
  .wrapper {
    width: 100%;
  }
  
  .toolbar {
    display: flex;
    gap: 10px;
    margin-bottom: 10px;
  }
  
  .excel {
    width: 100%;
    height: 600px;
    border: 1px solid #ccc;
  }
  
  button {
    padding: 6px 12px;
    cursor: pointer;
  }
  
  </style>