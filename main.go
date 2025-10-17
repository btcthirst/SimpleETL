package main

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"log"
	"os"
	"path/filepath"
	"strings"

	"github.com/nguyenthenguyen/docx"
	"github.com/xuri/excelize/v2"
)

// DocumentData зберігає витягнутий контент
type DocumentData struct {
	FileName string
	Text     []string
	Tables   []TableData
}

// TableData представляє таблицю
type TableData struct {
	Headers []string
	Rows    [][]string
}

func main() {
	fmt.Println("=== Об'єднувач документів ===")

	// Крок 1: Отримати шлях до папки з файлами
	var inputDir string
	fmt.Print("Введи шлях до папки з файлами: ")
	fmt.Scanln(&inputDir)

	if _, err := os.Stat(inputDir); os.IsNotExist(err) {
		log.Fatalf("Папка не існує: %s", inputDir)
	}

	// Крок 2: Зчитати всі файли
	files, err := getDocFiles(inputDir)
	if err != nil {
		log.Fatalf("Помилка читання файлів: %v", err)
	}

	if len(files) == 0 {
		log.Fatal("Не знайдено .docx або .xlsx файлів у папці")
	}

	fmt.Printf("Знайдено %d файл(ів)\n", len(files))

	// Крок 3: Обробити файли
	var allData []DocumentData
	for _, file := range files {
		fmt.Printf("Обробка: %s\n", filepath.Base(file))
		data, err := processFile(file)
		if err != nil {
			log.Printf("Помилка обробки %s: %v", file, err)
			continue
		}
		allData = append(allData, data)
	}

	// Крок 4: Вибрати формат вихідного файлу
	var format string
	fmt.Print("\nВибери формат результату (1 - Word, 2 - Excel): ")
	fmt.Scanln(&format)

	// Крок 5: Отримати шлях для збереження
	var outputPath string
	fmt.Print("Введи повний шлях для збереження (з назвою файлу): ")
	fmt.Scanln(&outputPath)

	// Крок 6: Створити об'єднаний файл
	if format == "1" {
		err = createWordDocumentV2(allData, outputPath)
	} else {
		err = createExcelDocument(allData, outputPath)
	}

	if err != nil {
		log.Fatalf("Помилка створення файлу: %v", err)
	}

	fmt.Printf("\n✓ Файл успішно створено: %s\n", outputPath)
}

// getDocFiles повертає список всіх .docx та .xlsx файлів
func getDocFiles(dir string) ([]string, error) {
	var files []string

	err := filepath.Walk(dir, func(path string, info os.FileInfo, err error) error {
		if err != nil {
			return err
		}

		if !info.IsDir() {
			ext := strings.ToLower(filepath.Ext(path))
			if ext == ".docx" || ext == ".xlsx" {
				files = append(files, path)
			}
		}
		return nil
	})

	return files, err
}

// processFile обробляє один файл
func processFile(filePath string) (DocumentData, error) {
	ext := strings.ToLower(filepath.Ext(filePath))

	if ext == ".docx" {
		return processWordFile(filePath)
	} else if ext == ".xlsx" {
		return processExcelFile(filePath)
	}

	return DocumentData{}, fmt.Errorf("непідтримуваний формат файлу")
}

// processWordFile витягує текст і таблиці з Word
func processWordFile(filePath string) (DocumentData, error) {
	doc, err := docx.ReadDocxFile(filePath)
	if err != nil {
		return DocumentData{}, err
	}
	defer doc.Close()

	data := DocumentData{
		FileName: filepath.Base(filePath),
	}

	// Отримати весь текст
	text := doc.Editable().GetContent()
	if text != "" {
		data.Text = []string{text}
	}

	return data, nil
}

// processExcelFile витягує дані з Excel
func processExcelFile(filePath string) (DocumentData, error) {
	f, err := excelize.OpenFile(filePath)
	if err != nil {
		return DocumentData{}, err
	}
	defer f.Close()

	data := DocumentData{
		FileName: filepath.Base(filePath),
	}

	// Обробити всі аркуші
	for _, sheetName := range f.GetSheetList() {
		rows, err := f.GetRows(sheetName)
		if err != nil {
			continue
		}

		if len(rows) == 0 {
			continue
		}

		// Перший рядок як заголовки
		table := TableData{
			Headers: rows[0],
			Rows:    rows[1:],
		}

		data.Tables = append(data.Tables, table)
	}

	return data, nil
}

// createWordDocumentV2 створює Word документ шляхом створення .docx ZIP архіву
func createWordDocumentV2(allData []DocumentData, outputPath string) error {
	if !strings.HasSuffix(strings.ToLower(outputPath), ".docx") {
		outputPath += ".docx"
	}

	// Створюємо буфер для ZIP
	buf := new(bytes.Buffer)
	zipWriter := zip.NewWriter(buf)

	// Створюємо XML контент для документа
	documentXML := createDocumentXML(allData)

	// Додаємо необхідні файли до ZIP
	files := map[string]string{
		"word/document.xml":            documentXML,
		"_rels/.rels":                  getRelsXML(),
		"word/_rels/document.xml.rels": getDocumentRelsXML(),
		"[Content_Types].xml":          getContentTypesXML(),
	}

	for name, content := range files {
		f, err := zipWriter.Create(name)
		if err != nil {
			return err
		}
		_, err = f.Write([]byte(content))
		if err != nil {
			return err
		}
	}

	err := zipWriter.Close()
	if err != nil {
		return err
	}

	// Записуємо у файл
	return os.WriteFile(outputPath, buf.Bytes(), 0644)
}

// createDocumentXML створює XML контент для Word документа
func createDocumentXML(allData []DocumentData) string {
	var content strings.Builder

	content.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`)
	content.WriteString(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`)
	content.WriteString(`<w:body>`)

	for i, data := range allData {
		// Заголовок файлу
		content.WriteString(fmt.Sprintf(`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>=== %s ===</w:t></w:r></w:p>`,
			xmlEscape(data.FileName)))

		// Текст
		for _, text := range data.Text {
			lines := strings.Split(text, "\n")
			for _, line := range lines {
				if strings.TrimSpace(line) != "" {
					content.WriteString(fmt.Sprintf(`<w:p><w:r><w:t>%s</w:t></w:r></w:p>`,
						xmlEscape(line)))
				}
			}
		}

		// Таблиці
		for _, table := range data.Tables {
			content.WriteString(`<w:tbl>`)
			content.WriteString(`<w:tblPr><w:tblBorders>`)
			content.WriteString(`<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>`)
			content.WriteString(`<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>`)
			content.WriteString(`<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>`)
			content.WriteString(`</w:tblBorders></w:tblPr>`)

			// Заголовки
			if len(table.Headers) > 0 {
				content.WriteString(`<w:tr>`)
				for _, header := range table.Headers {
					content.WriteString(`<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>`)
					content.WriteString(xmlEscape(header))
					content.WriteString(`</w:t></w:r></w:p></w:tc>`)
				}
				content.WriteString(`</w:tr>`)
			}

			// Рядки
			for _, row := range table.Rows {
				content.WriteString(`<w:tr>`)
				for _, cell := range row {
					content.WriteString(`<w:tc><w:p><w:r><w:t>`)
					content.WriteString(xmlEscape(cell))
					content.WriteString(`</w:t></w:r></w:p></w:tc>`)
				}
				content.WriteString(`</w:tr>`)
			}

			content.WriteString(`</w:tbl>`)
		}

		// Розділювач
		if i < len(allData)-1 {
			content.WriteString(`<w:p><w:r><w:t>---</w:t></w:r></w:p>`)
		}
	}

	content.WriteString(`</w:body></w:document>`)
	return content.String()
}

// xmlEscape екранує спеціальні символи для XML
func xmlEscape(s string) string {
	var buf bytes.Buffer
	xml.EscapeText(&buf, []byte(s))
	return buf.String()
}

// getRelsXML повертає .rels XML
func getRelsXML() string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
}

// getDocumentRelsXML повертає document.xml.rels
func getDocumentRelsXML() string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>`
}

// getContentTypesXML повертає [Content_Types].xml
func getContentTypesXML() string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
}

// createExcelDocument створює об'єднаний Excel документ
func createExcelDocument(allData []DocumentData, outputPath string) error {
	if !strings.HasSuffix(strings.ToLower(outputPath), ".xlsx") {
		outputPath += ".xlsx"
	}

	f := excelize.NewFile()
	sheetIndex := 0

	for _, data := range allData {
		sheetIndex++
		sheetName := fmt.Sprintf("Sheet%d_%s", sheetIndex,
			strings.TrimSuffix(data.FileName, filepath.Ext(data.FileName)))

		// Обмеження на довжину назви аркуша (31 символ в Excel)
		if len(sheetName) > 31 {
			sheetName = sheetName[:31]
		}

		// Створити новий аркуш
		index, err := f.NewSheet(sheetName)
		if err != nil {
			continue
		}

		rowNum := 1

		// Додати назву файлу
		f.SetCellValue(sheetName, fmt.Sprintf("A%d", rowNum),
			fmt.Sprintf("Файл: %s", data.FileName))
		style, _ := f.NewStyle(&excelize.Style{
			Font: &excelize.Font{Bold: true, Size: 12},
		})
		f.SetCellStyle(sheetName, fmt.Sprintf("A%d", rowNum),
			fmt.Sprintf("A%d", rowNum), style)
		rowNum += 2

		// Додати текст
		for _, text := range data.Text {
			f.SetCellValue(sheetName, fmt.Sprintf("A%d", rowNum), text)
			rowNum++
		}

		if len(data.Text) > 0 {
			rowNum++
		}

		// Додати таблиці
		for _, table := range data.Tables {
			// Заголовки
			if len(table.Headers) > 0 {
				for colIdx, header := range table.Headers {
					cell := fmt.Sprintf("%s%d", getColumnName(colIdx), rowNum)
					f.SetCellValue(sheetName, cell, header)
					f.SetCellStyle(sheetName, cell, cell, style)
				}
				rowNum++
			}

			// Рядки даних
			for _, rowData := range table.Rows {
				for colIdx, cellData := range rowData {
					cell := fmt.Sprintf("%s%d", getColumnName(colIdx), rowNum)
					f.SetCellValue(sheetName, cell, cellData)
				}
				rowNum++
			}

			rowNum += 2 // Пропуск між таблицями
		}

		f.SetActiveSheet(index)
	}

	// Видалити дефолтний Sheet1
	f.DeleteSheet("Sheet1")

	return f.SaveAs(outputPath)
}

// getColumnName конвертує індекс колонки в назву (0 -> A, 1 -> B, etc.)
func getColumnName(colIdx int) string {
	name := ""
	colIdx++

	for colIdx > 0 {
		colIdx--
		name = string(rune('A'+colIdx%26)) + name
		colIdx /= 26
	}

	return name
}
