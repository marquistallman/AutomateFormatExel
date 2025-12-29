using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

// 1. Validar argumentos
if (args.Length == 0)
{
    Console.WriteLine("Por favor, proporcione la ruta del archivo Excel como argumento.");
    return;
}

string inputPath = args[0];

// 2. Validar existencia del archivo
if (!File.Exists(inputPath))
{
    Console.WriteLine($"El archivo no existe: {inputPath}");
    return;
}

// 3. Definir ruta de salida (mismo nombre, extensión .docx)
string outputPath = Path.ChangeExtension(inputPath, ".docx");

try
{
    Console.WriteLine($"Leyendo Excel: {inputPath}");
    
    // Abrir Excel
    using var workbook = new XLWorkbook(inputPath);
    var worksheet = workbook.Worksheet(1); // Leemos la primera hoja

    Console.WriteLine($"Creando Word: {outputPath}");

    // Crear documento Word
    using var wordDocument = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
    var mainPart = wordDocument.AddMainDocumentPart();
    mainPart.Document = new Document();
    var body = mainPart.Document.AppendChild(new Body());

    // 1. Obtener encabezados de la fila 2 (Categorías)
    var headerRow = worksheet.Row(2);
    var headers = new Dictionary<int, string>();
    int profesionalColIndex = -1;

    foreach (var cell in headerRow.CellsUsed())
    {
        string headerText = cell.GetString();
        headers[cell.Address.ColumnNumber] = headerText;

        // Identificar la columna "profesional" para el filtro
        if (string.Equals(headerText.Trim(), "profesional", StringComparison.OrdinalIgnoreCase))
        {
            profesionalColIndex = cell.Address.ColumnNumber;
        }
    }

    // 2. Iterar sobre las filas de datos (asumiendo que empiezan en la fila 3)
    var dataRows = worksheet.RowsUsed(r => r.RowNumber() > 2);

    foreach (var row in dataRows)
    {
        // Filtro: Solo procesar si se encontró la columna "profesional" y el valor es "JENY"
        if (profesionalColIndex != -1)
        {
            string profesionalValue = row.Cell(profesionalColIndex).GetValue<string>();
            if (!string.Equals(profesionalValue.Trim(), "JENY", StringComparison.OrdinalIgnoreCase))
            {
                continue; // Saltar esta fila si no coincide
            }
        }

        foreach (var header in headers)
        {
            string category = header.Value;

            // Omitir la categoría "profesional" en el documento Word
            if (string.Equals(category.Trim(), "profesional", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var cell = row.Cell(header.Key);
            string value;

            // Requisito: Si la categoría inicia con %, formatear como porcentaje entero
            if (category.Trim().StartsWith("%") && cell.DataType == XLDataType.Number)
            {
                value = cell.GetValue<double>().ToString("P0");
            }
            else
            {
                // Conservar el formato visual de Excel (fechas, monedas, etc.)
                value = cell.GetFormattedString();
            }

            // Requisito: Si es columna "contratista", valor en mayúsculas
            if (string.Equals(category.Trim(), "contratista", StringComparison.OrdinalIgnoreCase))
            {
                value = value.ToUpper();
            }

            // Requisito: Títulos con primera letra mayúscula y en negrilla
            if (!string.IsNullOrEmpty(category))
            {
                category = char.ToUpper(category[0]) + category.Substring(1);
            }

            // 1. Párrafo del Título (Categoría) - Alineación izquierda por defecto
            var pTitle = new Paragraph();
            pTitle.Append(new Run(new RunProperties(new Bold()), new Text(category)));
            body.Append(pTitle);

            // 2. Párrafo del Valor (Contenido)
            var pValue = new Paragraph();
            string catLower = category.ToLower();
            if (catLower.Contains("aspecto legal") || catLower.Contains("aspecto administrativo") || catLower.Contains("objeto"))
            {
                pValue.Append(new ParagraphProperties(new Justification() { Val = JustificationValues.Both }));
            }
            pValue.Append(new Run(new Text(value)));
            body.Append(pValue);

            // Agregar salto de línea al terminar cada categoría
            body.Append(new Paragraph());
        }
        // Agregar espacio (párrafo vacío) entre registros
        body.Append(new Paragraph());

        // Agregar una línea separadora al terminar cada fila
        body.Append(new Paragraph(
            new ParagraphProperties(
                new ParagraphBorders(
                    new BottomBorder() { Val = BorderValues.Single, Size = 12 }
                )
            )
        ));
    }

    mainPart.Document.Save();

    Console.WriteLine("Conversión completada exitosamente.");
}
catch (Exception ex)
{
    Console.WriteLine($"Ocurrió un error: {ex.Message}");
}
