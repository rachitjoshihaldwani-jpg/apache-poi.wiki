
[Apache POI](https://www.tpointtech.com/apache-poi-excel-font) provides Java APIs for creating, reading, and modifying Microsoft Office documents. When working with Excel files, you can use Apache POI to format cells and customize their appearance, including changing the font name, font size, bold style, italic style, underline, and font color.

**What Is Apache POI Excel Font?**

An Excel font defines how text or numbers appear inside a cell. Apache POI provides the Font interface in the org.apache.poi.ssusermodel package to create and customize fonts.

A font can be associated with a cell style and then applied to an Excel cell.

For example, you can create a font and make its text bold:

Font font = workbook.createFont();
font.setBold(true);

The font can then be assigned to a cell style.

**Creating a Font in Apache POI**

The Workbook interface provides the createFont() method for creating a font.

Example:

Workbook workbook = new HSSFWorkbook();

Font font = workbook.createFont();
font.setFontName("Arial");
font.setFontHeightInPoints((short) 14);
font.setBold(true);

Here, the font is created with the Arial typeface, a 14-point size, and bold formatting.

Applying Font to an Excel Cell

To apply a font to a cell, first create a CellStyle and assign the font to it.

CellStyle style = workbook.createCellStyle();

Font font = workbook.createFont();
font.setFontName("Arial");
font.setFontHeightInPoints((short) 14);
font.setBold(true);

style.setFont(font);
cell.setCellStyle(style);

This allows you to control the appearance of the content stored in the cell.

Complete Example of Apache POI Excel Font

The following example creates an Excel workbook and applies a customized font to a cell:

import java.io.FileOutputStream;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;

public class FontExample {
    public static void main(String[] args) {
        try {
            Workbook workbook = new HSSFWorkbook();
            Sheet sheet = workbook.createSheet("Font Example");

            Row row = sheet.createRow(0);
            Cell cell = row.createCell(0);

            cell.setCellValue("Apache POI Excel Font");

            Font font = workbook.createFont();
            font.setFontName("Arial");
            font.setFontHeightInPoints((short) 16);
            font.setBold(true);

            CellStyle style = workbook.createCellStyle();
            style.setFont(font);

            cell.setCellStyle(style);

            FileOutputStream output =
                    new FileOutputStream("FontExample.xls");

            workbook.write(output);
            output.close();
            workbook.close();

            System.out.println("Excel file created successfully.");

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}

In this example, Apache POI creates a workbook and worksheet, adds text to a cell, creates a customized font, and applies that font through a cell style.

**Setting Font Name**

You can use setFontName() to specify the font family.

font.setFontName("Times New Roman");

You can replace the font name with another font installed on the system.

Setting Font Size

The setFontHeightInPoints() method can be used to specify the font size.

font.setFontHeightInPoints((short) 18);

This sets the font size to 18 points.

**Making Text Bold**

Use setBold(true) to make the cell's text bold.

font.setBold(true);

To remove bold formatting:

font.setBold(false);
Making Text Italic

The setItalic() method applies italic formatting.

font.setItalic(true);

This can be useful for subtitles, notes, or other emphasized content.

Applying Underline

Apache POI provides the setUnderline() method for adding an underline.

font.setUnderline(Font.U_SINGLE);

You can choose the appropriate underline style provided by Apache POI.

Changing Font Color

You can also change the font color by using setColor().

font.setColor(IndexedColors.BLUE.getIndex());

For example, the following code creates a red font:

font.setColor(IndexedColors.RED.getIndex());
Combining Multiple Font Properties

Multiple formatting properties can be applied to the same font.

Font font = workbook.createFont();

font.setFontName("Calibri");
font.setFontHeightInPoints((short) 14);
font.setBold(true);
font.setItalic(true);
font.setColor(IndexedColors.BLUE.getIndex());
font.setUnderline(Font.U_SINGLE);

This allows you to create a customized appearance for Excel cell content.

Why Use Apache POI for Excel Formatting?

Apache POI is useful when Java applications need to generate or modify Excel documents programmatically. It provides APIs for working with workbooks, sheets, rows, cells, and formatting features.

Using font formatting, developers can create more readable and professionally structured spreadsheets. Apache POI can also be used for other Excel operations such as creating cells, merging cells, applying borders, and modifying cell properties.

Important Points to Remember
Use workbook.createFont() to create a font.
Use font.setFontName() to change the font family.
Use font.setFontHeightInPoints() to specify the font size.
Use font.setBold() for bold text.
Use font.setItalic() for italic text.
Use font.setUnderline() to underline text.
Use font.setColor() to change the font color.
Apply the font to a CellStyle before assigning the style to a cell.

**Conclusion**

Apache POI Excel Font provides a convenient way to customize the appearance of Excel cell content using Java. By creating a Font object and applying it through a CellStyle, developers can control font names, sizes, colors, bold formatting, italics, and underlining.

Understanding font formatting is an important part of working with Excel files programmatically. Once you learn how to use Apache POI fonts, you can combine them with other formatting features to create well-structured and professional Excel spreadsheets.