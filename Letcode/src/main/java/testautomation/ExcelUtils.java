package testautomation;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileInputStream;
import java.io.IOException;

public class ExcelUtils {

    private Workbook workbook;
    private Sheet sheet;

    public ExcelUtils(String excelPath, int sheetIndex) throws IOException {
        FileInputStream fis = new FileInputStream(excelPath);
        workbook = new XSSFWorkbook(fis);
        sheet = workbook.getSheetAt(sheetIndex);
    }

    public int getRowCount() {
        return sheet.getLastRowNum();
    }

    public String getCellData(int row, int col) {
        Row r = sheet.getRow(row);
        Cell c = r.getCell(col);
        c.setCellType(CellType.STRING);
        return c.getStringCellValue();
    }

    public void closeWorkbook() throws IOException {
        workbook.close();
    }
}
