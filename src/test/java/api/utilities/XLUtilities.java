package api.utilities;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFRow;

public class XLUtilities {

    public FileInputStream fi;
    public FileOutputStream fo;
    public XSSFWorkbook workbook;
    public XSSFSheet sheet;
    public XSSFRow row;
    public XSSFCell cell;
    public CellStyle style;
    String path;

    public XLUtilities(String path)
    {
        this.path = path;
    }

    public int getRowCount(String sheetName) throws IOException
    {
        fi = new FileInputStream(path);
        workbook = new XSSFWorkbook(fi);
        sheet = workbook.getSheet(sheetName);

        int rowcount = sheet.getLastRowNum();

        workbook.close();
        fi.close();

        return rowcount;
    }

    public int getCellCount(String sheetName, int rownum) throws IOException
    {
        fi = new FileInputStream(path);
        workbook = new XSSFWorkbook(fi);
        sheet = workbook.getSheet(sheetName);
        row = sheet.getRow(rownum);

        int cellcount = row.getLastCellNum();

        workbook.close();
        fi.close();

        return cellcount;
    }

    public String getCellData(String sheetName, int rownum, int colnum) throws IOException
    {
        fi = new FileInputStream(path);
        workbook = new XSSFWorkbook(fi);
        sheet = workbook.getSheet(sheetName);
        row = sheet.getRow(rownum);
        cell = row.getCell(colnum);

        String data = "";

        if(cell != null)
        {
            switch(cell.getCellType())
            {
                case STRING:
                    data = cell.getStringCellValue();
                    break;

                case NUMERIC:
                    if(DateUtil.isCellDateFormatted(cell))
                    {
                        data = cell.getDateCellValue().toString();
                    }
                    else
                    {
                        long num = (long) cell.getNumericCellValue();
                        data = String.valueOf(num);
                    }
                    break;

                case BOOLEAN:
                    data = String.valueOf(cell.getBooleanCellValue());
                    break;

                default:
                    data = "";
            }
        }

        workbook.close();
        fi.close();

        return data;
    }
}