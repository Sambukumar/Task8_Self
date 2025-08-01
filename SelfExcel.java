import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.sql.Date;
import java.text.SimpleDateFormat;
//import java.util.Iterator;

import javax.print.DocFlavor.STRING;

import org.apache.poi.sl.usermodel.*;
import org.apache.poi.sl.usermodel.Sheet;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import com.alibaba.excel.metadata.Cell;

import org.apache.poi.xssf.usermodel.*;

public class SelfExcel {

	public static void main(String[] args)  {
		String excelpath=".\\datafiles\\fileeg.xlsx";
		try {
			//String excelpath=".\\datafiles\\fileeg.xlsx";
			FileInputStream inputstream= new FileInputStream(excelpath);

			XSSFWorkbook workbook = new XSSFWorkbook(inputstream);
			//XSSFSheet sheet= workbook.getSheet("Sheet1");
			XSSFSheet sheet= workbook.getSheetAt(0);
			//getting the num of rows in the excel
			int rowcount= sheet.getPhysicalNumberOfRows();
			//getting the number of columns in the excel sheet
			int colcount=sheet.getRow(0).getPhysicalNumberOfCells();

			for(int i=0;i<rowcount;i++)
			{
				XSSFRow row= sheet.getRow(i);

				for(int j=0; j<colcount;j++)
				{
					XSSFCell cell=row.getCell(j);

					switch (cell.getCellType()) {
					case NUMERIC:
						if (DateUtil.isCellDateFormatted(cell)) {
			                Date date = (Date) cell.getDateCellValue();
			                System.out.print(DateFormat(date));
			                
			            } else {
			                double num = cell.getNumericCellValue();
			                System.out.print(formatNumericValue(num));
			               
			            }
						break;
					case STRING:
						System.out.print(cell.getStringCellValue());
						break;
					case BOOLEAN:
						System.out.print(cell.getBooleanCellValue());
					    break;

					default:
						break;
					}
					System.out.print("|");

				}
				System.out.println();
			}

		} catch (FileNotFoundException e) {

			e.printStackTrace();
		} catch (IOException e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}

	}

	private static String DateFormat(Date date) {
		
		return new SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(date);
	}

	private static String formatNumericValue(double num) {
		if (num == (long) num) {
	        return String.valueOf((long) num);  // Return as integer
	    } else {
	        return String.valueOf(num);  // Return with decimals
	    }
	}

}
