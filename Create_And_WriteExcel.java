import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.*;

import com.alibaba.excel.metadata.Cell;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.sql.Date;
import java.text.SimpleDateFormat;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileOutputStream;
import java.io.IOException;

public class Create_And_WriteExcel {

	public static void main(String[] args) throws FileNotFoundException {
		// Create a new workbook
		


			Workbook workbook = new XSSFWorkbook();

			// Create a sheet
			Sheet sheet= workbook.createSheet("Sheet1");

			// Create header row
			Row headerRow = sheet.createRow(0);

			String[] headers = { "Name", "Age", "Email"};

			// Create header cells with styling
			CellStyle headerStyle = workbook.createCellStyle();
			Font headerFont = workbook.createFont();
			headerFont.setBold(true);
			headerStyle.setFont(headerFont);

			for(int i=0;i<headers.length;i++)
			{
				org.apache.poi.ss.usermodel.Cell cell=  headerRow.createCell(i);
				cell.setCellValue(headers[i]);
				cell.setCellStyle(headerStyle);
			}

			// Sample data
			Object[][] data = {
					{"John Doe", 30, "john@test.com"},
					{"Jane Doe", 28, "john@test.com"},
					{"Bob Smith", 35, "jacky@test.com"},
					{"Swapnil", 37, "Swapnil@test.com"}
			};

			for(int i=0;i<data.length;i++)
			{
				Row row=sheet.createRow(i+1);
				{
					for(int j=0;j<data[i].length;j++)
					{
						org.apache.poi.ss.usermodel.Cell cell = row.createCell(j);

						// Handle different data types
						if (data[i][j] instanceof Integer) {
							cell.setCellValue((Integer) data[i][j]);
						} else if (data[i][j] instanceof Double) {
							cell.setCellValue((Double) data[i][j]);
						} else {
							cell.setCellValue(data[i][j].toString());
						}
					}
				}

			}

			// Auto-size columns
			for (int i = 0; i < headers.length; i++) {
				sheet.autoSizeColumn(i);
			}

			// Save the file
			FileOutputStream outputStream = new FileOutputStream(".\\datafiles\\Employee_Details.xlsx");
			try {
				workbook.write(outputStream);
			} catch (IOException e) {
				// TODO Auto-generated catch block
				e.printStackTrace();
			}
			System.out.println("Data exported to Excel successfully!");

		
	}

}
