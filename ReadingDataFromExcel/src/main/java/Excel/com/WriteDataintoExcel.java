package Excel.com;

import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteDataintoExcel {

	public static void main(String[] args) throws IOException {
		FileOutputStream file =new  FileOutputStream("C:\\Users\\HP\\eclipse-workspace\\ReadingDataFromExcel\\exceldata\\data.xlsx");
		XSSFWorkbook workbook = new XSSFWorkbook();
		XSSFSheet sheet = workbook.createSheet("Data");
		XSSFRow row1 = sheet.createRow(0);
		row1.createCell(0).setCellValue(1);
		row1.createCell(1).setCellValue("Welcome Java");
		XSSFRow row2 = sheet.createRow(1);
		row2.createCell(0).setCellValue(2);
		row2.createCell(1).setCellValue("Welcome python");
		
		workbook.write(file);
		workbook.close();
		file.close();
		System.out.println("File created");
		
		
		

	}

}
