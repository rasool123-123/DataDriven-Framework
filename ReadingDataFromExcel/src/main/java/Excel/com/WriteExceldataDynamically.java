package Excel.com;

import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Scanner;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteExceldataDynamically {
	
public static void main(String[]args) throws IOException{
	FileOutputStream file =new FileOutputStream("C:\\Users\\HP\\eclipse-workspace\\ReadingDataFromExcel\\exceldata\\dynamic_data2.xlsx");
	XSSFWorkbook workbook = new XSSFWorkbook();
	XSSFSheet sheet = workbook.createSheet("Data");
	Scanner sc = new Scanner(System.in);
	System.out.println("Enter the rows");
	int total_rows = sc.nextInt();
	System.out.println("Enter the cells");
	int total_cells = sc.nextInt();
	
	for(int r=0;r<=total_rows;r++) {
		XSSFRow row = sheet.createRow(r);
		for(int c=0;c<total_cells;c++) {
			//XSSFRow row = sheet.createRow(r);
			XSSFCell cell =row.createCell(c);
			cell.setCellValue(sc.next());
			
			
		}
	}
	workbook.write(file);
	workbook.close();
	file.close();
	System.out.println("File Created");
	
	
}

	


}
