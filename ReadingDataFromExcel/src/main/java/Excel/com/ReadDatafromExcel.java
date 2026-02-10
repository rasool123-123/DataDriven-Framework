package Excel.com;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadDatafromExcel {
	public static void main(String[]args) throws IOException {
		//Excelfile->workbook->sheets->Rows->cells
		FileInputStream file = new FileInputStream("C:\\Users\\HP\\eclipse-workspace\\ReadingDataFromExcel\\exceldata\\dummy_users.xlsx");
		XSSFWorkbook workbook = new XSSFWorkbook(file);
	XSSFSheet sheet	= workbook.getSheet("Dummy Users");
	
int totalrows=	sheet.getLastRowNum();
int totalcells = sheet.getRow(1).getLastCellNum();
System.out.println("Total number of rows are"+totalrows)
;
System.out.println("Total number of cells are"+totalcells);

for(int r =0;r<=totalrows;r++) {
	XSSFRow currentrow = sheet.getRow(r);
	for(int c=0;c<totalcells;c++) {
		XSSFCell cell = currentrow.getCell(c);
				System.out.println(cell.toString()+ "\t");
		
	}
	System.out.println();
}
workbook.close();
file.close();
	}

}

