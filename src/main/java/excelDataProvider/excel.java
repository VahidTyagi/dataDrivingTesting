package excelDataProvider;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.Test;

public class excel {
	
	@Test
	public void getExcel() throws IOException {
		
		FileInputStream fis = new FileInputStream("D:\\ExcelDataTestNG.xlsx");
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheetAt(0);
		int total_rows_count = sheet.getPhysicalNumberOfRows();
		//System.out.println(total_rows_count);
		
		XSSFRow row = sheet.getRow(0);
		//System.out.println(row);
		int columnCount = row.getLastCellNum();
		
		Object Data[][] = new Object[total_rows_count-1][columnCount];
		
		for(int i=0;i<total_rows_count-1;i++) {
			System.out.println("outer loop statrted");
			row=sheet.getRow(i+1);
			for(int j=0;j<columnCount;j++) {
				
				System.out.println(row.getCell(j)+ " ");
				
			}
			System.out.println("outer loop ended");
		}
	}

}
