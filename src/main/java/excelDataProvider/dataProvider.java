package excelDataProvider;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.DataProvider;
import org.testng.annotations.Test;

public class dataProvider {
	
	DataFormatter formatter = new DataFormatter();
	
	@Test(dataProvider="driveTest")
	public void testCaseData(String greeting, String call, String id) {
		
		System.out.println(greeting +"	" + call+"	" + id);
		//System.out.println(call);
		
	}
	
	@DataProvider(name="driveTest")
		public Object[][] getData() throws IOException
		{ 	// object is superset class of all dataTypes. : valueb int, string ya kuch bi ho, object liya wo sb samaj le lega.
		
			//Object[][] data = {{"hello", "text", "1"},{"bye", "message", "143"},{"solo", "call","453"}};// isko excel k through krna 
			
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
				row = sheet.getRow(i+1);
				for(int j=0;j<columnCount;j++) {
					
					//yadi int main tb bi String main he bejna
					XSSFCell cell=row.getCell(j);
					//formatter.formatCellValue(cell);
					Data[i][j]=formatter.formatCellValue(cell);
					
					
				}
			}
			
		
		
			return Data;
			
			
		}
	

}
