package RishabhProject.DataDrivenProject;
import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadDataFromExcel {

	public static void main(String[] args) throws IOException {
		// Open the Excel file
		FileInputStream file = new FileInputStream(System.getProperty("user.dir")+"\\TestData\\BookDetails.xlsx");
		// Create a workbook and get the sheet
		XSSFWorkbook wb = new XSSFWorkbook(file);
		
		// Get the sheet and count rows and cells
		XSSFSheet sheet = wb.getSheet("Sheet1");
		int totalRow = sheet.getLastRowNum(); //6
		int totalCells = sheet.getRow(0).getLastCellNum(); //4
		
		System.out.println("Total number of rows: "+totalRow);
		System.out.println("Total number of cells: "+totalCells);
		
		for(int r=0; r<=totalRow; r++)
		{
			XSSFRow CurrentRow = sheet.getRow(r);
			for(int c=0; c<totalCells; c++)
			{
				XSSFCell CurrentCell = CurrentRow.getCell(c);
				System.out.print(CurrentCell.toString()+"\t");
			}
			System.out.println();
		}
		wb.close();
		file.close();
	}

}
