package RishabhProject.DataDrivenProject;


import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelUtils {
	
	public static FileInputStream fileInput;
	public static FileOutputStream 	fileOutput;
	public static XSSFWorkbook 	Workbook;
	public static XSSFSheet  	Sheet;
	public static XSSFRow    	Row;	
	public static XSSFCell     Cell;
	public static CellStyle style;

	// Method to get the row count of a sheet
	public static int getRowCount(String ExcelFile, String ExcelSheet) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);   			// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);		  			// Create a workbook and get the sheet
		Sheet = Workbook.getSheet(ExcelSheet);		  			// Get the row count
		int rowCount = Sheet.getLastRowNum();		  			// Get the row count
		System.out.println("Total number of rows: "+rowCount);  // Print the row count
		Workbook.close();   									// Close the workbook and file input stream		
		fileInput.close();										// Close the workbook and file input stream	
		return rowCount;										// Return the row count
	}
	
	// Method to get the cell count of a row
	public static int getCellCount(String ExcelFile, String ExcelSheet, int rowNum) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);					// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);						// Create a workbook and get the sheet	
		Sheet = Workbook.getSheet(ExcelSheet);						// Get the row and cell count
		Row = Sheet.getRow(rowNum);									// Get the row and cell count
		int cellCount = Row.getLastCellNum();						// Get the row and cell count
		System.out.println("Total number of cells: "+cellCount);  	// Print the row and cell count
		Workbook.close();											// Close the workbook and file input stream
		fileInput.close();											// Close the workbook and file input stream	
		return cellCount;											// Return the row and cell count
	}

	// Method to get the cell data of a cell
	public static String getCellData(String ExcelFile, String ExcelSheet, int rowNum, int cellNum) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);				// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);					// Create a workbook and get the sheet	
		Sheet = Workbook.getSheet(ExcelSheet);					// Get the row and cell data
		Row = Sheet.getRow(rowNum);								// Get the row and cell data	
		Cell = Row.getCell(cellNum);
		
		String CellData;
		try
		{
			//Data = Cell.toString();	
			DataFormatter formatter = new DataFormatter();      // Create a DataFormatter to format the cell value as a string
			CellData = formatter.formatCellValue(Cell);      	// Format the cell value as a string and return it
		}
		catch(Exception e)                                  	// If there is an exception, return an empty string
		{
			CellData = "";										// If there is an exception, return an empty string
		}
		Workbook.close();									   // Close the workbook and file input stream	
		fileInput.close();											
		return CellData;									   // Return the cell data		
	}
	
	public static void setCellData(String ExcelFile, String ExcelSheet, int rowNum, int cellNum, String data) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);				// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);					// Create a workbook and get the sheet	
		Sheet = Workbook.getSheet(ExcelSheet);					// Get the row and cell data
		Row = Sheet.getRow(rowNum);								// Get the row and cell data	
		Cell = Row.createCell(cellNum);							// Create a new cell if it doesn't exist
		Cell.setCellValue(data);								// Set the cell value
		
		fileOutput = new FileOutputStream(ExcelFile);			// Open the file output stream
		Workbook.write(fileOutput);								// Write the changes to the Excel file
		fileOutput.close();									   // Close the file output stream
		Workbook.close();									   // Close the workbook and file input stream	
		fileInput.close();
	}
	
	public static void fillGreenColor(String ExcelFile, String ExcelSheet, int rowNum, int cellNum) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);				// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);					// Create a workbook and get the sheet	
		Sheet = Workbook.getSheet(ExcelSheet);					// Get the row and cell data
		Row = Sheet.getRow(rowNum);								// Get the row and cell data	
		Cell = Row.getCell(cellNum);							// Get the cell
		
		style = Workbook.createCellStyle();						// Create a new cell style
		style.setFillForegroundColor(IndexedColors.GREEN.getIndex());				// Set the fill foreground color to Green
		style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
		Cell.setCellStyle(style);								// Set the cell style
		
		fileOutput = new FileOutputStream(ExcelFile);			// Open the file output stream
		Workbook.write(fileOutput);								// Write the changes to the Excel file
		fileOutput.close();									   // Close the file output stream
		Workbook.close();									   // Close the workbook and file input stream	
		fileInput.close();
		
	}
	
	public static void fillRedColor(String ExcelFile, String ExcelSheet, int rowNum, int cellNum) throws IOException
	{
		fileInput = new FileInputStream(ExcelFile);				// Open the Excel file
		Workbook = new XSSFWorkbook(fileInput);					// Create a workbook and get the sheet	
		Sheet = Workbook.getSheet(ExcelSheet);					// Get the row and cell data
		Row = Sheet.getRow(rowNum);								// Get the row and cell data	
		Cell = Row.getCell(cellNum);							// Get the cell
		
		style = Workbook.createCellStyle();						// Create a new cell style
		style.setFillForegroundColor(IndexedColors.RED.getIndex());				// Set the fill foreground color to red
		style.setFillPattern(FillPatternType.SOLID_FOREGROUND);     // Set the fill pattern to solid foreground
		Cell.setCellStyle(style);								// Set the cell style
		
		fileOutput = new FileOutputStream(ExcelFile);			// Open the file output stream
		Workbook.write(fileOutput);								// Write the changes to the Excel file
		fileOutput.close();									   // Close the file output stream
		Workbook.close();									   // Close the workbook and file input stream	
		fileInput.close();
		
	}
	
}