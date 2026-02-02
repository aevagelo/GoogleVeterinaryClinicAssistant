package gr.stolis.marisia.exporters.doc;

import java.io.FileOutputStream;
import java.text.DateFormatSymbols;
import java.time.LocalDate;
import java.time.Month;
import java.time.format.DateTimeFormatter;
import java.time.format.TextStyle;
import java.util.ArrayList;
import java.util.Collection;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.stream.Collectors;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;

public class DimosAdespotaDocExporter {

	public static final int TABLE_STYLE_SIMPLE = 1;
	public static final int TABLE_STYLE_BLUE = 2;
	
	private static final String COL_DATE = "date";
    private static final String COL_SPECIES = "species";
    private static final String COL_GENDER = "gender";
    private static final String COL_MICROCHIP = "microchip";
    private static final String COL_LOCATION = "location";
    private static final String COL_VACCINATION = "vaccination";
    private static final String COL_LEISHMANIA = "leishmania";
    private static final String COL_STERILIZATION = "sterilization";
    private static final String COL_DEWORMING = "deworming";
    private static final String COL_INJURY = "injury";
    private static final String COL_PRICE = "price";
	
    public XWPFDocument export(Workbook workbook, String monthInGreek, int selYear, String docxFilepath) throws Exception {
    	return export(workbook, monthInGreek, selYear, docxFilepath, TABLE_STYLE_SIMPLE);
    }
    
	public XWPFDocument export(Workbook workbook, String monthInGreek, int selYear, String docxFilepath, int tableStyle) throws Exception {
        XWPFDocument doc = new XWPFDocument();
        
        String monthInEnglish = convertMonthToEnglish(monthInGreek);
        String monthInGreekProper = translateMonth2(monthInEnglish, new Locale("el", "GR"));
        
        XWPFRun titleRun = doc.createParagraph().createRun();
        titleRun.setText(translateMonth2(monthInEnglish, new Locale("el")) + " " + selYear);
        titleRun.setBold(true);
		titleRun.setFontSize(16);
		titleRun.setFontFamily("Arial");
		titleRun.setColor("2F5496"); // Σκούρο μπλε
        
		List<Map<String, Object>> monthData = getMonthData(workbook, monthInGreek);
		
        //όλες οι γατεσ με σήμανση
        List<Map<String, Object>> cats = monthData
		        		.stream()
		        		.peek(System.out::println)
		        		.filter(l -> l.get("species").equals("γάτα"))
		        		.collect(Collectors.toList());
		
        List<Map<String, Object>> femaleDogs = monthData
		        		.stream()
		        		.peek(System.out::println)
		        		.filter(l -> l.get("species").equals("σκύλος") && l.get("gender").equals("θηλυκό") && l.get(COL_STERILIZATION).equals("ναι"))
		        		.collect(Collectors.toList());		

        List<Map<String, Object>> maleDogs = monthData
		        		.stream()
		        		.peek(System.out::println)
		        		.filter(l -> l.get("species").equals("σκύλος") && l.get("gender").equals("αρσενικό") && l.get(COL_STERILIZATION).equals("ναι"))
		        		.collect(Collectors.toList());		
		
        List<Map<String, Object>> lismaniaDogs = monthData
		        		.stream()
		        		.peek(System.out::println)
		        		.filter(l -> l.get(COL_LEISHMANIA)!=null && !l.get(COL_LEISHMANIA).toString().trim().equals(""))
		        		.collect(Collectors.toList());		

        List<Map<String, Object>> injured = monthData
		        		.stream()
		        		.peek(System.out::println)
		        		.filter(l -> l.get(COL_INJURY)!=null && l.get(COL_INJURY).equals("ναι"))
		        		.collect(Collectors.toList());
        
        switch (tableStyle) {
        case TABLE_STYLE_SIMPLE: 
        	createTable(doc, cats, "ΓΑΤΕΣ ΣΤΕΙΡΩΣΗ ΕΜΒΟΛΙΑΣΜΟΣ ΑΠΟΠΑΡΑΣΙΤΩΣΗ ΣΗΜΑΝΣΗ", COL_MICROCHIP.split(","));
        	createTable(doc, femaleDogs, "ΘΗΛΥΚΑ ΣΚΥΛΙΑ ΣΤΕΙΡΩΣΗ", COL_MICROCHIP.split(","));
        	createTable(doc, maleDogs, "ΑΡΣΕΝΙΚΑ ΣΚΥΛΙΑ ΣΤΕΙΡΩΣΗ", COL_MICROCHIP.split(","));
        	createTable(doc, lismaniaDogs, "ΕΜΒΟΛΙΑΣΜΟΣ ΑΠΟΠΑΡΑΣΙΤΩΣΗ ΣΗΜΑΝΣΗ ΤΕΣΤ ΛΕΙΣΜΑΝΙΑ", COL_MICROCHIP.split(","));
        	createTable(doc, injured, "ΤΡΑΥΜΑΤΙΣΜΟΣ", COL_MICROCHIP.split(","));
        	break;
		case TABLE_STYLE_BLUE:
			createStyledTable(doc, cats, "ΓΑΤΕΣ ΣΤΕΙΡΩΣΗ ΕΜΒΟΛΙΑΣΜΟΣ ΑΠΟΠΑΡΑΣΙΤΩΣΗ ΣΗΜΑΝΣΗ", COL_MICROCHIP.split(","));
			createStyledTable(doc, femaleDogs, "ΘΗΛΥΚΑ ΣΚΥΛΙΑ ΣΤΕΙΡΩΣΗ", COL_MICROCHIP.split(","));
			createStyledTable(doc, maleDogs, "ΑΡΣΕΝΙΚΑ ΣΚΥΛΙΑ ΣΤΕΙΡΩΣΗ", COL_MICROCHIP.split(","));
			createStyledTable(doc, lismaniaDogs, "ΕΜΒΟΛΙΑΣΜΟΣ ΑΠΟΠΑΡΑΣΙΤΩΣΗ ΣΗΜΑΝΣΗ ΤΕΣΤ ΛΕΙΣΜΑΝΙΑ", COL_MICROCHIP.split(","));
			createStyledTable(doc, injured, "ΤΡΑΥΜΑΤΙΣΜΟΣ", COL_MICROCHIP.split(","));
			break;
        }
        
        return doc;
	}

	private List<Map<String, Object>> getMonthData(Workbook workbook, String month) {
		DateTimeFormatter df = DateTimeFormatter.ofPattern("dd/MM/yyyy");
		
        Sheet sheet = workbook.getSheet(month);
		if (sheet == null) {
			throw new IllegalArgumentException("Sheet for month " + month + " not found.");
		}
        String monthNameGreek = sheet.getSheetName();
        String monthNameEnglish = convertMonthToEnglish(monthNameGreek);
        
        List<Map<String, Object>> monthData = new ArrayList<>();
        
        for (int i = 1; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;

            String dateStr = getCellString(row.getCell(0));
            if (dateStr==null || dateStr.equals(""))
            	break;
            LocalDate date = LocalDate.parse(dateStr, df);
            int year = date.getYear();

            Map<String, Object> record = new HashMap<>();
            record.put(COL_DATE, dateStr);
            record.put(COL_SPECIES, getCellString(row.getCell(1)));
            record.put(COL_GENDER, getCellString(row.getCell(2)));
            record.put(COL_MICROCHIP, getCellString(row.getCell(3)));
            record.put(COL_LOCATION, getCellString(row.getCell(4)));
            record.put(COL_VACCINATION, getCellString(row.getCell(5)));
            record.put(COL_LEISHMANIA, getCellString(row.getCell(6)));
            record.put(COL_STERILIZATION, getCellString(row.getCell(7)));
            record.put(COL_DEWORMING, getCellString(row.getCell(8)));
            record.put(COL_INJURY, getCellString(row.getCell(9)));
            record.put(COL_PRICE, getCellDouble(row.getCell(10)));

            monthData.add(record);
        }
        return monthData;
    }
    
	private void createTable (XWPFDocument doc, List<Map<String, Object>> data, String tableTitle, String[] columnsToShow) {
    	doc.createParagraph().createRun().setText(tableTitle);
    	XWPFTable table = doc.createTable();
        XWPFTableRow header = table.getRow(0);
        header.getCell(0).setText(columnsToShow[0]);
        if (columnsToShow.length>1) {
        	for (int i = 1; i < columnsToShow.length; i++) {
				header.addNewTableCell().setText(columnsToShow[i]);
			}
        }
        
        for (Map<String, Object> rec : data) {
            XWPFTableRow row = table.createRow();
            for (int i = 0; i < columnsToShow.length; i++) {
            	row.getCell(i).setText(String.valueOf(rec.get(columnsToShow[i])));
			}
        }
        // Προσθήκη κενής παραγράφου μετά τον πίνακα
 		XWPFParagraph spacingParagraph = doc.createParagraph();
 		spacingParagraph.setSpacingAfter(200);
    }
    
    private void createStyledTable(XWPFDocument doc, List<Map<String, Object>> data, 
            String tableTitle, String[] columnsToShow) {

		// Δημιουργία και μορφοποίηση τίτλου
		XWPFParagraph titleParagraph = doc.createParagraph();
		titleParagraph.setAlignment(ParagraphAlignment.CENTER);
		titleParagraph.setSpacingAfter(400); // Απόσταση μετά τον τίτλο
		
		XWPFRun titleRun = titleParagraph.createRun();
		titleRun.setText(tableTitle);
		titleRun.setBold(true);
		titleRun.setFontSize(16);
		titleRun.setFontFamily("Arial");
		titleRun.setColor("2F5496"); // Σκούρο μπλε
		
		// Δημιουργία πίνακα
		XWPFTable table = doc.createTable();
		table.setWidth("100%");
		
		// Δημιουργία header row
		XWPFTableRow headerRow = table.getRow(0);
		headerRow.setHeight(400); // Ύψος γραμμής
		
		// Μορφοποίηση κελιών header
		for (int i = 0; i < columnsToShow.length; i++) {
			XWPFTableCell cell;
			if (i == 0) {
				cell = headerRow.getCell(0);
			} else {
				cell = headerRow.addNewTableCell();
			}
			
			cell.setText(columnsToShow[i]);
			cell.setColor("D0DCEA"); // Ανοιχτό μπλε φόντο
			
			// Μορφοποίηση κειμένου header
			XWPFParagraph paragraph = cell.getParagraphs().get(0);
			paragraph.setAlignment(ParagraphAlignment.CENTER);
			
			XWPFRun run = paragraph.getRuns().get(0);
			run.setBold(true);
			run.setFontFamily("Arial");
			run.setFontSize(12);
			run.setColor("1F376B"); // Σκούρο μπλε κείμενο
		}
		
		// Προσθήκη δεδομένων
		for (Map<String, Object> rec : data) {
			XWPFTableRow row = table.createRow();
			
			for (int i = 0; i < columnsToShow.length; i++) {
				XWPFTableCell cell = row.getCell(i);
				Object value = rec.get(columnsToShow[i]);
				cell.setText(value != null ? String.valueOf(value) : "");
				
				// Εναλλασσόμενο χρώμα φόντου για ευανάγνωστη
				if (table.getRows().indexOf(row) % 2 == 1) {
					cell.setColor("F5F5F5"); // Γκρι φόντο για ζυγές γραμμές
				}
				
				// Κεντράρισμα κειμένου στα κελιά
				XWPFParagraph paragraph = cell.getParagraphs().get(0);
				paragraph.setAlignment(ParagraphAlignment.CENTER);
			}
		}
		
		// Προσθήκη κενής παραγράφου μετά τον πίνακα
		XWPFParagraph spacingParagraph = doc.createParagraph();
		spacingParagraph.setSpacingAfter(400);
	}
    
    private String getCellString(Cell cell) {
        if (cell == null) return "";
        return switch (cell.getCellType()) {
            case STRING -> cell.getStringCellValue();
            case NUMERIC -> String.valueOf((long) cell.getNumericCellValue());
            default -> "";
        };
    }

    private double getCellDouble(Cell cell) {
        if (cell == null) return 0;
        if (cell.getCellType() == CellType.NUMERIC) return cell.getNumericCellValue();
        try {
            return Double.parseDouble(cell.getStringCellValue());
        } catch (Exception e) {
            return 0;
        }
    }
    
    private String convertMonthToEnglish(String greekMonth) {
        return switch (greekMonth.toLowerCase()) {
            case "ιανουάριος" -> "January";
            case "φεβρουάριος" -> "February";
            case "μάρτιος" -> "March";
            case "απρίλιος" -> "April";
            case "μάιος" -> "May";
            case "ιούνιος" -> "June";
            case "ιούλιος" -> "July";
            case "αύγουστος" -> "August";
            case "σεπτέμβριος" -> "September";
            case "οκτώβριος" -> "October";
            case "νοέμβριος" -> "November";
            case "δεκέμβριος" -> "December";
            default -> greekMonth;
        };
    }
    
    public String translateMonth(String englishMonth, Locale targetLocale) {
        try {
            Month month = Month.valueOf(englishMonth.toUpperCase());
            return month.getDisplayName(TextStyle.FULL, targetLocale);
        } catch (IllegalArgumentException e) {
            return "Invalid month: " + englishMonth;
        }
    }
    
    public String translateMonth2(String englishMonth, Locale targetLocale) {
        DateFormatSymbols symbols = new DateFormatSymbols(targetLocale);
        String[] months = symbols.getMonths();
        
        // Create English month names for mapping
        String[] englishMonths = new DateFormatSymbols(Locale.ENGLISH).getMonths();
        
        for (int i = 0; i < englishMonths.length; i++) {
            if (englishMonths[i].equalsIgnoreCase(englishMonth)) {
                return months[i];
            }
        }
        return "Month not found";
    }
    
    private String getGreekLabelFor(String colName) {
    	return switch (colName) {
	    	case COL_DATE -> "Ημερομηνία";
	        case COL_SPECIES -> "Είδος";
	        case COL_GENDER -> "Φύλο";
	        case COL_MICROCHIP -> "Μικροτσίπ";
	        case COL_LOCATION -> "Τόπος Περισυλλογής";
	        case COL_VACCINATION -> "Εμβολιασμός";
	        case COL_LEISHMANIA -> "Έλεγχος Λεισμάνια";
	        case COL_STERILIZATION -> "Στείρωση";
	        case COL_DEWORMING -> "Αποπαρασίτωση";
	        case COL_INJURY -> "Τραυματισμός";
	        case COL_PRICE -> "Τιμή";
	        default -> throw new IllegalArgumentException("Unexpected value: " + colName);
    	};
    }
}
