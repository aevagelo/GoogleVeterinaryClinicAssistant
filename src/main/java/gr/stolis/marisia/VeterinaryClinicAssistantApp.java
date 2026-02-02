package gr.stolis.marisia;

import com.google.api.client.auth.oauth2.Credential;
import com.google.api.client.extensions.java6.auth.oauth2.AuthorizationCodeInstalledApp;
import com.google.api.client.extensions.jetty.auth.oauth2.LocalServerReceiver;
import com.google.api.client.googleapis.auth.oauth2.GoogleAuthorizationCodeFlow;
import com.google.api.client.googleapis.auth.oauth2.GoogleClientSecrets;
import com.google.api.client.googleapis.javanet.GoogleNetHttpTransport;
import com.google.api.client.http.HttpTransport;
import com.google.api.client.json.JsonFactory;
import com.google.api.client.json.gson.GsonFactory;
import com.google.api.client.util.store.FileDataStoreFactory;
import com.google.api.services.drive.Drive;
import com.google.api.services.drive.DriveScopes;
import com.google.api.services.drive.model.File;
import com.google.api.services.drive.model.FileList;

import gr.stolis.marisia.exporters.doc.DimosAdespotaDocExporter;

import java.io.ByteArrayOutputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.Collections;
import java.util.List;
import java.util.logging.Logger;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

public class VeterinaryClinicAssistantApp {

    private static final Logger LOGGER = Logger.getLogger(VeterinaryClinicAssistantApp.class.getName());
    private static final String APPLICATION_NAME = "Google Drive Reader";
    private static final JsonFactory JSON_FACTORY = GsonFactory.getDefaultInstance();
    private static final java.io.File TOKENS_DIRECTORY = new java.io.File("tokens");
    private static final List<String> SCOPES = Collections.singletonList(DriveScopes.DRIVE_READONLY);

    private static Drive driveService;

    // Εξουσιοδότηση και δημιουργία του google Drive service
    private static Drive getDriveService() throws IOException {
        if (driveService == null) {
            try {
                HttpTransport httpTransport = GoogleNetHttpTransport.newTrustedTransport();
                InputStream in = VeterinaryClinicAssistantApp.class.getResourceAsStream("/credentials.json");
                GoogleClientSecrets clientSecrets = GoogleClientSecrets.load(JSON_FACTORY, new InputStreamReader(in));

                GoogleAuthorizationCodeFlow flow = new GoogleAuthorizationCodeFlow.Builder(
                        httpTransport, JSON_FACTORY, clientSecrets, SCOPES)
                        .setDataStoreFactory(new FileDataStoreFactory(TOKENS_DIRECTORY))
                        .setAccessType("offline")
                        .build();

                Credential credential = new AuthorizationCodeInstalledApp(flow, new LocalServerReceiver()).authorize("user");
                driveService = new Drive.Builder(httpTransport, JSON_FACTORY, credential)
                        .setApplicationName(APPLICATION_NAME)
                        .build();
            } catch (Exception e) {
                LOGGER.severe("Error getting Drive service: " + e.getMessage());
                throw new IOException("Failed to get Drive service", e);
            }
        }
        return driveService;
    }

    // Μέθοδος για να διαβάσετε το αρχείο και να επιστρέψετε ένα InputStream
    public InputStream readFromGDriveInputStream(String filename) throws IOException {
        Drive service = getDriveService();
        String fileId = findFileIdByName(service, filename);
        if (fileId == null) {
            LOGGER.warning("File not found: " + filename);
            return null;
        }

        // Επιστρέφει το InputStream απευθείας από την κλήση της λήψης
        return service.files().get(fileId).executeMediaAsInputStream();
    }

    // Μέθοδος για να διαβάσετε το αρχείο και να επιστρέψετε ένα byte[]
    public byte[] readFromGDriveBytes(String filename) throws IOException, FileNotFoundException {
        Drive service = getDriveService();
        String fileId = findFileIdByName(service, filename);
//        if (fileId == null) {
//            LOGGER.warning("File not found: " + filename);
//            return null;
//        }

        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            service.files().get(fileId).executeMediaAndDownloadTo(outputStream);
            return outputStream.toByteArray();
		} catch (IOException e) {
			LOGGER.severe("Error reading file content: " + e.getMessage());
			throw new IOException("Failed to read file content as bytes MARISIA");
        }
    }

    // Βοηθητική μέθοδος για την εύρεση του αναγνωριστικού (ID) του αρχείου με βάση το όνομα
    private static String findFileIdByName(Drive service, String filename) throws IOException, FileNotFoundException {
        FileList result = service.files().list()
                .setQ("name='" + filename + "' and mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'")
                .setFields("files(id)")
                .execute();
        
        List<File> files = result.getFiles();
        if (files != null && !files.isEmpty()) {
            return files.get(0).getId();
        }
        return new FileNotFoundException("File not found my dear Marisia: " + filename).getMessage();
    }

    // Κύρια μέθοδος για δοκιμή
    public static void main(String[] args) throws Exception {
    	
    	if (args.length > 0 && args[0].equals("createXlsx")) {
    		XlsxCreator.createXlsx(75f, 105f, 70f, 20f, 18f, 40f);
            return;
    	}
    	
        VeterinaryClinicAssistantApp reader = new VeterinaryClinicAssistantApp();

        // Παράδειγμα χρήσης με InputStream
        System.out.println("Reading file as InputStream...");
        try (InputStream inputStream = reader.readFromGDriveInputStream("adespota_2025_avegelo_copia.xlsx")) {
            if (inputStream != null) {
                // Εδώ μπορείτε να χρησιμοποιήσετε μια βιβλιοθήκη όπως η Apache POI για να διαβάσετε το περιεχόμενο
                XSSFWorkbook workbook = new XSSFWorkbook(inputStream);
                System.out.println("Workbook opened successfully! Number of sheets: " + workbook.getNumberOfSheets());
                workbook.close();
            }
        } catch (IOException e) {
            e.printStackTrace();
        }

        System.out.println("-----------------------------------");

        // Παράδειγμα χρήσης με byte[]
        System.out.println("Reading file as byte[]...");
        try {
            byte[] fileContent = reader.readFromGDriveBytes("adespota_2025_avegelo_copia.xlsx");
            if (fileContent != null) {
                // Εδώ μπορείτε να χρησιμοποιήσετε μια βιβλιοθήκη όπως η Apache POI για να διαβάσετε το περιεχόμενο
                try (InputStream inputStream = new java.io.ByteArrayInputStream(fileContent)) {
                    XSSFWorkbook workbook = new XSSFWorkbook(inputStream);
                    System.out.println("Workbook opened successfully from byte array! Number of sheets: " + workbook.getNumberOfSheets());
                    DimosAdespotaDocExporter exporter = new DimosAdespotaDocExporter();
                    XWPFDocument exportedDoc = exporter.export(workbook, "Αύγουστος", 2025, null);
                    try (FileOutputStream out = new FileOutputStream("C:\\Users\\apostolos\\Documents\\exported_document_Αύγουστος_2025.docx")) {
                    	exportedDoc.write(out);
                    }
                    workbook.close();
                }
            }
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}