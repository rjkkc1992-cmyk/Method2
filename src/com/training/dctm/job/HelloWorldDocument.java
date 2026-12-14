

package com.training.dctm.job;

import com.documentum.fc.client.DfQuery;
import com.documentum.fc.client.IDfCollection;
import com.documentum.fc.client.IDfModule;
import com.documentum.fc.client.IDfQuery;
import com.documentum.fc.client.IDfSession;
import com.documentum.fc.common.DfLogger;
import com.documentum.fc.methodserver.IDfMethod;

import java.io.FileOutputStream;
import java.io.PrintWriter;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class HelloWorldDocument implements IDfModule, IDfMethod {

    @Override
    public int execute(Map map, PrintWriter printWriter) throws Exception {
        List<Map<String, String>> documents = new ArrayList<>();
        DfcSessionUtil dfcSessionUtil = null;
        IDfSession dfcSession = null;
        IDfCollection collection = null;
        try {
            DfLogger.info(this, "Checking Method Execution", null, null);
            JobDefaultArguments jobDefaultArguments = parseArguments(map);
            dfcSessionUtil = new DfcSessionUtil();
            dfcSession = dfcSessionUtil.getSession(jobDefaultArguments.getUserName(), "", jobDefaultArguments.getDocbaseName());
            DfLogger.info(this, dfcSession.getDBMSName(), null, null);
            DfLogger.info(this, "Executing DQL Query", null, null);
            String dql = "SELECT r_object_id, audited_obj_id, object_name, user_name, event_name, time_stamp FROM dm_audittrail WHERE object_type = 'training_document' AND time_stamp >= DATEADD(day, -1, DATE(NOW)) ORDER BY time_stamp DESC";
            IDfQuery query = new DfQuery();
            query.setDQL(dql);
            collection = query.execute(dfcSession, IDfQuery.DF_READ_QUERY);
            
            while (collection.next()) {
                Map<String, String> document = new HashMap<>();
                DfLogger.info(this, "Processing Document", null, null);
                document.put("auditedobjectid", collection.getString("audited_obj_id"));
                document.put("objectname", collection.getString("object_name"));
                document.put("username", collection.getString("user_name"));
                document.put("eventname", collection.getString("event_name"));
                document.put("timestamp", collection.getString("time_stamp"));
                documents.add(document);
                generateExcel(documents, jobDefaultArguments.getContentFolderPath());
                DfLogger.info(this, "genearate file executed}",null ,null );
            }
        } catch (Exception e) {
            DfLogger.info(this, "Exception occur:{0}", new String[]{e.getMessage()}, e);
            throw new Exception(e);
        } finally {
            if (collection != null) {
                try {
                    collection.close();
                } catch (Exception e) {
                    DfLogger.error(this, "Error closing collection: {0}", new String[]{e.getMessage()}, e);
                }
            }
            if (dfcSession != null) {
                dfcSessionUtil.releaseSession(dfcSession);
            }
        }
        return 0;
    }

    public JobDefaultArguments parseArguments(Map<Object, Object> map) {
        JobDefaultArguments jobDefaultArguments = new JobDefaultArguments();
        for (Map.Entry<Object, Object> entryObj : map.entrySet()) {
            String key = (String) entryObj.getKey();
            String[] value = (String[]) entryObj.getValue();
            DfLogger.info(this, "Key: " + key, null, null);
            if (key.equals("user_name")) {
                jobDefaultArguments.setUserName(value[0]);
            }
            if (key.equals("docbase_name")) {
                jobDefaultArguments.setDocbaseName(value[0]);
            }
            if (key.equals("excelFilePath")) {
                jobDefaultArguments.setContentFolderPath(value[0]);
            }
        }
        return jobDefaultArguments;
    }

    private static void generateExcel(List<Map<String, String>> documents, String excelFilePath) {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Audittrail-Training Documents");
        Row headerRow = sheet.createRow(0);
        String[] headers = {"Audit Trail Object ID", "Audited Object ID", "Object Name", "User Name", "Event Name", "Time Stamp"};
        for (int i = 0; i < headers.length; i++) {
            headerRow.createCell(i).setCellValue(headers[i]);
        }

        int rowNum = 1;
        for (Map<String, String> document : documents) {
            Row row = sheet.createRow(rowNum++);
            row.createCell(0).setCellValue(document.get("auditedobjectid"));
            row.createCell(1).setCellValue(document.get("objectname"));
            row.createCell(2).setCellValue(document.get("username"));
            row.createCell(3).setCellValue(document.get("eventname"));
            row.createCell(4).setCellValue(document.get("timestamp"));
        }

        try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
            workbook.write(fileOut);
        } catch (Exception e) {
            DfLogger.error(excelFilePath, "Error writing Excel file: {0}", new String[]{e.getMessage()}, e);
        }
    }
}
