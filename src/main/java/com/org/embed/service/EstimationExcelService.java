package com.org.embed.service;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.util.List;
import java.util.Map;

@Service
public class EstimationExcelService {
    public byte[] generateEstimationExcel(Map<String, Object> json) throws Exception {

        Workbook workbook = new XSSFWorkbook();
        CellStyle headerStyle = createHeaderStyle(workbook);
        createPertSummarySheet(workbook, json, headerStyle);
        createWbsSheet(workbook, json, headerStyle);
        createEffortSheet(workbook, json, headerStyle);
        createPhasePlanSheet(workbook, json, headerStyle);
        createResourcesSheet(workbook, json, headerStyle);
        createTechnologyStackSheet(workbook, json, headerStyle);
        createAssumptionsSheet(workbook, json, headerStyle);
        createRisksSheet(workbook, json, headerStyle);
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        workbook.write(out);
        workbook.close();
        return out.toByteArray();
    }

    private void createPertSummarySheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("PERT SUMMARY");

        Row header = sheet.createRow(0);

        Cell c1 = header.createCell(0);
        c1.setCellValue("Summary");
        c1.setCellStyle(headerStyle);

        Cell c2 = header.createCell(1);
        c2.setCellValue("Hours");
        c2.setCellStyle(headerStyle);

        Map<String,Object> pert =
                (Map<String,Object>) json.get("project_pert_summary");

        if(pert == null) return;

        int rowIdx = 1;

        Map<String,Object> base =
                (Map<String,Object>) pert.get("base_estimation");

        if(base != null){
            for(String key : base.keySet()){
                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue(key);
                row.createCell(1).setCellValue(String.valueOf(base.get(key)));
            }
        }

        Map<String,Object> uat =
                (Map<String,Object>) pert.get("uat_support");

        if(uat != null){
            Row row = sheet.createRow(rowIdx++);
            row.createCell(0).setCellValue("UAT Hours");
            row.createCell(1).setCellValue(String.valueOf(uat.get("Uat_Hours")));
        }

        Map<String,Object> subtotal =
                (Map<String,Object>) pert.get("subtotal_before_contingency");

        if(subtotal != null){
            Row row = sheet.createRow(rowIdx++);
            row.createCell(0).setCellValue("Subtotal Before Contingency");
            row.createCell(1).setCellValue(String.valueOf(subtotal.get("Total_Hours")));
        }

        Map<String,Object> contingency =
                (Map<String,Object>) pert.get("contingency");

        if(contingency != null){
            Row row = sheet.createRow(rowIdx++);
            row.createCell(0).setCellValue("Contingency Hours");
            row.createCell(1).setCellValue(String.valueOf(contingency.get("contingency_hours")));
        }

        Map<String,Object> finalTotal =
                (Map<String,Object>) pert.get("final_project_totals");

        if(finalTotal != null){
            Row row = sheet.createRow(rowIdx++);
            row.createCell(0).setCellValue("Final Project Total");
            row.createCell(1).setCellValue(String.valueOf(finalTotal.get("total_hours_after_contingency")));
        }
    }

    /* ===================== WBS ===================== */
    private void createWbsSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("WBS");

        Row header = sheet.createRow(0);

        String[] cols = {"Module","Task","Phase","Owner","Expected Hours"};

        for(int i=0;i<cols.length;i++){
            Cell cell = header.createCell(i);
            cell.setCellValue(cols[i]);
            cell.setCellStyle(headerStyle);
        }

        List<Map<String,Object>> wbs =
                (List<Map<String,Object>>) json.get("wbs");

        int rowIdx = 1;

        if(wbs != null){
            for(Map<String,Object> module : wbs){

                String moduleName = (String) module.get("module");

                List<Map<String,Object>> tasks =
                        (List<Map<String,Object>>) module.get("tasks");

                if(tasks == null) continue;

                for(Map<String,Object> task : tasks){

                    Row row = sheet.createRow(rowIdx++);

                    Map<String,Object> pert =
                            (Map<String,Object>) task.get("pert");

                    row.createCell(0).setCellValue(moduleName);
                    row.createCell(1).setCellValue((String)task.get("task"));
                    row.createCell(2).setCellValue((String)task.get("phase"));
                    row.createCell(3).setCellValue((String)task.get("owner_role"));

                    if(pert!=null){
                        row.createCell(4).setCellValue(
                                ((Number)pert.get("expected_hours")).doubleValue());
                    }
                }
            }
        }
    }
    /* ===================== EFFORT ===================== */
    private void createEffortSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("EFFORT");

        Row header = sheet.createRow(0);

        String[] cols = {"Module","FE","BE","QA","UIUX","DEVOPS"};

        for(int i=0;i<cols.length;i++){
            Cell cell = header.createCell(i);
            cell.setCellValue(cols[i]);
            cell.setCellStyle(headerStyle);
        }

        List<Map<String,Object>> effort =
                (List<Map<String,Object>>) json.get("effort");

        int rowIdx = 1;

        if(effort!=null){
            for(Map<String,Object> e : effort){

                Row row = sheet.createRow(rowIdx++);

                row.createCell(0).setCellValue((String)e.get("module"));
                row.createCell(1).setCellValue(getNum(e.get("fe")));
                row.createCell(2).setCellValue(getNum(e.get("be")));
                row.createCell(3).setCellValue(getNum(e.get("qa")));
                row.createCell(4).setCellValue(getNum(e.get("uiux")));
                row.createCell(5).setCellValue(getNum(e.get("devops")));
            }
        }
    }

    /* ===================== PHASE PLAN ===================== */
    private void createPhasePlanSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("PHASE PLAN");

        Row header = sheet.createRow(0);

        String[] cols = {"Phase","Start Week","End Week"};

        for(int i=0;i<cols.length;i++){
            Cell cell = header.createCell(i);
            cell.setCellValue(cols[i]);
            cell.setCellStyle(headerStyle);
        }

        List<Map<String,Object>> phases =
                (List<Map<String,Object>>) json.get("phase_plan");

        int rowIdx = 1;

        if(phases!=null){
            for(Map<String,Object> p : phases){
                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue((String)p.get("phase_name"));
                row.createCell(1).setCellValue(getNum(p.get("start_week")));
                row.createCell(2).setCellValue(getNum(p.get("end_week")));
            }
        }
    }

    /* ===================== RESOURCES ===================== */

    private void createResourcesSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("RESOURCES");

        Row header = sheet.createRow(0);

        String[] cols = {"Role","Count","Duration Weeks"};

        for(int i=0;i<cols.length;i++){
            Cell cell = header.createCell(i);
            cell.setCellValue(cols[i]);
            cell.setCellStyle(headerStyle);
        }

        List<Map<String,Object>> resources =
                (List<Map<String,Object>>) json.get("resources");

        int rowIdx = 1;

        if(resources!=null){
            for(Map<String,Object> r : resources){

                Row row = sheet.createRow(rowIdx++);

                row.createCell(0).setCellValue((String)r.get("role"));
                row.createCell(1).setCellValue(getNum(r.get("count")));
                row.createCell(2).setCellValue(getNum(r.get("duration_weeks")));
            }
        }
    }


    /* ===================== TECH STACK ===================== */
    private void createTechnologyStackSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("TECHNOLOGY STACK");

        int rowIdx = 0;

        Map<String,Object> arch =
                (Map<String,Object>) json.get("architecture");

        if(arch != null){

            Row title = sheet.createRow(rowIdx++);
            Cell cell = title.createCell(0);
            cell.setCellValue("ARCHITECTURE");
            cell.setCellStyle(headerStyle);

            for(String key : arch.keySet()){
                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue(key);
                row.createCell(1).setCellValue(String.valueOf(arch.get(key)));
            }
        }

        rowIdx++;

        Map<String,Object> tech =
                (Map<String,Object>) json.get("technology_stack");

        if(tech != null){

            Row title = sheet.createRow(rowIdx++);
            Cell cell = title.createCell(0);
            cell.setCellValue("TECHNOLOGY STACK");
            cell.setCellStyle(headerStyle);

            for(String key : tech.keySet()){
                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue(key);
                row.createCell(1).setCellValue(String.valueOf(tech.get(key)));
            }
        }
    }
    /* ===================== ASSUMPTIONS ===================== */
    private void createAssumptionsSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("ASSUMPTIONS");

        Row header = sheet.createRow(0);
        Cell cell = header.createCell(0);
        cell.setCellValue("Assumptions");
        cell.setCellStyle(headerStyle);

        List<String> assumptions =
                (List<String>) json.get("assumptions");

        int rowIdx = 1;

        if(assumptions!=null){
            for(String a : assumptions){

                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue(a);
            }
        }
    }

    /* ===================== RISKS ===================== */
    private void createRisksSheet(Workbook workbook, Map<String,Object> json, CellStyle headerStyle){

        Sheet sheet = workbook.createSheet("RISKS");

        Row header = sheet.createRow(0);

        Cell c1 = header.createCell(0);
        c1.setCellValue("Risk");
        c1.setCellStyle(headerStyle);

        Cell c2 = header.createCell(1);
        c2.setCellValue("Mitigation");
        c2.setCellStyle(headerStyle);

        List<Map<String,Object>> risks =
                (List<Map<String,Object>>) json.get("risks");

        int rowIdx = 1;

        if(risks!=null){
            for(Map<String,Object> r : risks){

                Row row = sheet.createRow(rowIdx++);

                row.createCell(0).setCellValue((String)r.get("risk"));
                row.createCell(1).setCellValue((String)r.get("mitigation"));
            }
        }
    }

    /* ===================== HELPER ===================== */

    private double getNum(Object o){
        if(o instanceof Number){
            return ((Number)o).doubleValue();
        }
        return 0;
    }

    private CellStyle createHeaderStyle(Workbook workbook){

        Font font = workbook.createFont();
        font.setBold(true);

        CellStyle style = workbook.createCellStyle();
        style.setFont(font);

        return style;
    }
}
