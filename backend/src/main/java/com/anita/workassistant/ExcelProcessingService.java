package com.anita.workassistant;

import java.io.*;
import java.nio.file.*;
import java.util.*;
import java.util.regex.*;
import java.util.zip.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.core.io.ClassPathResource;
import org.springframework.stereotype.Service;

@Service
public class ExcelProcessingService {
    private static final String[] PDUS = {"ADU3-Jyotir", "DDU-Integration", "DDU-CloudOps"};
    private static final String[] REQUIRED = {"Dec'26 Utilization Summary", "Dec'26 Mail Summary"};
    private static final String[] GENERATED = {"Data(Dec'26)", "Dec'26 Utilization Summary", "Dec'26 Mail Summary"};
    private static final List<String> CALCULATED = List.of("cal days (dec)", "cal days (nov)", "total%", "internal project first flag", "constant days");
    private static final String[] FORMULA_HEADERS = {"cal days (dec)", "total%", "internal project first flag"};

    public Map<String,Object> preview(byte[] drm) throws IOException {
        byte[] integrationTemplate=templateBytes("templates/integration-template.xlsx");
        byte[] cloudTemplate=templateBytes("templates/cloudops-template.xlsx");
        try (Workbook source=WorkbookFactory.create(new ByteArrayInputStream(drm));
             Workbook integration=WorkbookFactory.create(new ByteArrayInputStream(integrationTemplate));
             Workbook cloud=WorkbookFactory.create(new ByteArrayInputStream(cloudTemplate))) {
            Sheet src=findPduSheet(source); int header=findHeaderRow(src,"Pdu Name");
            Map<String,Integer> sourceHeaders=headers(src.getRow(header)); int pduCol=sourceHeaders.get("pdu name");
            Map<String,Integer> counts=new LinkedHashMap<>(); for(String pdu:PDUS)counts.put(pdu,countPdu(src,header+1,pduCol,pdu));
            List<String> issues=new ArrayList<>();
            inspectTemplate("ADU3-Jyotir + Integration",integration,sourceHeaders,issues);
            inspectTemplate("CloudOps",cloud,sourceHeaders,issues);
            Map<String,Object> result=new LinkedHashMap<>(); result.put("sourceSheet",src.getSheetName()); result.put("sourceRows",src.getLastRowNum()-header);
            result.put("rowCounts",counts); result.put("reports",List.of(
                Map.of("name","ADU3-Jyotir + Integration","rows",counts.get(PDUS[0])+counts.get(PDUS[1])),
                Map.of("name","CloudOps","rows",counts.get(PDUS[2]))));
            result.put("formulaChecks",List.of(
                formulaCheck("ADU3-Jyotir + Integration",integration,counts.get(PDUS[0])+counts.get(PDUS[1])),
                formulaCheck("CloudOps",cloud,counts.get(PDUS[2]))));
            result.put("mappingIssues",issues); result.put("ready",issues.isEmpty());
            result.put("calculationEngine",findLibreOffice()==null?"unavailable":"LibreOffice"); return result;
        }
    }

    private void inspectTemplate(String label,Workbook w,Map<String,Integer> sourceHeaders,List<String> issues) {
        try {
            Sheet data=findDataSheet(w); for(String tab:REQUIRED)findNamedSheet(w,tab);
            int row=findHeaderRow(data,"Pdu Name"); Map<String,Integer> target=headers(data.getRow(row));
            for(String h:target.keySet())if(!sourceHeaders.containsKey(h)&&!CALCULATED.contains(h))issues.add(label+": destination heading has no source mapping: "+h);
            for(String h:sourceHeaders.keySet())if(!target.containsKey(h))issues.add(label+": source heading is not present in the data sheet: "+h);
            // Templates include an auxiliary raw-data tab; the generated reports retain only the three report tabs.
        } catch(IllegalArgumentException e){issues.add(label+": "+e.getMessage());}
    }

    private Map<String,Object> formulaCheck(String label,Workbook w,int dataRows){
        int summary=countFormulas(findNamedSheet(w,REQUIRED[0])),mail=countFormulas(findNamedSheet(w,REQUIRED[1]));
        return Map.of("report",label,"dataFormulasExpected",dataRows*3,"utilizationSummaryFormulas",summary,"mailSummaryFormulas",mail);
    }
    private int countFormulas(Sheet s){int n=0;for(Row r:s)for(Cell c:r)if(c.getCellType()==CellType.FORMULA)n++;return n;}

    public byte[] generate(byte[] drm) throws IOException {
        byte[] integrationTemplate=templateBytes("templates/integration-template.xlsx");
        byte[] cloudTemplate=templateBytes("templates/cloudops-template.xlsx");
        Map<String,Object> p=preview(drm);
        if(!Boolean.TRUE.equals(p.get("ready")))throw new IllegalArgumentException("Resolve the column or worksheet mapping issues shown in the preview.");
        if("unavailable".equals(p.get("calculationEngine")))throw new IllegalStateException("LibreOffice was not found. Install LibreOffice to calculate the summaries before download.");
        byte[] first=makeReport(drm,integrationTemplate,integrationTemplate,Set.of(PDUS[0],PDUS[1]));
        byte[] second=makeReport(drm,cloudTemplate,cloudTemplate,Set.of(PDUS[2]));
        Path dir=Files.createTempDirectory("anita-reports-");
        try {
            Path a=dir.resolve("December_2026_ADU3_Jyotir_Integration.xlsx"),b=dir.resolve("December_2026_CloudOps.xlsx");
            Files.write(a,first);Files.write(b,second);recalculate(dir);
            ByteArrayOutputStream bytes=new ByteArrayOutputStream();
            try(ZipOutputStream zip=new ZipOutputStream(bytes)){for(Path f:List.of(a,b)){zip.putNextEntry(new ZipEntry(f.getFileName().toString()));Files.copy(f,zip);zip.closeEntry();}}
            return bytes.toByteArray();
        } finally {deleteTree(dir);}
    }

    private byte[] templateBytes(String path)throws IOException{try(InputStream in=new ClassPathResource(path).getInputStream()){return in.readAllBytes();}}

    private byte[] makeReport(byte[] drm,byte[] template,byte[] formulaTemplate,Set<String> pdus)throws IOException {
        try(Workbook source=WorkbookFactory.create(new ByteArrayInputStream(drm));
            XSSFWorkbook out=(XSSFWorkbook)WorkbookFactory.create(new ByteArrayInputStream(template));
            Workbook formulaBook=WorkbookFactory.create(new ByteArrayInputStream(formulaTemplate));
            ByteArrayOutputStream bytes=new ByteArrayOutputStream()) {
            Sheet src=findPduSheet(source),data=findDataSheet(out),formulaData=findDataSheet(formulaBook);
            int sh=findHeaderRow(src,"Pdu Name"),dh=findHeaderRow(data,"Pdu Name"),fh=findHeaderRow(formulaData,"Pdu Name");
            Map<String,Integer> srcHeaders=headers(src.getRow(sh)),dstHeaders=headers(data.getRow(dh)),formulaHeaders=headers(formulaData.getRow(fh));
            List<Map<String,String>> formulaRows=new ArrayList<>();List<Integer> formulaOrigins=new ArrayList<>();
            for(int r=fh+1;r<=formulaData.getLastRowNum();r++){Row fr=formulaData.getRow(r);if(fr==null)continue;Map<String,String> rowFormulas=new HashMap<>();boolean complete=true;for(String name:FORMULA_HEADERS){Integer col=formulaHeaders.get(name);if(col==null&&name.equals("cal days (dec)"))col=formulaHeaders.get("cal days (nov)");Cell c=col==null?null:fr.getCell(col);if(c==null||c.getCellType()!=CellType.FORMULA){complete=false;break;}rowFormulas.put(name,c.getCellFormula());}if(complete){formulaRows.add(rowFormulas);formulaOrigins.add(formulaOrigin(rowFormulas.get("cal days (dec)"),r+1));}}
            if(formulaRows.isEmpty())throw new IllegalArgumentException("Formula template is missing original formulas for the three calculated data columns.");
            int pduCol=srcHeaders.get("pdu name"),writeRow=dh+1;
            for(int r=writeRow;r<=data.getLastRowNum();r++){Row row=data.getRow(r);if(row!=null)for(Cell c:row)c.setBlank();}
            int formulaOrdinal=0;
            for(int r=sh+1;r<=src.getLastRowNum();r++){
                Row sr=src.getRow(r);if(sr==null||!pdus.contains(value(sr.getCell(pduCol))))continue;
                Row dr=data.getRow(writeRow);if(dr==null)dr=data.createRow(writeRow);copyRowStyle(data,dr,writeRow,dh+1);
                for(Map.Entry<String,Integer> e:dstHeaders.entrySet()){
                    String h=e.getKey();if(CALCULATED.contains(h))continue;Integer sourceCol=srcHeaders.get(h);if(sourceCol==null)continue;
                    Cell sc=sr.getCell(sourceCol);if(sc!=null){Cell dc=dr.getCell(e.getValue());if(dc==null)dc=dr.createCell(e.getValue());copyValue(sc,dc);}
                }
                Integer constant=dstHeaders.get("constant days");if(constant!=null){Cell c=dr.getCell(constant);if(c==null)c=dr.createCell(constant);c.setCellValue(22);}
                int formulaIndex=Math.min(formulaOrdinal,formulaRows.size()-1),origin=formulaOrigins.get(formulaIndex);
                for(String name:FORMULA_HEADERS){Integer col=dstHeaders.get(name);if(col==null&&name.equals("cal days (dec)"))col=dstHeaders.get("cal days (nov)");if(col==null)throw new IllegalArgumentException("Template is missing calculated column "+name);Cell c=dr.getCell(col);if(c==null)c=dr.createCell(col);c.setCellFormula(shiftFormula(formulaRows.get(formulaIndex).get(name),origin,writeRow+1));}
                formulaOrdinal++;
                writeRow++;
            }
            // This reference workbook labels the December formula column as November; correct the month label.
            Integer calCol=dstHeaders.get("cal days (nov)");if(calCol!=null){Cell h=data.getRow(dh).getCell(calCol);if(h!=null)h.setCellValue("Cal Days (Dec)");}
            updateMailScope(out,pdus,writeRow-dh-1);
            for(int i=out.getNumberOfSheets()-1;i>=0;i--){String n=out.getSheetName(i);if(!Arrays.asList(GENERATED).contains(n)&&!(n.equals("Data"))){out.removeSheetAt(i);}}
            adjustSummaryRanges(out,writeRow);
            if(out.getSheetIndex("Data")>=0)out.setSheetName(out.getSheetIndex("Data"),GENERATED[0]);
            out.setForceFormulaRecalculation(true);out.getCreationHelper().createFormulaEvaluator().clearAllCachedResultValues();out.write(bytes);return bytes.toByteArray();
        }
    }

    private String shiftFormula(String formula,int fromRow,int toRow){Pattern p=Pattern.compile("(?<![A-Z0-9_])(\\$?[A-Z]{1,3})([1-9][0-9]*)(?![A-Z0-9_(])");Matcher m=p.matcher(formula);StringBuffer b=new StringBuffer();while(m.find()){int row=Integer.parseInt(m.group(2));int shifted=row==fromRow?toRow:row;m.appendReplacement(b,Matcher.quoteReplacement(m.group(1)+shifted));}m.appendTail(b);return b.toString();}
    private int formulaOrigin(String formula,int fallback){Matcher m=Pattern.compile("\\$?AM([1-9][0-9]*)").matcher(formula);return m.find()?Integer.parseInt(m.group(1)):fallback;}
    private void adjustSummaryRanges(Workbook w,int exclusiveLastRow){int last=Math.max(1,exclusiveLastRow);Pattern p=Pattern.compile("((?:'Data'|Data)!\\$?[A-Z]{1,3}\\$?2:\\$?[A-Z]{1,3}\\$?)\\d+");for(Sheet s:w)for(Row r:s)for(Cell c:r)if(c.getCellType()==CellType.FORMULA)c.setCellFormula(p.matcher(c.getCellFormula()).replaceAll("$1"+last));}
    private void updateMailScope(Workbook w,Set<String> pdus,int count){try{Sheet mail=findNamedSheet(w,"Dec'26 Mail Summary");String scope=pdus.contains(PDUS[2])?"DDU-CloudOps":"ADU3-Jyotir, DDU-Integration";for(Row r:mail)for(Cell c:r)if(c.getCellType()==CellType.STRING&&c.getStringCellValue().startsWith("PDU scope:"))c.setCellValue("PDU scope: "+scope+" | "+count+" DRM records");}catch(IllegalArgumentException ignored){}}
    private void copyRowStyle(Sheet s,Row d,int row,int templateRow){Row t=s.getRow(templateRow);if(t==null)return;d.setHeight(t.getHeight());for(int i=0;i<t.getLastCellNum();i++){Cell tc=t.getCell(i);if(tc!=null){Cell dc=d.getCell(i);if(dc==null)dc=d.createCell(i);dc.setCellStyle(tc.getCellStyle());}}}
    private void copyValue(Cell s,Cell d){switch(s.getCellType()){case STRING->d.setCellValue(s.getStringCellValue());case NUMERIC->d.setCellValue(s.getNumericCellValue());case BOOLEAN->d.setCellValue(s.getBooleanCellValue());case FORMULA->d.setCellFormula(s.getCellFormula());case ERROR->d.setCellErrorValue(s.getErrorCellValue());default->d.setBlank();}}
    private Sheet findDataSheet(Workbook w){for(Sheet s:w)if(s.getSheetName().equals("Data(Dec'26)")||s.getSheetName().equals("Data"))return s;throw new IllegalArgumentException("Template needs a Data or Data(Dec'26) worksheet.");}
    private Sheet findNamedSheet(Workbook w,String wanted){for(Sheet s:w)if(s.getSheetName().equals(wanted))return s;throw new IllegalArgumentException("Template is missing worksheet "+wanted);}
    private Sheet findPduSheet(Workbook w){for(Sheet s:w)for(Row r:s)if(headers(r).containsKey("pdu name"))return s;throw new IllegalArgumentException("Could not find a source worksheet with a Pdu Name heading.");}
    private int findHeaderRow(Sheet s,String name){String key=normalize(name);for(Row r:s)if(headers(r).containsKey(key))return r.getRowNum();throw new IllegalArgumentException("Could not find heading '"+name+"' on worksheet "+s.getSheetName());}
    private Map<String,Integer> headers(Row r){Map<String,Integer> m=new LinkedHashMap<>();if(r!=null)for(Cell c:r){String v=canonicalHeader(value(c));if(!v.isBlank())m.put(v,c.getColumnIndex());}return m;}
    private String canonicalHeader(String header){String normalized=normalize(header);String compact=normalized.replaceAll("[^a-z0-9]","");return editDistance(compact,"pduname")<=2?"pdu name":normalized;}
    private int editDistance(String a,String b){int[][] d=new int[a.length()+1][b.length()+1];for(int i=0;i<=a.length();i++)d[i][0]=i;for(int j=0;j<=b.length();j++)d[0][j]=j;for(int i=1;i<=a.length();i++)for(int j=1;j<=b.length();j++){int cost=a.charAt(i-1)==b.charAt(j-1)?0:1;d[i][j]=Math.min(Math.min(d[i-1][j]+1,d[i][j-1]+1),d[i-1][j-1]+cost);if(i>1&&j>1&&a.charAt(i-1)==b.charAt(j-2)&&a.charAt(i-2)==b.charAt(j-1))d[i][j]=Math.min(d[i][j],d[i-2][j-2]+1);}return d[a.length()][b.length()];}
    private int countPdu(Sheet s,int start,int col,String pdu){int n=0;for(int r=start;r<=s.getLastRowNum();r++){Row row=s.getRow(r);if(row!=null&&pdu.equalsIgnoreCase(value(row.getCell(col))))n++;}return n;}
    private String value(Cell c){if(c==null)return "";try{return switch(c.getCellType()){case STRING->c.getStringCellValue().trim();case NUMERIC->DateUtil.isCellDateFormatted(c)?c.getLocalDateTimeCellValue().toString():String.valueOf(c.getNumericCellValue()).replaceAll("\\.0$","");case BOOLEAN->String.valueOf(c.getBooleanCellValue());case FORMULA->c.getStringCellValue().trim();default->"";};}catch(Exception e){return "";}}
    private String normalize(String s){return s==null?"":s.trim().toLowerCase(Locale.ROOT).replaceAll("\\s+"," ");}
    private String findLibreOffice(){List<String> candidates=new ArrayList<>(List.of("soffice","libreoffice"));String programFiles=System.getenv("ProgramFiles"),programFilesX86=System.getenv("ProgramFiles(x86)");if(programFiles!=null)candidates.add(programFiles+"\\LibreOffice\\program\\soffice.exe");if(programFilesX86!=null)candidates.add(programFilesX86+"\\LibreOffice\\program\\soffice.exe");for(String cmd:candidates)try{Process p=new ProcessBuilder(cmd,"--version").redirectErrorStream(true).start();if(p.waitFor()==0)return cmd;}catch(Exception ignored){}return null;}
    private void recalculate(Path dir)throws IOException{String exe=findLibreOffice();if(exe==null)throw new IllegalStateException("LibreOffice is required to recalculate the generated reports.");Path recalculated=Files.createDirectory(dir.resolve("recalculated"));try{Process p=new ProcessBuilder(exe,"--headless","--convert-to","xlsx","--outdir",recalculated.toString(),dir.resolve("December_2026_ADU3_Jyotir_Integration.xlsx").toString(),dir.resolve("December_2026_CloudOps.xlsx").toString()).redirectErrorStream(true).start();if(!p.waitFor(90,java.util.concurrent.TimeUnit.SECONDS)||p.exitValue()!=0)throw new IOException("LibreOffice could not recalculate both reports.");for(String name:List.of("December_2026_ADU3_Jyotir_Integration.xlsx","December_2026_CloudOps.xlsx")){Path calc=recalculated.resolve(name);if(!Files.exists(calc))throw new IOException("LibreOffice did not return "+name);validateCalculated(calc);Files.move(calc,dir.resolve(name),StandardCopyOption.REPLACE_EXISTING);}}catch(InterruptedException e){Thread.currentThread().interrupt();throw new IOException(e);}}
    private void validateCalculated(Path file)throws IOException{try(Workbook w=WorkbookFactory.create(file.toFile())){int formulas=0;for(Sheet s:w)for(Row r:s)for(Cell c:r)if(c.getCellType()==CellType.FORMULA){formulas++;CellValue v;try{v=w.getCreationHelper().createFormulaEvaluator().evaluate(c);}catch(Exception e){throw new IOException("Could not calculate formula at "+s.getSheetName()+"!"+c.getAddress(),e);}if(v!=null&&v.getCellType()==CellType.ERROR)throw new IOException("Formula error "+FormulaError.forInt(v.getErrorValue()).getString()+" at "+s.getSheetName()+"!"+c.getAddress());}if(formulas==0)throw new IOException("No formulas remain in "+file.getFileName());}}
    private void deleteTree(Path p){try(var paths=Files.walk(p)){paths.sorted(Comparator.reverseOrder()).forEach(x->{try{Files.deleteIfExists(x);}catch(IOException ignored){}});}catch(IOException ignored){}}
}
