想网页的输出类型为xlxs，则需到tomcat->conf->web.xml中寻找<mime-type></mime-type>标签包含的东西
```xml
<mime-mapping>
        <extension>xlsx</extension>
        <mime-type>application/vnd.openxmlformats-officedocument.spreadsheetml.sheet</mime-type>
</mime-mapping>
```

```java
package com.itheima.service.store;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;


/**
 * 运行时记得关闭Excel
 */
public class PoiTest {

    @Test
    public void testWriteByPoi() throws IOException {

        //1.获取到对应的Excel文件，工作簿文件
        Workbook wb = new XSSFWorkbook();
        //2.创建工作表
        Sheet sheet = wb.createSheet();
        wb.createSheet("这是啥呀");

        //3.创建工作表中的行对象
        Row row = sheet.createRow(1);
        //4.创建工作表中行中的列对象
        Cell cell = row.createCell(1);
        //5.在列中写数据
        cell.setCellValue("测试一下单元格");

        //创建一个文件对象，作为excel文件内容的输出文件
        File f = new File("test.xlsx");
        //输出时通过流的形式对外输出，包装对应的目标文件
        OutputStream os = new FileOutputStream(f);
        //将内存中的workbook数据写入到流中
        wb.write(os);
        wb.close();
        os.close();
    }

    @Test
    public void testReadByPoi() throws IOException {
        //1.获取要读取的文件工作簿对象
        Workbook wb = new XSSFWorkbook("test.xlsx");
        //2.获取工作表
        Sheet s = wb.getSheetAt(0);
        //3.获取行
        Row row = s.getRow(3);
        //4.获取列
        Cell cell = row.getCell(1);
        //5.根据数据的类型获取数据
        //        String data = cell.getStringCellValue();
        //        double data = cell.getNumericCellValue();
        boolean data = cell.getBooleanCellValue();

        System.out.println(data);

        wb.close();
    }


}

```