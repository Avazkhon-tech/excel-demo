package uz.avazxon;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import uz.avazxon.User.User;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.List;

public class Main {
    public static void main(String[] args) throws IOException {
        List<User> users = List.of(new User(1, "avazxon"), new User(2, "avazxon2"), new User(3, "avazxon3"));

        try (SXSSFWorkbook workbook = new XSSFWorkbook(1000)) {
            Sheet usersSheet = workbook.createSheet("users");
            Row header = usersSheet.createRow(0);

            header.createCell(0).setCellValue("id");
            header.createCell(1).setCellValue("name");

            for(int i = 0; i < users.size(); i++) {
                Row row = usersSheet.createRow(i + 1);
                User user = users.get(i);
                row.createCell(0).setCellValue(user.id);
                row.createCell(1).setCellValue(user.name);
            }

            FileOutputStream file = new FileOutputStream("users.xlsx");
            workbook.write(file);
            file.close();
        }
    }
}