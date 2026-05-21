package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class lab1_3 {
    static Scanner input = new Scanner(System.in);

    static String url = "jdbc:postgresql://localhost:5432/dblabs";
    static String login = "postgres";
    static String password = "1234";

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из MySQL/PostgreSQL.");
            System.out.println("2. Создать таблицу в MySQL/PostgreSQL.");
            System.out.println("3. Выполнить проверку чисел.");
            System.out.println("4. Сохранить данные из БД в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = input.nextInt();
            input.nextLine();

            if (punkt == 1) {
                vivodTablic();
            } else if (punkt == 2) {
                sozdatTablicu();
            } else if (punkt == 3) {
                proverkaChisel();
            } else if (punkt == 4) {
                excel();
            } else if (punkt == 0) {
                System.out.println("Выход из программы");
            } else {
                System.out.println("Такого пункта меню нет");
            }
        }
    }

    static Connection podkluchenie() throws SQLException {
        Connection con = DriverManager.getConnection(url, login, password);
        return con;
    }

    static void vivodTablic() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery(
                    "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'"
            );

            System.out.println("Таблицы базы данных:");

            while (rs.next()) {
                System.out.println(rs.getString("table_name"));
            }

            rs.close();
            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void sozdatTablicu() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            String sql = "CREATE TABLE IF NOT EXISTS integer_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "value TEXT, " +
                    "result TEXT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица integer_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void proverkaChisel() {
        System.out.print("Сколько значений хотите ввести: ");
        int count = input.nextInt();
        input.nextLine();

        for (int i = 0; i < count; i++) {
            int chislo;

            while (true) {
                System.out.print("Введите число: ");
                String value = input.nextLine();

                try {
                    chislo = Integer.parseInt(value);
                    break;
                } catch (Exception e) {
                    System.out.println("Ошибка: введите целое число");
                }
            }

            String result;

            if (chislo % 2 == 0) {
                result = "Целое число, четное";
            } else {
                result = "Целое число, нечетное";
            }

            zapis(String.valueOf(chislo), result);

            System.out.println(chislo + " | " + result);
        }
    }

    static void zapis(String value, String result) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO integer_history(value, result) VALUES (?, ?)"
            );

            stmt.setString(1, value);
            stmt.setString(2, result);

            stmt.executeUpdate();

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }

    static void excel() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();
            ResultSet rs = stmt.executeQuery("SELECT * FROM integer_history");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("integer_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("value");
            row.createCell(2).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы integer_history:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String value = rs.getString("value");
                String result = rs.getString("result");

                System.out.println(id + " | " + value + " | " + result);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(value);
                newRow.createCell(2).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("integer_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл integer_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}