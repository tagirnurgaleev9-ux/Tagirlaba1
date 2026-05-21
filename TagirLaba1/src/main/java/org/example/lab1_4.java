package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class lab1_4 {
    static Scanner input = new Scanner(System.in);

    static String url = "jdbc:postgresql://localhost:5432/dblabs";
    static String login = "postgres";
    static String password = "1234";

    static String stroka1 = "";
    static String stroka2 = "";

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из MySQL/PostgreSQL.");
            System.out.println("2. Создать таблицу в MySQL/PostgreSQL.");
            System.out.println("3. Возвращение подстроки по индексам.");
            System.out.println("4. Перевод строк в верхний и нижний регистры.");
            System.out.println("5. Поиск подстроки и определение окончания подстроки.");
            System.out.println("6. Сохранить данные из БД в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = input.nextInt();
            input.nextLine();

            if (punkt == 1) {
                vivodTablic();
            } else if (punkt == 2) {
                sozdatTablicu();
            } else if (punkt == 3) {
                podstroka();
            } else if (punkt == 4) {
                registr();
            } else if (punkt == 5) {
                poisk();
            } else if (punkt == 6) {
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

            String sql = "CREATE TABLE IF NOT EXISTS string_method_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "operation VARCHAR(200), " +
                    "first_string TEXT, " +
                    "second_string TEXT, " +
                    "result TEXT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица string_method_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void vvodStrok() {
        System.out.print("Введите первую строку: ");
        stroka1 = input.nextLine();

        System.out.print("Введите вторую строку: ");
        stroka2 = input.nextLine();
    }

    static void podstroka() {
        vvodStrok();

        System.out.print("Введите начальный индекс: ");
        int start = input.nextInt();

        System.out.print("Введите конечный индекс: ");
        int end = input.nextInt();
        input.nextLine();

        try {
            String result1 = stroka1.substring(start, end);
            String result2 = stroka2.substring(start, end);

            String result = "Первая подстрока: " + result1 + "; Вторая подстрока: " + result2;

            zapis("Возвращение подстроки по индексам", stroka1, stroka2, result);

            System.out.println(result);
        } catch (Exception e) {
            System.out.println("Ошибка: неверные индексы");
        }
    }

    static void registr() {
        vvodStrok();

        String result = "Первая строка верхний регистр: " + stroka1.toUpperCase() +
                "; Первая строка нижний регистр: " + stroka1.toLowerCase() +
                "; Вторая строка верхний регистр: " + stroka2.toUpperCase() +
                "; Вторая строка нижний регистр: " + stroka2.toLowerCase();

        zapis("Перевод строк в верхний и нижний регистры", stroka1, stroka2, result);

        System.out.println(result);
    }

    static void poisk() {
        vvodStrok();

        System.out.print("Введите подстроку для поиска: ");
        String fragment = input.nextLine();

        boolean contains1 = stroka1.contains(fragment);
        boolean contains2 = stroka2.contains(fragment);

        boolean end1 = stroka1.endsWith(fragment);
        boolean end2 = stroka2.endsWith(fragment);

        String result = "Первая строка содержит подстроку: " + contains1 +
                "; Вторая строка содержит подстроку: " + contains2 +
                "; Первая строка заканчивается подстрокой: " + end1 +
                "; Вторая строка заканчивается подстрокой: " + end2;

        zapis("Поиск подстроки и определение окончания подстроки", stroka1, stroka2, result);

        System.out.println(result);
    }

    static void zapis(String operation, String firstString, String secondString, String result) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO string_method_history(operation, first_string, second_string, result) VALUES (?, ?, ?, ?)"
            );

            stmt.setString(1, operation);
            stmt.setString(2, firstString);
            stmt.setString(3, secondString);
            stmt.setString(4, result);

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
            ResultSet rs = stmt.executeQuery("SELECT * FROM string_method_history");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("string_method_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("first_string");
            row.createCell(3).setCellValue("second_string");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы string_method_history:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                String first = rs.getString("first_string");
                String second = rs.getString("second_string");
                String result = rs.getString("result");

                System.out.println(id + " | " + operation + " | " + first + " | " + second + " | " + result);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(first);
                newRow.createCell(3).setCellValue(second);
                newRow.createCell(4).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("string_method_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл string_method_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}