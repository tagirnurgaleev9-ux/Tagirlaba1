package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class lab1_2{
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
            System.out.println("3. Ввести две строки.");
            System.out.println("4. Подсчитать размер строк.");
            System.out.println("5. Объединить две строки.");
            System.out.println("6. Сравнить две строки.");
            System.out.println("7. Сохранить данные из БД в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = input.nextInt();
            input.nextLine();

            if (punkt == 1) {
                vivodTablic();
            } else if (punkt == 2) {
                sozdatTablicu();
            } else if (punkt == 3) {
                vvodStrok();
            } else if (punkt == 4) {
                razmerStrok();
            } else if (punkt == 5) {
                obiedinenieStrok();
            } else if (punkt == 6) {
                sravnenieStrok();
            } else if (punkt == 7) {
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

            String sql = "CREATE TABLE IF NOT EXISTS text_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "operation VARCHAR(150), " +
                    "first_string TEXT, " +
                    "second_string TEXT, " +
                    "result TEXT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица text_history создана");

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

        zapis("Ввод двух строк", stroka1, stroka2, "Строки сохранены");

        System.out.println("Первая строка: " + stroka1);
        System.out.println("Вторая строка: " + stroka2);
    }

    static void razmerStrok() {
        if (stroka1.equals("") && stroka2.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            int size1 = stroka1.length();
            int size2 = stroka2.length();

            String result = "Размер первой строки: " + size1 + ", размер второй строки: " + size2;

            zapis("Подсчет размера строк", stroka1, stroka2, result);

            System.out.println(result);
        }
    }

    static void obiedinenieStrok() {
        if (stroka1.equals("") && stroka2.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            String result = stroka1 + stroka2;

            zapis("Объединение строк", stroka1, stroka2, result);

            System.out.println("Результат: " + result);
        }
    }

    static void sravnenieStrok() {
        if (stroka1.equals("") && stroka2.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            String result;

            if (stroka1.equals(stroka2)) {
                result = "Строки равны";
            } else {
                result = "Строки не равны";
            }

            zapis("Сравнение строк", stroka1, stroka2, result);

            System.out.println(result);
        }
    }

    static void zapis(String operation, String firstString, String secondString, String result) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO text_history(operation, first_string, second_string, result) VALUES (?, ?, ?, ?)"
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
            ResultSet rs = stmt.executeQuery("SELECT * FROM text_history");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("text_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("first_string");
            row.createCell(3).setCellValue("second_string");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы text_history:");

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

            FileOutputStream file = new FileOutputStream("text_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл text_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}