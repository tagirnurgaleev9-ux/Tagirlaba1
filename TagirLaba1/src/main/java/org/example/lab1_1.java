package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class lab1_1 {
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
            System.out.println("3. Сложение чисел.");
            System.out.println("4. Вычитание чисел.");
            System.out.println("5. Умножение чисел.");
            System.out.println("6. Деление чисел.");
            System.out.println("7. Остаток от деления.");
            System.out.println("8. Модуль числа.");
            System.out.println("9. Возведение числа в степень.");
            System.out.println("10. Сохранить данные из БД в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = input.nextInt();

            if (punkt == 1) {
                vivodTablic();
            } else if (punkt == 2) {
                sozdatTablicu();
            } else if (punkt == 3) {
                summa();
            } else if (punkt == 4) {
                raznost();
            } else if (punkt == 5) {
                umnozhenie();
            } else if (punkt == 6) {
                delenie();
            } else if (punkt == 7) {
                ostatok();
            } else if (punkt == 8) {
                modul();
            } else if (punkt == 9) {
                stepen();
            } else if (punkt == 10) {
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

            String sql = "CREATE TABLE IF NOT EXISTS calc_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "operation VARCHAR(100), " +
                    "number1 DOUBLE PRECISION, " +
                    "number2 DOUBLE PRECISION, " +
                    "result DOUBLE PRECISION" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица calc_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static double vvodChisla(String text) {
        System.out.print(text);
        double chislo = input.nextDouble();
        return chislo;
    }

    static void summa() {
        double a = vvodChisla("Введите первое число: ");
        double b = vvodChisla("Введите второе число: ");

        double result = a + b;

        zapis("Сложение", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void raznost() {
        double a = vvodChisla("Введите первое число: ");
        double b = vvodChisla("Введите второе число: ");

        double result = a - b;

        zapis("Вычитание", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void umnozhenie() {
        double a = vvodChisla("Введите первое число: ");
        double b = vvodChisla("Введите второе число: ");

        double result = a * b;

        zapis("Умножение", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void delenie() {
        double a = vvodChisla("Введите первое число: ");
        double b = vvodChisla("Введите второе число: ");

        if (b == 0) {
            System.out.println("На ноль делить нельзя");
        } else {
            double result = a / b;
            zapis("Деление", a, b, result);
            System.out.println("Результат: " + result);
        }
    }

    static void ostatok() {
        double a = vvodChisla("Введите первое число: ");
        double b = vvodChisla("Введите второе число: ");

        if (b == 0) {
            System.out.println("На ноль делить нельзя");
        } else {
            double result = a % b;
            zapis("Остаток от деления", a, b, result);
            System.out.println("Результат: " + result);
        }
    }

    static void modul() {
        double a = vvodChisla("Введите число: ");

        double result = Math.abs(a);

        zapis("Модуль числа", a, 0, result);
        System.out.println("Результат: " + result);
    }

    static void stepen() {
        double a = vvodChisla("Введите число: ");
        double b = vvodChisla("Введите степень: ");

        double result = Math.pow(a, b);

        zapis("Возведение в степень", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void zapis(String operation, double number1, double number2, double result) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO calc_history(operation, number1, number2, result) VALUES (?, ?, ?, ?)"
            );

            stmt.setString(1, operation);
            stmt.setDouble(2, number1);
            stmt.setDouble(3, number2);
            stmt.setDouble(4, result);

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
            ResultSet rs = stmt.executeQuery("SELECT * FROM calc_history");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("calc_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("number1");
            row.createCell(3).setCellValue("number2");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы calc_history:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                double number1 = rs.getDouble("number1");
                double number2 = rs.getDouble("number2");
                double result = rs.getDouble("result");

                System.out.println(id + " | " + operation + " | " + number1 + " | " + number2 + " | " + result);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(number1);
                newRow.createCell(3).setCellValue(number2);
                newRow.createCell(4).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("calc_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл calc_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}