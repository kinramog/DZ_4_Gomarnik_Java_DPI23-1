import java.sql.*;
import java.util.Scanner;
import java.util.regex.Pattern;
import java.io.FileOutputStream;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.*;

public class Main {

    private static final String DEFAULT_DB = "dz4_strings";
    private static final String DEFAULT_TABLE = "results_strings";

    private static final Pattern VALID_TABLE_NAME = Pattern.compile("^[A-Za-z][A-Za-z0-9_]*$");

    public static void main(String[] args) {

        Scanner sc = new Scanner(System.in);

        System.out.println("=== Программа: Работа со строками + MySQL/Excel ===");

        System.out.print("JDBC URL (пример jdbc:mysql://localhost:3306): ");
        String jdbcBase = sc.nextLine().trim();
        if (jdbcBase.isEmpty()) jdbcBase = "jdbc:mysql://localhost:3306";

        System.out.print("Пользователь БД (пример root): ");
        String dbUser = sc.nextLine().trim();
        if (dbUser.isEmpty()) dbUser = "root";

        System.out.print("Пароль БД (можно пустой): ");
        String dbPass = sc.nextLine();

        String url = jdbcBase + "/" + DEFAULT_DB + "?serverTimezone=UTC&useSSL=false";

        try (Connection conn = DriverManager.getConnection(url, dbUser, dbPass)) {
            System.out.println("Подключено к базе: " + DEFAULT_DB);

            while (true) {
                System.out.println("\nМеню:");
                System.out.println("1. Вывести все таблицы из MySQL");
                System.out.println("2. Создать таблицу в MySQL");
                System.out.println("3. Возвращение подстроки по индексам");
                System.out.println("4. Перевод строки в верхний и нижний регистр");
                System.out.println("5. Поиск подстроки + проверка окончания строки");
                System.out.println("6. Сохранить все данные из MySQL в Excel");
                System.out.println("0. Выход");
                System.out.print("Выберите пункт: ");

                String choiceLine = sc.nextLine().trim();
                if (choiceLine.isEmpty()) continue;

                int choice;
                try {
                    choice = Integer.parseInt(choiceLine);
                } catch (NumberFormatException e) {
                    System.out.println("Некорректный ввод. Введите число пункта меню.");
                    continue;
                }

                if (choice == 0) break;

                switch (choice) {
                    case 1:
                        showAllTables(conn);
                        break;

                    case 2:
                        System.out.print("Введите имя таблицы (по умолчанию '" + DEFAULT_TABLE + "'): ");
                        String tableName = sc.nextLine().trim();
                        if (tableName.isEmpty()) tableName = DEFAULT_TABLE;

                        if (!isValidTableName(tableName)) {
                            System.out.println("Недопустимое имя таблицы.");
                        } else {
                            createTableIfNotExists(conn, tableName);
                        }
                        break;

                    case 3:
                        createTableIfNotExists(conn, DEFAULT_TABLE);
                        processSubstring(sc, conn, DEFAULT_TABLE);
                        break;

                    case 4:
                        createTableIfNotExists(conn, DEFAULT_TABLE);
                        processCaseConvert(sc, conn, DEFAULT_TABLE);
                        break;

                    case 5:
                        createTableIfNotExists(conn, DEFAULT_TABLE);
                        processSearchEnds(sc, conn, DEFAULT_TABLE);
                        break;

                    case 6:
                        System.out.print("Введите имя таблицы для экспорта (по умолчанию '" + DEFAULT_TABLE + "'): ");
                        String exportTable = sc.nextLine().trim();
                        if (exportTable.isEmpty()) exportTable = DEFAULT_TABLE;

                        if (!isValidTableName(exportTable)) {
                            System.out.println("Недопустимое имя таблицы.");
                        } else {
                            exportToExcel(conn, exportTable, "results_strings.xlsx");
                        }
                        break;

                    default:
                        System.out.println("Пункт не распознан.");
                }
            }

            System.out.println("Работа завершена.");

        } catch (SQLException e) {
            System.out.println("Ошибка при работе с БД: " + e.getMessage());
            e.printStackTrace();
        }
    }

    //   Показ таблиц
    private static void showAllTables(Connection conn) {
        System.out.println("Список таблиц:");
        try (Statement st = conn.createStatement();
             ResultSet rs = st.executeQuery("SHOW TABLES")) {

            boolean any = false;
            while (rs.next()) {
                System.out.println(rs.getString(1));
                any = true;
            }
            if (!any) System.out.println("(таблиц нет)");

        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    //   Валидация имени таблицы
    private static boolean isValidTableName(String name) {
        return VALID_TABLE_NAME.matcher(name).matches();
    }

    //   Создание таблицы
    private static void createTableIfNotExists(Connection conn, String tableName) {
        if (!isValidTableName(tableName)) {
            System.out.println("Недопустимое имя таблицы.");
            return;
        }

        String sql = "CREATE TABLE IF NOT EXISTS `" + tableName + "` (" +
                "id INT AUTO_INCREMENT PRIMARY KEY, " +
                "operation VARCHAR(100), " +
                "input_text TEXT, " +
                "result_text TEXT, " +
                "created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP" +
                ")";

        try (Statement st = conn.createStatement()) {
            st.execute(sql);
            System.out.println("Таблица '" + tableName + "' создана или уже существует.");
        } catch (SQLException e) {
            System.out.println("Ошибка создания таблицы: " + e.getMessage());
        }
    }

    //   Операция: substring
    private static void processSubstring(Scanner sc, Connection conn, String tableName) {
        System.out.print("Введите строку (>=50 символов): ");
        String text = sc.nextLine();

        if (text.length() < 50) {
            System.out.println("Строка слишком короткая.");
            return;
        }

        System.out.print("Введите startIndex: ");
        int start;
        try {
            start = Integer.parseInt(sc.nextLine());
        } catch (Exception e) {
            System.out.println("Ошибка: нужен integer.");
            return;
        }

        System.out.print("Введите endIndex: ");
        int end;
        try {
            end = Integer.parseInt(sc.nextLine());
        } catch (Exception e) {
            System.out.println("Ошибка: нужен integer.");
            return;
        }

        try {
            String sub = text.substring(start, end);
            System.out.println("Результат: " + sub);
            saveToDB(conn, tableName, "substring", text, sub);
        } catch (Exception e) {
            System.out.println("Ошибка индексов: " + e.getMessage());
        }
    }

    //   Операция: верхний/нижний регистр
    private static void processCaseConvert(Scanner sc, Connection conn, String tableName) {
        System.out.print("Введите строку (>=50 символов): ");
        String text = sc.nextLine();

        if (text.length() < 50) {
            System.out.println("Строка слишком короткая.");
            return;
        }

        String upper = text.toUpperCase();
        String lower = text.toLowerCase();

        System.out.println("UPPER: " + upper);
        System.out.println("LOWER: " + lower);

        saveToDB(conn, tableName, "uppercase", text, upper);
        saveToDB(conn, tableName, "lowercase", text, lower);
    }

    //   Операция: поиск подстроки + endsWith
    private static void processSearchEnds(Scanner sc, Connection conn, String tableName) {
        System.out.print("Введите строку (>=50 символов): ");
        String text = sc.nextLine();

        if (text.length() < 50) {
            System.out.println("Строка слишком короткая.");
            return;
        }

        System.out.print("Введите подстроку для поиска: ");
        String find = sc.nextLine();

        boolean contains = text.contains(find);
        boolean ends = text.endsWith(find);

        String res = "contains=" + contains + ", endsWith=" + ends;
        System.out.println("Результат: " + res);

        saveToDB(conn, tableName, "search", text, res);
    }

    //   Сохранение в MySQL
    private static void saveToDB(Connection conn, String tableName, String op, String input, String result) {
        String sql = "INSERT INTO `" + tableName + "` (operation, input_text, result_text) VALUES (?, ?, ?)";

        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setString(1, op);
            ps.setString(2, input);
            ps.setString(3, result);
            ps.executeUpdate();
        } catch (SQLException e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }

    //   Экспорт в Excel
    private static void exportToExcel(Connection conn, String tableName, String fileName) {
        if (!isValidTableName(tableName)) {
            System.out.println("Недопустимое имя таблицы.");
            return;
        }

        String sql = "SELECT id, operation, input_text, result_text, created_at FROM `" + tableName + "`";

        try (Statement st = conn.createStatement();
             ResultSet rs = st.executeQuery(sql)) {

            XSSFWorkbook wb = new XSSFWorkbook();
            Sheet sheet = wb.createSheet("results");

            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("Operation");
            header.createCell(2).setCellValue("Input");
            header.createCell(3).setCellValue("Result");
            header.createCell(4).setCellValue("CreatedAt");

            int rowNum = 1;
            boolean any = false;

            System.out.println("\nСодержимое таблицы '" + tableName + "':");

            while (rs.next()) {
                any = true;
                int id = rs.getInt("id");
                String op = rs.getString("operation");
                String input = rs.getString("input_text");
                String result = rs.getString("result_text");
                Timestamp created = rs.getTimestamp("created_at");

                System.out.printf("ID=%d | op=%s | created=%s\n", id, op, created);

                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(id);
                row.createCell(1).setCellValue(op == null ? "" : op);
                row.createCell(2).setCellValue(input == null ? "" : input);
                row.createCell(3).setCellValue(result == null ? "" : result);
                row.createCell(4).setCellValue(created == null ? "" : created.toString());
            }

            if (!any) {
                System.out.println("(таблица пуста)");
            }

            try (FileOutputStream out = new FileOutputStream(fileName)) {
                wb.write(out);
                System.out.println("Excel сохранён в файл: " + fileName);
            }

            wb.close();

        } catch (Exception e) {
            System.out.println("Ошибка экспорта: " + e.getMessage());
        }
    }
}
