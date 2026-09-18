/*
Example usage from the project root:

  cd ~/buyer-reports

  javac -cp tools/vendor/oracle/ojdbc6-11.2.0.4.jar tools/ErpJdbcProbe.java

  java -cp tools/vendor/oracle/ojdbc6-11.2.0.4.jar:tools ErpJdbcProbe \
    --view both \
    --fg CXXUSLO2----.SANAKL4 \
    --limit 200 \
    --host 10.11.5.24 \
    --port 1523 \
    --service TEST2

  java -cp tools/vendor/oracle/ojdbc6-11.2.0.4.jar:tools ErpJdbcProbe \
    --view raken \
    --fg CXXUSLO2----.SANAKL4 \
    --limit 200 \
    --host 10.11.5.24 \
    --port 1523 \
    --service TEST2

  java -cp tools/vendor/oracle/ojdbc6-11.2.0.4.jar:tools ErpJdbcProbe \
    --view avtc \
    --fg CXXUSLO2----.SANAKL4 \
    --limit 200 \
    --host 10.11.5.24 \
    --port 1523 \
    --service TEST2

The program prompts for the ERP password at runtime. Do not save the password in
this file or in shell history. CSV files are written to tools/output/erp_probe/.
Note: CXXUSLO2 contains the letter O, not the digit 0.
*/

import java.io.Console;
import java.io.IOException;
import java.io.PrintWriter;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.List;

public final class ErpJdbcProbe {
    private static final String RAKEN_VIEW = "XXMFG_BOM_EXPAND_ALL_RK1_V";
    private static final String AVTC_VIEW = "XXMFG_BOM_EXPAND_ALL_VN1_V";

    private String view = "both";
    private String fg = null;
    private String fgLike = null;
    private String component = null;
    private int limit = 50;
    private Path outputDir = Paths.get("tools", "output", "erp_probe");
    private String user = envOrDefault("ERP_USER", "AIRO");
    private String host = envOrDefault("ERP_HOST", "10.11.5.24");
    private int port = Integer.parseInt(envOrDefault("ERP_PORT", "1523"));
    private String service = envOrDefault("ERP_SERVICE", "TEST2");
    private boolean noData = false;

    public static void main(String[] args) throws Exception {
        ErpJdbcProbe probe = new ErpJdbcProbe();
        probe.parseArgs(args);
        probe.run();
    }

    private static String envOrDefault(String name, String defaultValue) {
        String value = System.getenv(name);
        if (value == null || value.isBlank()) {
            return defaultValue;
        }
        return value;
    }

    private void parseArgs(String[] args) {
        for (int i = 0; i < args.length; i++) {
            String arg = args[i];
            switch (arg) {
                case "--view":
                    view = requireValue(args, ++i, arg);
                    break;
                case "--fg":
                    fg = requireValue(args, ++i, arg);
                    break;
                case "--fg-like":
                    fgLike = requireValue(args, ++i, arg);
                    break;
                case "--component":
                    component = requireValue(args, ++i, arg);
                    break;
                case "--limit":
                    limit = Integer.parseInt(requireValue(args, ++i, arg));
                    break;
                case "--output-dir":
                    outputDir = Paths.get(requireValue(args, ++i, arg));
                    break;
                case "--user":
                    user = requireValue(args, ++i, arg);
                    break;
                case "--host":
                    host = requireValue(args, ++i, arg);
                    break;
                case "--port":
                    port = Integer.parseInt(requireValue(args, ++i, arg));
                    break;
                case "--service":
                    service = requireValue(args, ++i, arg);
                    break;
                case "--no-data":
                    noData = true;
                    break;
                case "--help":
                case "-h":
                    printHelp();
                    System.exit(0);
                    break;
                default:
                    throw new IllegalArgumentException("Unknown argument: " + arg);
            }
        }
        if (!view.equals("raken") && !view.equals("avtc") && !view.equals("both")) {
            throw new IllegalArgumentException("--view must be raken, avtc, or both");
        }
        if (limit < 1) {
            throw new IllegalArgumentException("--limit must be at least 1");
        }
        int filters = 0;
        filters += fg == null ? 0 : 1;
        filters += fgLike == null ? 0 : 1;
        filters += component == null ? 0 : 1;
        if (filters > 1) {
            throw new IllegalArgumentException("Use only one of --fg, --fg-like, or --component");
        }
    }

    private static String requireValue(String[] args, int index, String option) {
        if (index >= args.length) {
            throw new IllegalArgumentException(option + " requires a value");
        }
        return args[index];
    }

    private static void printHelp() {
        System.out.println("Usage: java -cp <ojdbc.jar>:tools ErpJdbcProbe [options]");
        System.out.println("Options:");
        System.out.println("  --view raken|avtc|both   Default: both");
        System.out.println("  --fg PART_NUMBER          Optional TOP_ASSEMBLY_ITEM filter");
        System.out.println("  --fg-like PATTERN         Optional TOP_ASSEMBLY_ITEM LIKE pattern");
        System.out.println("  --component PART_NUMBER   Optional COMPONENT_ITEM filter");
        System.out.println("  --limit N                 Default: 50");
        System.out.println("  --output-dir DIR          Default: tools/output/erp_probe");
        System.out.println("  --user USER               Default: ERP_USER env var, then AIRO");
        System.out.println("  --host HOST               Default: ERP_HOST env var, then 10.11.5.24");
        System.out.println("  --port PORT               Default: ERP_PORT env var, then 1523");
        System.out.println("  --service SERVICE         Default: ERP_SERVICE env var, then TEST2");
        System.out.println("  --no-data                 Export column metadata only");
    }

    private void run() throws Exception {
        String password = password();
        String url = "jdbc:oracle:thin:@//" + host + ":" + port + "/" + service;
        Class.forName("oracle.jdbc.OracleDriver");

        System.out.println("Connecting as " + user + " to " + url);
        Files.createDirectories(outputDir);
        try (Connection conn = DriverManager.getConnection(url, user, password)) {
            System.out.println("Connected.");
            for (ViewTarget target : targets()) {
                exportColumns(conn, target);
                if (!noData) {
                    exportRows(conn, target);
                }
            }
        }
        System.out.println("Done. CSV files written to " + outputDir);
    }

    private String password() throws IOException {
        String envPassword = System.getenv("ERP_PASSWORD");
        if (envPassword != null && !envPassword.isBlank()) {
            return envPassword;
        }
        Console console = System.console();
        if (console != null) {
            char[] chars = console.readPassword("ERP password: ");
            return new String(chars);
        }
        System.out.print("ERP password: ");
        System.out.flush();
        byte[] input = System.in.readAllBytes();
        return new String(input, StandardCharsets.UTF_8).trim();
    }

    private List<ViewTarget> targets() {
        List<ViewTarget> targets = new ArrayList<>();
        if (view.equals("raken") || view.equals("both")) {
            targets.add(new ViewTarget("raken", RAKEN_VIEW));
        }
        if (view.equals("avtc") || view.equals("both")) {
            targets.add(new ViewTarget("avtc", AVTC_VIEW));
        }
        return targets;
    }

    private void exportColumns(Connection conn, ViewTarget target) throws SQLException, IOException {
        String sql =
            "SELECT owner, table_name, column_id, column_name, data_type " +
            "FROM all_tab_columns " +
            "WHERE table_name = ? " +
            "ORDER BY owner, table_name, column_id";
        Path path = outputDir.resolve(target.label + "_columns.csv");
        try (PreparedStatement stmt = conn.prepareStatement(sql)) {
            stmt.setString(1, target.viewName);
            try (ResultSet rs = stmt.executeQuery()) {
                int count = writeResultSet(path, rs);
                System.out.println("  " + target.label + " columns: " + count + " -> " + path);
            }
        }
    }

    private void exportRows(Connection conn, ViewTarget target) throws SQLException, IOException {
        String suffix;
        String sql;
        if (fg != null && !fg.isBlank()) {
            suffix = "fg_sample";
            sql = "SELECT * FROM " + target.viewName + " WHERE TOP_ASSEMBLY_ITEM = ? AND ROWNUM <= ?";
        } else if (fgLike != null && !fgLike.isBlank()) {
            suffix = "fg_like_sample";
            sql = "SELECT * FROM " + target.viewName + " WHERE TOP_ASSEMBLY_ITEM LIKE ? AND ROWNUM <= ?";
        } else if (component != null && !component.isBlank()) {
            suffix = "component_sample";
            sql = "SELECT * FROM " + target.viewName + " WHERE COMPONENT_ITEM = ? AND ROWNUM <= ?";
        } else {
            suffix = "sample";
            sql = "SELECT * FROM " + target.viewName + " WHERE ROWNUM <= ?";
        }
        Path path = outputDir.resolve(target.label + "_" + suffix + ".csv");
        try (PreparedStatement stmt = conn.prepareStatement(sql)) {
            if (fg != null && !fg.isBlank()) {
                stmt.setString(1, fg);
                stmt.setInt(2, limit);
            } else if (fgLike != null && !fgLike.isBlank()) {
                stmt.setString(1, fgLike);
                stmt.setInt(2, limit);
            } else if (component != null && !component.isBlank()) {
                stmt.setString(1, component);
                stmt.setInt(2, limit);
            } else {
                stmt.setInt(1, limit);
            }
            try (ResultSet rs = stmt.executeQuery()) {
                int count = writeResultSet(path, rs);
                System.out.println("  " + target.label + " rows:    " + count + " -> " + path);
            }
        }
    }

    private static int writeResultSet(Path path, ResultSet rs) throws SQLException, IOException {
        int count = 0;
        try (PrintWriter out = new PrintWriter(Files.newBufferedWriter(path, StandardCharsets.UTF_8))) {
            ResultSetMetaData meta = rs.getMetaData();
            int columns = meta.getColumnCount();
            for (int i = 1; i <= columns; i++) {
                if (i > 1) {
                    out.print(",");
                }
                out.print(csv(meta.getColumnLabel(i)));
            }
            out.println();
            while (rs.next()) {
                for (int i = 1; i <= columns; i++) {
                    if (i > 1) {
                        out.print(",");
                    }
                    Object value = rs.getObject(i);
                    out.print(csv(value == null ? "" : value.toString()));
                }
                out.println();
                count++;
            }
        }
        return count;
    }

    private static String csv(String value) {
        boolean quote = value.contains(",") || value.contains("\"") || value.contains("\n") || value.contains("\r");
        String escaped = value.replace("\"", "\"\"");
        return quote ? "\"" + escaped + "\"" : escaped;
    }

    private static final class ViewTarget {
        final String label;
        final String viewName;

        ViewTarget(String label, String viewName) {
            this.label = label;
            this.viewName = viewName;
        }
    }
}
