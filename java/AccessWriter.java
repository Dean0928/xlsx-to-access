import com.healthmarketscience.jackcess.*;
import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;

public final class AccessWriter {
    private static String text(DataInputStream input) throws IOException {
        int size = input.readInt();
        if (size == -1) return null;
        if (size < 0 || size > 1_000_000) throw new IOException("Invalid UTF-8 record length");
        byte[] data = new byte[size];
        input.readFully(data);
        return new String(data, StandardCharsets.UTF_8);
    }

    public static void main(String[] args) throws IOException {
        try (Database db = DatabaseBuilder.create(Database.FileFormat.V2007, Path.of(args[0]).toFile());
             DataInputStream input = new DataInputStream(new BufferedInputStream(System.in))) {
            String name;
            while ((name = text(input)) != null) {
                int width = input.readInt();
                String key = text(input);
                String[] fields = new String[width];
                TableBuilder builder = new TableBuilder(name);
                for (int i = 0; i < width; i++) {
                    fields[i] = text(input);
                    boolean isKey = fields[i].equals(key);
                    ColumnBuilder column = new ColumnBuilder(fields[i], isKey ? DataType.TEXT : DataType.MEMO);
                    if (isKey) {
                        column.setLengthInUnits(255);
                        column.putProperty(PropertyMap.REQUIRED_PROP, true);
                        column.putProperty(PropertyMap.ALLOW_ZERO_LEN_PROP, false);
                    }
                    builder.addColumn(column);
                }
                if (key != null) builder.setPrimaryKey(key);
                Table table = builder.toTable(db);
                for (int i = 0; i < width; i++) {
                    if (!fields[i].equals(table.getColumns().get(i).getName())) {
                        throw new IOException("Access did not retain the exact field names");
                    }
                }
                int count = 0;
                int marker;
                while ((marker = input.readUnsignedByte()) == 1) {
                    Object[] row = new Object[width];
                    for (int i = 0; i < width; i++) row[i] = text(input);
                    table.addRow(row);
                    ++count;
                }
                if (marker != 0 || table.getRowCount() != count) {
                    throw new IOException("Unexpected row count: " + name);
                }
            }
        }
    }
}
