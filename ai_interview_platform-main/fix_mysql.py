"""Fix app.py to replace flask-mysqldb with pure pymysql for Vercel compatibility."""

with open('app.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

out = []
skip_next = False
i = 0
while i < len(lines):
    line = lines[i]

    # Remove pymysql.install_as_MySQLdb()
    if 'pymysql.install_as_MySQLdb()' in line:
        i += 1
        continue

    # Remove flask_mysqldb import
    if 'from flask_mysqldb import MySQL' in line:
        i += 1
        continue

    # Replace the MySQL config block + mysql = MySQL(app)
    if "MYSQL_HOST" in line and "app.config" in line:
        # Write new config block
        out.append("# --- MySQL Config (pure pymysql - Vercel compatible) ---\n")
        out.append("DB_CONFIG = {\n")
        out.append("    'host':     os.getenv('MYSQL_HOST',     'localhost'),\n")
        out.append("    'user':     os.getenv('MYSQL_USER',     'root'),\n")
        out.append("    'password': os.getenv('MYSQL_PASSWORD', '1234'),\n")
        out.append("    'db':       os.getenv('MYSQL_DB',       'ai_interview_platform'),\n")
        out.append("    'port':     int(os.getenv('MYSQL_PORT', 3306)),\n")
        out.append("    'charset':  'utf8mb4',\n")
        out.append("    'autocommit': True,\n")
        out.append("}\n")
        out.append("\n")
        out.append("def get_db():\n")
        out.append("    return pymysql.connect(**DB_CONFIG)\n")
        # Skip until we find mysql = MySQL(app)
        while i < len(lines) and 'mysql = MySQL(app)' not in lines[i]:
            i += 1
        i += 1  # skip the mysql = MySQL(app) line
        continue

    # Replace mysql.connection.cursor() -> get_db() + cursor
    if 'mysql.connection.cursor()' in line:
        indent = len(line) - len(line.lstrip())
        sp = ' ' * indent
        out.append(sp + 'conn = get_db()\n')
        out.append(sp + 'cur = conn.cursor()\n')
        i += 1
        continue

    # Replace mysql.connection.commit()
    if 'mysql.connection.commit()' in line:
        line = line.replace('mysql.connection.commit()', 'conn.commit()')

    # After cur.close(), add conn.close() if not already there
    if line.strip() == 'cur.close()':
        indent = len(line) - len(line.lstrip())
        sp = ' ' * indent
        out.append(line)
        # Check if next line already has conn.close()
        if i + 1 < len(lines) and 'conn.close()' not in lines[i + 1]:
            out.append(sp + 'conn.close()\n')
        i += 1
        continue

    out.append(line)
    i += 1

with open('app.py', 'w', encoding='utf-8') as f:
    f.writelines(out)

print("Done!")
