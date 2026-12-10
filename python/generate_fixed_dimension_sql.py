import openpyxl, os, glob

def format_val(val, col_type):
    if val is None:
        return 'NULL'
    s = str(val).strip()
    if s == '' or s.upper() == 'NONE' or s.upper() == 'NULL':
        return 'NULL'
    
    col_type_upper = col_type.upper()
    if 'INT' in col_type_upper:
        try:
            v_float = float(s)
            return str(int(v_float))
        except (ValueError, TypeError):
            return 'NULL'
    elif any(t in col_type_upper for t in ['FLOAT', 'DECIMAL', 'NUMERIC', 'REAL']):
        try:
            v_float = float(s)
            if v_float.is_integer():
                return str(int(v_float))
            return str(round(v_float, 4))
        except (ValueError, TypeError):
            return 'NULL'
    else:
        # String type (NVARCHAR / VARCHAR)
        s_esc = s.replace("'", "''")
        return f"N'{s_esc}'"

table_specs = {
    'song list(dimension).xlsx': {
        'sql_file': 'song list(dimension).sql',
        'table': 'song_list',
        'cols': [
            ('singer', 'NVARCHAR(255)'),
            ('song', 'NVARCHAR(255)'),
            ('release_year', 'INT')
        ],
        'src_cols': [0, 1, 2]
    },
    'singer list(dimension).xlsx': {
        'sql_file': 'singer list(dimension).sql',
        'table': 'singer_list',
        'cols': [
            ('no', 'INT'),
            ('singer', 'NVARCHAR(255)'),
            ('score', 'INT'),
            ('country', 'NVARCHAR(100)'),
            ('language', 'NVARCHAR(100)'),
            ('gerne', 'NVARCHAR(100)'),
            ('group', 'NVARCHAR(100)')
        ],
        'src_cols': [0, 1, 2, 3, 4, 5, 6]
    },
    'musik original grade(dimension).xlsx': {
        'sql_file': 'musik original grade(dimension).sql',
        'table': 'musik_original_grade',
        'cols': [
            ('singer', 'NVARCHAR(255)'),
            ('song', 'NVARCHAR(255)'),
            ('year', 'INT'),
            ('month', 'DECIMAL(10, 1)'),
            ('lyrics', 'FLOAT'),
            ('melody', 'FLOAT'),
            ('memory', 'FLOAT'),
            ('feeling', 'FLOAT'),
            ('label', 'NVARCHAR(100)')
        ],
        'src_cols': [0, 1, 2, 3, 4, 5, 6, 7, 8]  # Exclude colored columns (9..13)
    },
    'award list(dimension).xlsx': {
        'sql_file': 'award list(dimension).sql',
        'table': 'award_list',
        'cols': [
            ('item', 'NVARCHAR(100)'),
            ('year', 'INT'),
            ('name', 'NVARCHAR(255)'),
            ('award', 'NVARCHAR(255)')
        ],
        'src_cols': [0, 1, 2, 3]
    },
    'duo list(dimension).xlsx': {
        'sql_file': 'duo list(dimension).sql',
        'table': 'duo_list',
        'cols': [
            ('name', 'NVARCHAR(255)'),
            ('duo', 'NVARCHAR(255)'),
            ('score', 'INT'),
            ('country', 'NVARCHAR(100)'),
            ('language', 'NVARCHAR(100)'),
            ('gerne', 'NVARCHAR(100)'),
            ('group', 'NVARCHAR(100)')
        ],
        'src_cols': [0, 1, 2, 3, 4, 5, 6]
    },
    'hall of fame-singer(dimension).xlsx': {
        'sql_file': 'hall of fame-singer(dimension).sql',
        'table': 'hall_of_fame_singer',
        'cols': [
            ('no', 'INT'),
            ('singer', 'NVARCHAR(255)'),
            ('year', 'INT')
        ],
        'src_cols': [0, 1, 2]
    },
    'hall of fame-song(dimension).xlsx': {
        'sql_file': 'hall of fame-song(dimension).sql',
        'table': 'hall_of_fame_song',
        'cols': [
            ('no', 'INT'),
            ('singer', 'NVARCHAR(255)'),
            ('song', 'NVARCHAR(255)'),
            ('year', 'INT')
        ],
        'src_cols': [0, 1, 2, 3]
    },
    'label-reward-score(dimension).xlsx': {
        'sql_file': 'label-reward-score(dimension).sql',
        'table': 'label_reward_score',
        'cols': [
            ('label', 'NVARCHAR(100)'),
            ('reward', 'FLOAT'),
            ('score', 'FLOAT')
        ],
        'src_cols': [0, 1, 2]
    },
    'month-number(dimension).xlsx': {
        'sql_file': 'month-number(dimension).sql',
        'table': 'month_number',
        'cols': [
            ('year', 'INT'),
            ('month', 'DECIMAL(10, 1)'),
            ('number', 'DECIMAL(10, 1)')
        ],
        'src_cols': [0, 1, 2]
    },
    'singer score advancement(dimension).xlsx': {
        'sql_file': 'singer score advancement(dimension).sql',
        'table': 'singer_score_advancement',
        'cols': [
            ('score', 'INT'),
            ('advancement_condition', 'FLOAT')
        ],
        'src_cols': [0, 1]
    },
    'special award(dimension).xlsx': {
        'sql_file': 'special award(dimension).sql',
        'table': 'special_award',
        'cols': [
            ('item', 'NVARCHAR(100)'),
            ('year', 'INT'),
            ('name', 'NVARCHAR(255)'),
            ('award', 'NVARCHAR(255)')
        ],
        'src_cols': [0, 1, 2, 3]
    }
}

def generate_sql():
    batch_size = 500
    for xlsx_file, spec in table_specs.items():
        if not os.path.exists(xlsx_file):
            print(f"Skipping {xlsx_file} (not found)")
            continue
        
        sql_file = spec['sql_file']
        table_name = spec['table']
        cols = spec['cols']
        src_cols = spec['src_cols']
        
        wb = openpyxl.load_workbook(xlsx_file, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        data_rows = all_rows[1:]  # skip header
        
        print(f"Generating {sql_file} for table dbo.[{table_name}] ({len(data_rows)} rows)...")
        
        lines = []
        lines.append("-- ==========================================================================")
        lines.append(f"-- SQL Table and Data for {xlsx_file}")
        lines.append("-- Compatible with Microsoft SQL Server (T-SQL / SSMS)")
        lines.append("-- ==========================================================================")
        lines.append(f"IF OBJECT_ID(N'dbo.[{table_name}]', N'U') IS NOT NULL DROP TABLE dbo.[{table_name}];")
        lines.append("GO")
        lines.append(f"CREATE TABLE dbo.[{table_name}] (")
        col_defs = [f"    [{cname}] {ctype}" for cname, ctype in cols]
        lines.append(",\n".join(col_defs))
        lines.append(");")
        lines.append("GO\n")
        
        col_names_str = ", ".join([f"[{cname}]" for cname, _ in cols])
        
        # Batch insert
        valid_rows = []
        for r in data_rows:
            # check if entire row is None
            row_vals = [r[idx] if idx < len(r) else None for idx in src_cols]
            if all(v is None or str(v).strip() == '' for v in row_vals):
                continue
            formatted_vals = [format_val(v, cols[i][1]) for i, v in enumerate(row_vals)]
            valid_rows.append(f"({', '.join(formatted_vals)})")
        
        total_batches = (len(valid_rows) + batch_size - 1) // batch_size
        for b_idx in range(total_batches):
            batch = valid_rows[b_idx * batch_size : (b_idx + 1) * batch_size]
            lines.append(f"INSERT INTO dbo.[{table_name}] ({col_names_str}) VALUES")
            for r_idx, r_str in enumerate(batch):
                sep = ";" if r_idx == len(batch) - 1 else ","
                lines.append(f"{r_str}{sep}")
            lines.append("GO\n")
        
        # Write file with utf-8 (no BOM) so both SSMS and sqlcmd -f 65001 run cleanly
        with open(sql_file, 'w', encoding='utf-8') as f_out:
            f_out.write("\n".join(lines))
        print(f"  -> Successfully written {len(valid_rows)} rows across {total_batches} batches to {sql_file}")

if __name__ == '__main__':
    generate_sql()
