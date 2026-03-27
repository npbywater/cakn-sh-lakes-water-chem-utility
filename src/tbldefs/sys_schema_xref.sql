CREATE TABLE [sys_schema_xref] (
  [source_column_name] VARCHAR (255) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [target_column_name] VARCHAR (255),
  [target_column_order] DOUBLE,
  [column_type] LONG,
  [column_size] LONG,
  [column_attribute] LONG
)
