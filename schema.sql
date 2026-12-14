-- 1. Create item_master table
CREATE TABLE item_master (
    component_code VARCHAR PRIMARY KEY,
    material_description VARCHAR NOT NULL,
    uom VARCHAR NOT NULL,
    sap_code VARCHAR,
    plant VARCHAR
);

-- 2. Create assembly_master table
CREATE TABLE assembly_master (
    assembly_name VARCHAR PRIMARY KEY,
    stage VARCHAR NOT NULL CHECK (stage IN ('WS', 'MS', 'FS', 'FINAL')),
    product_type VARCHAR,
    wood_type VARCHAR,
    sku_code VARCHAR,
    packaging_dimensions VARCHAR,
    product_dimensions VARCHAR,
    gross_weight DECIMAL,
    net_weight DECIMAL,
    sap_code VARCHAR,
    plant VARCHAR
);

-- 3. Create bom_structure table
CREATE TABLE bom_structure (
    bom_id SERIAL PRIMARY KEY,
    parent_assembly VARCHAR NOT NULL REFERENCES assembly_master(assembly_name),
    child_raw_material_code VARCHAR REFERENCES item_master(component_code),
    child_sub_assembly VARCHAR REFERENCES assembly_master(assembly_name),
    quantity DECIMAL NOT NULL,
    CONSTRAINT chk_child_exclusive CHECK (
        (child_raw_material_code IS NOT NULL AND child_sub_assembly IS NULL) OR
        (child_raw_material_code IS NULL AND child_sub_assembly IS NOT NULL)
    )
);
