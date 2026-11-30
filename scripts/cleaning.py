from pathlib import Path
import pandas as pd

# Project folders and files
BASE_DIR = Path(__file__).resolve().parents[1]
INPUT_FILE = BASE_DIR / "data" / "QuickBite_Assessment.xlsx"
OUTPUT_DIR = BASE_DIR / "cleaned_data"
CLEANED_FILE = OUTPUT_DIR / "Quick_Bite_Data_Cleaning.xlsx"
COMBINED_FILE = OUTPUT_DIR / "Quick_Bite_Combined_Data.xlsx"
DUPLICATE_REVIEW_FILE = OUTPUT_DIR / "Duplicate_ID_Review.xlsx"
DUPLICATE_REVIEW = []



# 1. Load the six sheets from Excel

def load_data():
    if not INPUT_FILE.exists():
        print("Input Excel file not found:", INPUT_FILE)
        print("Please place QuickBite_Assessment.xlsx inside the data folder.")
        return None


    print("Loading QuickBite workbook...")
    sheets = pd.read_excel(INPUT_FILE, sheet_name=None)


    required_sheets = [
        "orders", "customers", "restaurants", "areas",
        "delivery_partners", "feedback"
    ]

    missing_sheets = []
    for sheet in required_sheets:
        if sheet not in sheets:
            missing_sheets.append(sheet)

    if missing_sheets:
        print("Missing sheets:", missing_sheets)
        return None


    data = {}
    for sheet in required_sheets:
        data[sheet] = sheets[sheet].copy()

    return data



# 2. Make column names consistent

def standardize_columns(df):
    df = df.copy()
    new_columns = []

    for column in df.columns:
        column = str(column).strip().lower()
        new_name = ""
        add_separator = False

        for character in column:
            if character.isalpha() or character.isdigit():
                new_name += character
                add_separator = False
            else:
                if new_name != "" and not add_separator:
                    new_name += "_"
                    
                    add_separator = True

        new_columns.append(new_name.strip("_"))

    df.columns = new_columns
    return df



# 3. Remove extra spaces from text columns

def clean_text_values(df):
    df = df.copy()

    for column in df.columns:
        if df[column].dtype == "object" or df[column].dtype == "string":
            cleaned_values = []

            for value in df[column]:
                if isinstance(value, str):
                    value = value.strip()
                    if value == "":
                        value = pd.NA
                cleaned_values.append(value)

            df[column] = cleaned_values

    return df



# 4. Remove exact duplicate rows

def remove_exact_duplicates(df, table_name):
    before = len(df)
    df = df.drop_duplicates().copy()
    removed = before - len(df)

    print(table_name, "- Removed exact duplicate rows:", removed)
    return df



# 5. Handle duplicate primary keys

def clean_primary_key(df, key_column, table_name):
    global DUPLICATE_REVIEW
    df = df.copy()

    # Remove rows where the primary key is empty.
    df = df.dropna(subset=[key_column])

    # Find IDs that appear more than once.
    duplicate_rows = df[df.duplicated(subset=[key_column], keep=False)].copy()
    if duplicate_rows.empty:
        return df

    # Save different records with the same ID for manual review.
    for key in duplicate_rows[key_column].unique():
        group = duplicate_rows[duplicate_rows[key_column] == key]


        if len(group.drop_duplicates()) > 1:
            review = group.copy()
            review.insert(0, "table_name", table_name)
            DUPLICATE_REVIEW.append(review)


    # For each ID, keep the row with the most filled values.
    # If the number is equal, keep the first row.
    rows_to_keep = []

    for key in df[key_column].unique():
        group = df[df[key_column] == key]

        best_row_index = group.index[0]
        best_count = group.iloc[0].notna().sum()

        for index, row in group.iterrows():
            filled_count = row.notna().sum()

            if filled_count > best_count:
                best_count = filled_count
                best_row_index = index


        rows_to_keep.append(best_row_index)


    df = df.loc[rows_to_keep].copy()
    print(table_name, "- Primary key duplicates checked.")
    return df



# 6. Standardize category names

def standardize_categories(data):
    category_mappings = {
        "restaurants": {
            "cuisine": {
                "biriyani": "Biryani",
                "biryani": "Biryani",
                "n. indian": "North Indian",
                "north-indian": "North Indian",
                "north indian": "North Indian",
                "south-indian": "South Indian",
                "south indian": "South Indian",
                "dessert": "Desserts",
                "desserts": "Desserts"
            }
        },
        "delivery_partners": {
            "vehicle_type": {
                "bike": "Bike",
                "motor bike": "Bike",
                "motorbike": "Bike",
                "activa": "Scooter",
                "scooty": "Scooter",
                "scooter": "Scooter",
                "ev": "Electric Scooter",
                "ev scooter": "Electric Scooter",
                "e-scooter": "Electric Scooter",
                "bicycle": "Bicycle",
                "cycle": "Bicycle"
            }
        },
        "orders": {
            "payment_mode": {
                "card": "Card",
                "wallet": "Wallet",
                "upi": "UPI",
                "gpay": "Google Pay",
                "google pay": "Google Pay",
                "phonepe": "PhonePe",
                "cash": "Cash",
                "cod": "Cash on Delivery",
                "cash on delivery": "Cash on Delivery",
                "credit card": "Credit Card",
                "debit card": "Debit Card",
                "amazon pay": "Amazon Pay",
                "paytm wallet": "Paytm Wallet"
            },
            "order_status": {
                "delivered": "Delivered",
                "cancelled": "Cancelled",
                "canceled": "Cancelled",
                "pending": "Pending",
                "processing": "Processing",
                "completed": "Completed"
            }
        }
    }


    for table_name in category_mappings:
        for column_name in category_mappings[table_name]:
            mapping = category_mappings[table_name][column_name]


            if column_name not in data[table_name].columns:
                continue


            cleaned_values = []
            for value in data[table_name][column_name]:
                if pd.isna(value):
                    cleaned_values.append(value)
                    continue

                value = str(value).strip().lower()
                if value in mapping:
                    cleaned_values.append(mapping[value])
                else:
                    cleaned_values.append(value.title())

            data[table_name][column_name] = cleaned_values
            print("Standardized", table_name + "." + column_name)

    return data



# 7. Check category values after standardization

def verify_categories(data):
    columns_to_check = {
        "restaurants": ["cuisine"],
        "delivery_partners": ["vehicle_type"],
        "orders": ["payment_mode", "order_status"]
    }


    print("\nCATEGORY VERIFICATION")
    for table_name in columns_to_check:
        for column in columns_to_check[table_name]:
            print("\n" + table_name + "." + column)
            print(data[table_name][column].value_counts(dropna=False).to_string())

    print("\nCategory checking completed.")



# 8. Convert date and numeric columns

def convert_data_types(data):
    date_columns = {
        "areas": [],
        "restaurants": ["onboard_date"],
        "delivery_partners": ["join_date"],
        "customers": ["signup_date"],
        "orders": ["order_datetime"],
        "feedback": ["feedback_date"]
    }


    numeric_columns = {
        "restaurants": ["rating"],
        "orders": ["order_amount", "delivery_minutes"],
        "feedback": ["rating"]
    }


    # Convert date columns.
    for table_name in date_columns:
        for column in date_columns[table_name]:
            original = data[table_name][column].copy()
            converted = pd.to_datetime(original, format="mixed", dayfirst=True, errors="coerce")

            invalid_dates = original[original.notna() & converted.isna()]
            if not invalid_dates.empty:
                print("\nInvalid dates in", table_name + "." + column)
                print(invalid_dates.unique()[:20])

            data[table_name][column] = converted
            print(table_name + "." + column, "- Missing dates:", converted.isna().sum())


    # Convert numeric columns.
    for table_name in numeric_columns:
        for column in numeric_columns[table_name]:
            original = data[table_name][column].copy()
            cleaned_values = []

            if column == "order_amount":
                # Convert order_amount into numeric values
                cleaned_values = (
                    original.astype("string")
                    .str.replace(r"(?i)rs\.?|inr", "", regex=True)
                    .str.replace(",", "", regex=False)
                    .str.strip()
                )

                converted = pd.to_numeric(
                    cleaned_values,
                    errors="coerce"
                )

            elif column == "delivery_minutes":
                # Get the number from values such as 18 min or 26m.
                for value in original:
                    if pd.isna(value):
                        cleaned_values.append(pd.NA)
                    else:
                        number = ""
                        for character in str(value):
                            if character.isdigit() or character == "." or (character == "-" and number == ""):
                                number += character
                            elif number != "":
                                break
                        cleaned_values.append(number)

                converted = pd.to_numeric(pd.Series(cleaned_values, index=original.index), errors="coerce")

            else:
                converted = pd.to_numeric(original, errors="coerce")


            invalid_values = original[original.notna() & converted.isna()]
            if not invalid_values.empty:
                print("\nInvalid values in", table_name + "." + column)
                print(invalid_values.unique()[:20])

            data[table_name][column] = converted
            print(table_name + "." + column, "- Missing values:", converted.isna().sum())

    return data



# 9. Remove rows with missing mandatory values

def remove_missing_mandatory_values(data):
    mandatory_columns = {
        "areas": ["area_id", "area_name", "city"],
        "restaurants": ["restaurant_id", "restaurant_name", "area_id", "cuisine"],
        "delivery_partners": ["partner_id", "partner_name"],
        "customers": ["customer_id", "customer_name"],
        "orders": ["order_id", "customer_id", "restaurant_id", "order_datetime", "order_amount", "order_status"],
        "feedback": ["feedback_id", "order_id"]
    }


    for table_name in mandatory_columns:
        columns = mandatory_columns[table_name]
        print("\nChecking", table_name)
        print("Missing values:")
        print(data[table_name][columns].isna().sum())

        missing_rows = data[table_name][columns].isna().any(axis=1).sum()
        print("Rows with missing mandatory values:", missing_rows)

        before = len(data[table_name])
        data[table_name] = data[table_name].dropna(subset=columns).copy()
        removed = before - len(data[table_name])
        print("Rows removed:", removed)

    return data



# 10. Check relationships between tables

def validate_relationships(data):
    valid_area_ids = set(data["areas"]["area_id"])


    # Remove restaurants linked to areas that do not exist.
    data["restaurants"] = data["restaurants"][data["restaurants"]["area_id"].isin(valid_area_ids)].copy()


    # Customer area is optional. Invalid area values become missing.
    invalid_customer_areas = ~data["customers"]["area_id"].isin(valid_area_ids)
    data["customers"].loc[invalid_customer_areas, "area_id"] = pd.NA


    valid_customer_ids = set(data["customers"]["customer_id"])
    valid_restaurant_ids = set(data["restaurants"]["restaurant_id"])
    valid_partner_ids = set(data["delivery_partners"]["partner_id"])


    # Orders must have a valid customer and restaurant.
    valid_customers = data["orders"]["customer_id"].isin(valid_customer_ids)
    valid_restaurants = data["orders"]["restaurant_id"].isin(valid_restaurant_ids)
    data["orders"] = data["orders"][valid_customers & valid_restaurants].copy()


    # Partner details are optional. Invalid partner IDs become missing.
    invalid_partners = ~data["orders"]["partner_id"].isin(valid_partner_ids)
    data["orders"].loc[invalid_partners, "partner_id"] = pd.NA


    # Feedback must belong to an existing order.
    valid_order_ids = set(data["orders"]["order_id"])
    data["feedback"] = data["feedback"][data["feedback"]["order_id"].isin(valid_order_ids)].copy()


    print("\nForeign key checking completed.")
    return data



# 11. Check primary keys after cleaning

def validate_primary_keys(data):
    primary_keys = {
        "areas": "area_id",
        "restaurants": "restaurant_id",
        "delivery_partners": "partner_id",
        "customers": "customer_id",
        "orders": "order_id",
        "feedback": "feedback_id"
    }


    for table_name in primary_keys:
        key = primary_keys[table_name]
        if data[table_name][key].isna().any():
            raise ValueError(table_name + " has missing primary keys.")
        if data[table_name][key].duplicated().any():
            raise ValueError(table_name + " has duplicate values in " + key)

    print("All primary keys are valid.")



# 12. Save the six cleaned tables into one Excel workbook

def export_cleaned_data(data):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(CLEANED_FILE, engine="openpyxl") as writer:
        for table_name in data:
            data[table_name].to_excel(writer, sheet_name=table_name, index=False)

    print("\nCleaned workbook created:", CLEANED_FILE)



# 13. Combine feedback for each order

def aggregate_feedback(feedback):
    feedback_rows = []

    for order_id in feedback["order_id"].unique():
        order_feedback = feedback[feedback["order_id"] == order_id]
        average_rating = order_feedback["rating"].mean()

        comments = []
        for comment in order_feedback["comment"]:
            if pd.isna(comment):
                continue

            comment = str(comment).strip()
            if comment != "" and comment not in comments:
                comments.append(comment)

        if len(comments) == 0:
            combined_comment = pd.NA
        else:
            combined_comment = " | ".join(comments)

        feedback_rows.append({
            "order_id": order_id,
            "rating": average_rating,
            "comment": combined_comment
        })

    feedback_summary = pd.DataFrame(feedback_rows, columns=["order_id", "rating", "comment"])
    return feedback_summary



# 14. Join the six tables into one dataset

def create_combined_data(data):
    orders = data["orders"].copy()
    customers = data["customers"].copy()
    restaurants = data["restaurants"].copy()
    areas = data["areas"].copy()
    partners = data["delivery_partners"].copy()
    feedback = data["feedback"].copy()

    # Combine feedback first so each order has only one feedback row.
    feedback_summary = aggregate_feedback(feedback)


    combined = orders.merge(
        customers[["customer_id", "customer_name"]],
        on="customer_id", how="left", validate="many_to_one"
    )

    combined = combined.merge(
        restaurants[["restaurant_id", "restaurant_name", "area_id", "cuisine"]],
        on="restaurant_id", how="left", validate="many_to_one"
    )

    combined = combined.merge(
        areas[["area_id", "area_name", "city"]],
        on="area_id", how="left", validate="many_to_one"
    )

    combined = combined.merge(
        partners[["partner_id", "partner_name", "vehicle_type"]],
        on="partner_id", how="left", validate="many_to_one"
    )

    combined = combined.merge(
        feedback_summary,
        on="order_id", how="left", validate="one_to_one"
    )


    # Split order datetime into date, time and weekday.
    combined["order_date"] = combined["order_datetime"].dt.date
    combined["order_time"] = combined["order_datetime"].dt.strftime("%H:%M:%S")
    combined["order_day"] = combined["order_datetime"].dt.day_name()



    # Delivery taking more than 45 minutes is marked late.
    # Missing delivery times remain unknown.
    combined["is_late"] = pd.NA
    for index, value in combined["delivery_minutes"].items():
        if pd.notna(value):
            combined.loc[index, "is_late"] = value > 45
    combined["is_late"] = combined["is_late"].astype("boolean")



    required_columns = [
        "order_id", "order_date", "order_time", "order_day", "customer_name",
        "restaurant_name", "cuisine", "area_name", "city", "partner_name",
        "vehicle_type", "order_amount", "payment_mode", "coupon_code",
        "order_status", "delivery_minutes", "is_late", "rating", "comment"
    ]
    combined = combined[required_columns].copy()


    # Check that each order appears only once.
    if combined["order_id"].duplicated().any():
        raise ValueError("Duplicate order IDs found in combined data.")
    if len(combined) != orders["order_id"].nunique():
        raise ValueError("Combined row count does not match unique orders.")

    return combined



# 15. Save the combined dataset

def export_combined_data(combined):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(COMBINED_FILE, engine="openpyxl") as writer:
        combined.to_excel(writer, sheet_name="Combined Data", index=False)

    print("\nCombined workbook created:", COMBINED_FILE)
    print("Total combined rows:", len(combined))
    print("Unique orders:", combined["order_id"].nunique())



# 16. Save duplicate records for checking

def export_duplicate_review():
    if DUPLICATE_REVIEW:
        review_df = pd.concat(DUPLICATE_REVIEW, ignore_index=True)
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        review_df.to_excel(DUPLICATE_REVIEW_FILE, index=False)
        print("Duplicate records saved for review:", DUPLICATE_REVIEW_FILE)
    else:
        print("No conflicting duplicate IDs to review.")



# 17. Run all cleaning steps

def main():
    data = load_data()
    if data is None:
        return


    # Clean each table's column names, text and duplicate rows.
    for table_name in data:
        data[table_name] = standardize_columns(data[table_name])
        data[table_name] = clean_text_values(data[table_name])


        # Standardize coupon codes.
        if table_name == "orders" and "coupon_code" in data[table_name].columns:
            data[table_name]["coupon_code"] = data[table_name]["coupon_code"].astype("string").str.strip().str.upper()
            print("Standardized coupon codes.")


        data[table_name] = remove_exact_duplicates(data[table_name], table_name)


    # Standardize categories and check them.
    data = standardize_categories(data)
    verify_categories(data)


    # Convert dates and numbers.
    data = convert_data_types(data)


    # Remove rows with missing important values.
    data = remove_missing_mandatory_values(data)


    # Remove duplicate primary keys.
    primary_keys = {
        "areas": "area_id",
        "restaurants": "restaurant_id",
        "delivery_partners": "partner_id",
        "customers": "customer_id",
        "orders": "order_id",
        "feedback": "feedback_id"
    }
    for table_name in primary_keys:
        key = primary_keys[table_name]
        data[table_name] = clean_primary_key(data[table_name], key, table_name)


    # Check relationships between tables.
    data = validate_relationships(data)


    # Check primary keys again.
    validate_primary_keys(data)


    # Save cleaned data.
    export_cleaned_data(data)


    # Combine all tables.
    combined = create_combined_data(data)


    # Save combined data.
    export_combined_data(combined)


    # Save duplicate records if any.
    export_duplicate_review()
    print("\n========== CLEANING COMPLETED ==========")



if __name__ == "__main__":
    main()
