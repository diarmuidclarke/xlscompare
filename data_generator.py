"""
Data generation module for creating realistic employee Excel files.
Contains all data tables and generation logic.
"""

import pandas as pd
import random


# MASSIVE name pools for maximum uniqueness - supports 20K+ unique combinations
FIRST_NAMES = [
    # Traditional American names
    "John", "Jane", "Michael", "Sarah", "David", "Emily", "Robert", "Jessica", 
    "William", "Ashley", "James", "Amanda", "Christopher", "Lisa", "Daniel", "Michelle",
    "Matthew", "Kimberly", "Anthony", "Donna", "Mark", "Carol", "Donald", "Ruth",
    "Steven", "Sharon", "Andrew", "Betty", "Joshua", "Helen", "Kevin", "Laura",
    "Brian", "Rebecca", "Edward", "Stephanie", "Ronald", "Rachel", "Timothy", "Carolyn",
    "Jason", "Janet", "Jeffrey", "Maria", "Ryan", "Catherine", "Jacob", "Frances",
    "Gary", "Christine", "Nicholas", "Samantha", "Eric", "Deborah", "Jonathan", "Virginia",
    "Larry", "Pamela", "Justin", "Joyce", "Scott", "Heather", "Brandon", "Diane",
    "Benjamin", "Julie", "Samuel", "Victoria", "Gregory", "Kelly", "Alexander", "Christina",
    "Patrick", "Joan", "Jack", "Evelyn", "Dennis", "Judith", "Jerry", "Megan",
    
    # Additional modern names
    "Tyler", "Nicole", "Aaron", "Cheryl", "Jose", "Andrea", "Henry", "Hannah",
    "Douglas", "Jacqueline", "Peter", "Martha", "Zachary", "Gloria", "Noah", "Sara",
    "Carl", "Janice", "Arthur", "Kathryn", "Wayne", "Louise", "Sean", "Annie",
    "Juan", "Grace", "Roy", "Theresa", "Eugene", "Marilyn", "Louis", "Jean",
    "Philip", "Abigail", "Bobby", "Julia", "Mason", "Judy", "Joe", "Beverly",
    "Austin", "Denise", "Keith", "Madison", "Albert", "Frances", "Fred", "Amber",
    "Francis", "Marie", "Ralph", "Brittany", "Mason", "Rose", "Roger", "Diana",
    "Harold", "Alexis", "Jordan", "Lori", "Jesse", "Alice", "Arthur", "Emma",
    "Terry", "Jean", "Sean", "Cheryl", "Harold", "Mildred", "Johnny", "Katherine",
    "Victor", "Frances", "Wayne", "Amanda", "Louis", "Stephanie", "Ralph", "Carolyn",
    
    # International names
    "Carlos", "Ana", "Fernando", "Carmen", "Luis", "Elena", "Miguel", "Isabel",
    "Pedro", "Claudia", "Ramon", "Patricia", "Jorge", "Lucia", "Diego", "Adriana",
    "Roberto", "Alejandra", "Francisco", "Monica", "Antonio", "Veronica", "Manuel", "Silvia",
    "Raul", "Gabriela", "Javier", "Beatriz", "Ricardo", "Natalia", "Eduardo", "Carolina",
    "Marco", "Valeria", "Sergio", "Cristina", "Pablo", "Daniela", "Andres", "Mariana",
    
    # Additional variety
    "Connor", "Maya", "Liam", "Zoe", "Ethan", "Chloe", "Owen", "Lily",
    "Lucas", "Sophia", "Hunter", "Olivia", "Caleb", "Ava", "Mason", "Mia",
    "Logan", "Isabella", "Jackson", "Riley", "Aiden", "Aria", "Jacob", "Layla",
    "Alexander", "Grace", "Elijah", "Harper", "Oliver", "Scarlett", "Luke", "Victoria",
    "Carter", "Madison", "Jayden", "Luna", "Sebastian", "Penelope", "Gabriel", "Eleanor",
    "Isaac", "Nora", "Julian", "Hazel", "Levi", "Camila", "Mateo", "Gianna",
    
    # Even more variety for overkill
    "Adrian", "Aubrey", "Blake", "Brooke", "Colin", "Destiny", "Dexter", "Faith",
    "Felix", "Fiona", "Graham", "Iris", "Hugo", "Jasmine", "Ivan", "Kiara",
    "Kai", "Leah", "Leon", "Naomi", "Miles", "Paige", "Nash", "Quinn",
    "Oscar", "Ruby", "Pierce", "Sage", "Quincy", "Tessa", "Reed", "Uma",
    "Shane", "Violet", "Tristan", "Wendy", "Vaughn", "Xara", "Wade", "Yara",
    "Xavier", "Zara", "York", "Bella", "Zane", "Clara", "Alec", "Delia"
]

LAST_NAMES = [
    # Common American surnames
    "Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis",
    "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez", "Wilson", "Anderson", "Thomas",
    "Taylor", "Moore", "Jackson", "Martin", "Lee", "Perez", "Thompson", "White",
    "Harris", "Sanchez", "Clark", "Ramirez", "Lewis", "Robinson", "Walker", "Young",
    "Allen", "King", "Wright", "Scott", "Torres", "Nguyen", "Hill", "Flores",
    "Green", "Adams", "Nelson", "Baker", "Hall", "Rivera", "Campbell", "Mitchell",
    "Carter", "Roberts", "Gomez", "Phillips", "Evans", "Turner", "Diaz", "Parker",
    "Cruz", "Edwards", "Collins", "Reyes", "Stewart", "Morris", "Morales", "Murphy",
    "Cook", "Rogers", "Gutierrez", "Ortiz", "Morgan", "Cooper", "Peterson", "Bailey",
    "Reed", "Kelly", "Howard", "Ramos", "Kim", "Cox", "Ward", "Richardson",
    "Watson", "Brooks", "Chavez", "Wood", "James", "Bennett", "Gray", "Mendoza",
    "Ruiz", "Hughes", "Price", "Alvarez", "Castillo", "Sanders", "Patel", "Myers",
    
    # Additional surnames for variety
    "Long", "Foster", "Ross", "Jenkins", "Perry", "Powell", "Sullivan", "Russell",
    "Ortega", "Lowe", "Reid", "Burke", "Lawson", "Fields", "Schmidt", "Carr",
    "Vasquez", "Castaneda", "Wheeler", "Chapman", "Oliver", "Montgomery", "Richards", "Williamson",
    "Johnston", "Banks", "Meyer", "Bishop", "McCoy", "Howell", "Alvarez", "Morrison",
    "Hansen", "Fernandez", "Garza", "Harvey", "Little", "Burton", "Stanley", "Nguyen",
    "George", "Jacobs", "Reid", "Kim", "Fuller", "Lynch", "Dean", "Gilbert",
    "Garrett", "Romero", "Welch", "Larson", "Frazier", "Burke", "Hanson", "Day",
    "Mendez", "Moreno", "Bowman", "Medina", "Fowler", "Brewer", "Hoffman", "Carlson",
    "Silva", "Pearson", "Holland", "Douglas", "Fleming", "Jensen", "Vargas", "Byrd",
    "Davidson", "Hopkins", "May", "Terry", "Herrera", "Wade", "Soto", "Walters",
    
    # International surnames
    "O'Brien", "MacDonald", "Stewart", "Campbell", "MacLeod", "Morrison", "Ferguson", "Fraser",
    "Brennan", "Murphy", "Kelly", "Sullivan", "Walsh", "Ryan", "Connor", "Fitzgerald",
    "Patel", "Shah", "Gupta", "Singh", "Kumar", "Sharma", "Verma", "Agarwal",
    "Chen", "Wang", "Li", "Zhang", "Liu", "Yang", "Huang", "Zhao",
    "Kowalski", "Nowak", "Wojcik", "Kowalczyk", "Kaminski", "Lewandowski", "Zielinski", "Szymanski",
    "Muller", "Schmidt", "Schneider", "Fischer", "Weber", "Meyer", "Wagner", "Becker",
    "Rossi", "Russo", "Ferrari", "Esposito", "Bianchi", "Romano", "Colombo", "Ricci",
    
    # More variety for maximum uniqueness
    "Abbott", "Ballard", "Caldwell", "Dickson", "Ellison", "Franklin", "Garrison", "Hampton",
    "Ingram", "Justice", "Kingston", "Lancaster", "Maxwell", "Newton", "Osborne", "Preston",
    "Quinlan", "Randolph", "Singleton", "Thornton", "Underwood", "Vincent", "Whitman", "Yates",
    "Zimmerman", "Ashford", "Bradford", "Crawford", "Donovan", "Emerson", "Fitzgerald", "Goodwin",
    "Harrison", "Ironwood", "Jameson", "Kendrick", "Langston", "Middleton", "Norwood", "Oakley"
]

BUSINESS_TITLES = [
    "Software Engineer", "Senior Developer", "Project Manager", "Business Analyst", 
    "Data Scientist", "Marketing Specialist", "Sales Representative", 
    "HR Coordinator", "Financial Analyst", "Operations Manager",
    "QA Engineer", "Product Manager", "UX Designer", "DevOps Engineer",
    "Account Manager", "Customer Success Manager"
]

# File variant A data
DATA_VARIANT_A = {
    "cost_centers": ["HR-001", "IT-002", "FIN-003", "OPS-004", "MKT-005", "SLS-006", "LEG-007"],
    "cost_center_names": ["Human Resources", "Information Technology", "Finance", "Operations", 
                         "Marketing", "Sales", "Legal"],
    "companies": ["TechCorp Inc", "Global Solutions Ltd", "Innovation Systems", "DataFlow Corp", "Alpha Tech"],
    "locations": ["New York", "London", "Tokyo", "San Francisco", "Berlin", "Sydney", 
                 "Toronto", "Singapore", "Dubai", "Amsterdam", "Boston", "Seattle"],
    "countries": ["USA", "UK", "Japan", "Germany", "Australia", "Canada", "UAE", "Netherlands"]
}

# File variant B data
DATA_VARIANT_B = {
    "cost_centers": ["HR-001", "IT-002", "FIN-003", "OPS-004", "MKT-005", "SLS-006", "LEG-007", "R&D-008"],
    "cost_center_names": ["Human Resources", "Information Technology", "Finance", "Operations", 
                         "Marketing", "Sales", "Legal", "Research & Development"],
    "companies": ["TechCorp Inc", "Global Solutions Ltd", "Innovation Systems", "DataFlow Corp", "Beta Systems"],
    "locations": ["New York", "London", "Tokyo", "San Francisco", "Berlin", "Sydney", 
                 "Toronto", "Singapore", "Dubai", "Amsterdam", "Miami", "Austin"],
    "countries": ["USA", "UK", "Japan", "Germany", "Australia", "Canada", "UAE", "Netherlands"]
}


def get_country_for_location(location):
    """Map location to appropriate country."""
    location_country_map = {
        "New York": "USA", "San Francisco": "USA", "Boston": "USA", "Seattle": "USA", 
        "Miami": "USA", "Austin": "USA",
        "Toronto": "Canada",
        "London": "UK",
        "Tokyo": "Japan",
        "Berlin": "Germany",
        "Sydney": "Australia",
        "Singapore": "Singapore",
        "Dubai": "UAE",
        "Amsterdam": "Netherlands"
    }
    return location_country_map.get(location, "Netherlands")


def generate_fake_employee_data(num_rows=1000, file_variant="A"):
    """Generate fake employee data with realistic patterns."""
    
    # Get variant-specific data
    variant_data = DATA_VARIANT_A if file_variant == "A" else DATA_VARIANT_B
    
    # Generate data
    data = []
    used_employee_ids = set()
    
    for _ in range(num_rows):
        # Generate unique Employee ID
        while True:
            emp_id = f"EMP{random.randint(10000, 99999)}"
            if emp_id not in used_employee_ids:
                used_employee_ids.add(emp_id)
                break
        
        # Generate Manager ID (some employees don't have managers)
        manager_id = f"EMP{random.randint(10000, 99999)}" if random.random() > 0.1 else ""
        
        # Select location and map to country
        location = random.choice(variant_data["locations"])
        country = get_country_for_location(location)
        
        # Select cost center
        cc_idx = random.choice(range(len(variant_data["cost_centers"])))
        cost_center_id = variant_data["cost_centers"][cc_idx]
        cost_center_name = variant_data["cost_center_names"][cc_idx]
        
        row = {
            "Full Legal Name": f"{random.choice(FIRST_NAMES)} {random.choice(LAST_NAMES)}",
            "Employee ID": emp_id,
            "Manager ID": manager_id,
            "Business Title": random.choice(BUSINESS_TITLES),
            "Cost Center - ID": cost_center_id,
            "Cost Center": cost_center_name,
            "Company": random.choice(variant_data["companies"]),
            "Location": location,
            "Country": country,
            "Worker-Active": random.choices(["Active", "Inactive"], weights=[95, 5])[0]
        }
        data.append(row)
    
    return pd.DataFrame(data)


def generate_excel_file(filename="generated_employee_data.xlsx", num_rows=1000, file_variant="A"):
    """Generate an Excel file with fake employee data."""
    print(f"Generating {num_rows} rows of fake employee data (variant {file_variant})...")
    
    df = generate_fake_employee_data(num_rows, file_variant)
    
    # Save to Excel
    df.to_excel(filename, index=False)
    print(f"✓ Generated Excel file: {filename}")
    print(f"  - {len(df)} rows")
    print(f"  - {len(df.columns)} columns: {list(df.columns)}")
    
    # Show some statistics about uniqueness
    print(f"\nColumn uniqueness analysis:")
    for column in df.columns:
        unique_count = df[column].nunique()
        total_count = len(df)
        uniqueness = unique_count / total_count
        print(f"  {column:25} | {unique_count:4}/{total_count} unique ({uniqueness:.1%})")