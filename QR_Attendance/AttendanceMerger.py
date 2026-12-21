"""
Attendance Counter
Čita brojeve indeksa iz datumske datoteke i ažurira kolonu Prisutnost u glavnoj Prisutnost.xlsx datoteci
"""

import openpyxl
from openpyxl import Workbook
import os
import sys
from datetime import datetime
import glob

def find_excel_files():
    """
    Pronalazi Prisutnost.xlsx i sve datumske Excel datoteke
    
    Returns:
        tuple: (putanja_do_prisutnost_xlsx, lista_datumskih_datoteka)
    """
    
    # Pronađi Prisutnost.xlsx
    prisutnost_file = None
    if os.path.exists("Prisutnost.xlsx"):
        prisutnost_file = "Prisutnost.xlsx"
    
    # Pronađi datumske datoteke (format: Mmm-DD-YYYY.xlsx)
    date_files = []
    for file in glob.glob("*.xlsx"):
        if file != "Prisutnost.xlsx" and not file.endswith("_converted.xlsx"):
            # Jednostavna provera da li je datumski format
            parts = file.replace(".xlsx", "").split("-")
            if len(parts) == 3:
                try:
                    # Pokušaj parsiranje datuma
                    datetime.strptime(file.replace(".xlsx", ""), "%b-%d-%Y")
                    date_files.append(file)
                except ValueError:
                    continue
    
    return prisutnost_file, date_files

def read_index_numbers_from_date_file(file_path):
    """
    Čita brojeve indeksa iz datumske Excel datoteke (tab-separated ili pravi Excel format)
    
    Args:
        file_path (str): Putanja do datumske Excel datoteke
        
    Returns:
        list: Lista brojeva indeksa
    """
    
    # Prvo pokušaj da čitaš kao tab-separated datoteku
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()
            
        if not lines:
            print(f"⚠️  Datoteka {file_path} je prazna")
            return []
            
        # Pronađi kolonu "Broj Indeksa" u header redu
        header = lines[0].strip().split('\t')
        index_col = None
        
        for i, column_name in enumerate(header):
            if "Broj Indeksa" in str(column_name):
                index_col = i
                break
        
        if index_col is None:
            print(f"⚠️  Kolona 'Broj Indeksa' nije pronađena u {file_path}")
            return []
        
        # Čitaj brojeve indeksa iz svih redova (preskačemo header)
        index_numbers = []
        for line in lines[1:]:  # Preskačemo prvi red (header)
            data = line.strip().split('\t')
            if len(data) > index_col and data[index_col]:
                index_numbers.append(str(data[index_col]).strip())
        
        print(f"📄 Čitam kao tab-separated datoteku")
        return index_numbers
        
    except UnicodeDecodeError:
        # Ako nije tab-separated, pokušaj kao pravi Excel fajl
        pass
    except Exception as e:
        print(f"⚠️  Nije tab-separated format, pokušavam kao Excel...")
    
    # Pokušaj da čitaš kao pravi Excel fajl
    try:
        workbook = openpyxl.load_workbook(file_path)
        worksheet = workbook.active
        
        # Pronađi kolonu "Broj Indeksa"
        index_col = None
        for col in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=1, column=col).value
            if cell_value and "Broj Indeksa" in str(cell_value):
                index_col = col
                break
        
        if index_col is None:
            print(f"⚠️  Kolona 'Broj Indeksa' nije pronađena u {file_path}")
            workbook.close()
            return []
        
        # Čitaj sve brojeve indeksa (preskačemo header)
        index_numbers = []
        for row in range(2, worksheet.max_row + 1):
            cell_value = worksheet.cell(row=row, column=index_col).value
            if cell_value:
                index_numbers.append(str(cell_value).strip())
        
        workbook.close()
        print(f"📊 Čitam kao Excel datoteku")
        return index_numbers
        
    except Exception as e:
        print(f"❌ Greška pri čitanju {file_path}: {str(e)}")
        return []

def update_attendance_file(prisutnost_file, index_numbers, source_file):
    """
    Ažurira kolonu Prisutnost u glavnoj datoteci
    
    Args:
        prisutnost_file (str): Putanja do Prisutnost.xlsx
        index_numbers (list): Lista brojeva indeksa za ažuriranje
        source_file (str): Ime source datoteke (za log)
        
    Returns:
        int: Broj ažuriranih zapisa
    """
    
    try:
        # Učitaj Prisutnost.xlsx
        workbook = openpyxl.load_workbook(prisutnost_file)
        worksheet = workbook.active
        
        # Pronađi kolone "Broj Indeksa" i "Prisutnost"
        index_col = None
        attendance_col = None
        
        for col in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=1, column=col).value
            if cell_value:
                if "Broj Indeksa" in str(cell_value):
                    index_col = col
                elif "Prisutnost" in str(cell_value):
                    attendance_col = col
        
        # Ako kolona Prisutnost ne postoji, kreiraj je
        if attendance_col is None:
            attendance_col = worksheet.max_column + 1
            worksheet.cell(row=1, column=attendance_col, value="Prisutnost")
            # Formatiranje header-a
            header_cell = worksheet.cell(row=1, column=attendance_col)
            header_cell.font = openpyxl.styles.Font(bold=True)
            header_cell.alignment = openpyxl.styles.Alignment(horizontal='center')
            print("📋 Kreirana nova kolona 'Prisutnost'")
        
        if index_col is None:
            print("❌ Kolona 'Broj Indeksa' nije pronađena u Prisutnost.xlsx")
            workbook.close()
            return 0
        
        # Kreiraj rečnik postojećih brojeva indeksa sa njihovim redovima
        existing_indexes = {}
        for row in range(2, worksheet.max_row + 1):
            cell_value = worksheet.cell(row=row, column=index_col).value
            if cell_value:
                existing_indexes[str(cell_value).strip()] = row
        
        updated_count = 0
        
        # Ažuriraj prisutnost za svaki broj indeksa
        for index_num in index_numbers:
            if index_num in existing_indexes:
                row = existing_indexes[index_num]
                current_value = worksheet.cell(row=row, column=attendance_col).value
                
                # Ako je ćelija prazna ili nije broj, postavi na 0
                if current_value is None or not isinstance(current_value, (int, float)):
                    current_value = 0
                
                # Povećaj za 1
                new_value = current_value + 1
                worksheet.cell(row=row, column=attendance_col, value=new_value)
                updated_count += 1
                
                print(f"✅ {index_num}: {current_value} → {new_value}")
            else:
                print(f"⚠️  Broj indeksa {index_num} nije pronađen u glavnoj datoteci")
        
        # Sačuvaj izmene
        workbook.save(prisutnost_file)
        workbook.close()
        
        print(f"\n📊 Ažurirano {updated_count} zapisa iz datoteke {source_file}")
        return updated_count
        
    except Exception as e:
        print(f"❌ Greška pri ažuriranju: {str(e)}")
        return 0

def create_sample_prisutnost_file():
    """
    Kreira primer Prisutnost.xlsx datoteke ako ne postoji
    """
    
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Prisutnost"
    
    # Header
    headers = ["Ime i Prezime", "Broj Indeksa", "Smer", "Godina", "Prisutnost"]
    for col, header in enumerate(headers, 1):
        cell = worksheet.cell(row=1, column=col, value=header)
        cell.font = openpyxl.styles.Font(bold=True)
        cell.alignment = openpyxl.styles.Alignment(horizontal='center')
    
    # Primer podataka
    sample_data = [
        ["Marko Petrović", "405/2022", "IT", "2", 0],
        ["Ana Jovanović", "26/2021", "RSI", "3", 0],
        ["Stefan Nikolić", "34/2020", "EE", "4", 0],
        ["Milica Stojanović", "112/2023", "MEH", "1", 0],
        ["Nikola Milić", "278/2022", "IT", "2", 0]
    ]
    
    for row, data in enumerate(sample_data, 2):
        for col, value in enumerate(data, 1):
            worksheet.cell(row=row, column=col, value=value)
    
    # Automatski podesi širinu kolona
    for column_cells in worksheet.columns:
        length = max(len(str(cell.value or "")) for cell in column_cells)
        worksheet.column_dimensions[column_cells[0].column_letter].width = min(length + 2, 50)
    
    workbook.save("Prisutnost.xlsx")
    print("📋 Kreirana nova Prisutnost.xlsx datoteka sa primer podacima")

def process_single_file(date_file, prisutnost_file):
    """
    Procesuira jednu datumsku datoteku
    
    Args:
        date_file (str): Ime datumske datoteke
        prisutnost_file (str): Putanja do Prisutnost.xlsx
        
    Returns:
        int: Broj ažuriranih zapisa
    """
    
    print(f"\n🔄 Procesuiram: {date_file}")
    
    # Čitaj brojeve indeksa iz datumske datoteke
    index_numbers = read_index_numbers_from_date_file(date_file)
    
    if not index_numbers:
        print(f"⚠️  Nisu pronađeni brojevi indeksa u {date_file}")
        return 0
    
    print(f"📋 Pronađeno {len(index_numbers)} brojeva indeksa")
    
    # Ažuriraj glavnu datoteku
    return update_attendance_file(prisutnost_file, index_numbers, date_file)

def main():
    """Glavna funkcija programa"""
    
    print("=" * 70)
    print("📊 ATTENDANCE COUNTER")
    print("Ažurira prisutnost na osnovu brojeva indeksa iz datumskih datoteka")
    print("=" * 70)
    
    # Pronađi Excel datoteke
    prisutnost_file, date_files = find_excel_files()
    
    # Proveri da li postoji Prisutnost.xlsx
    if not prisutnost_file:
        print("⚠️  Prisutnost.xlsx nije pronađena.")
        create_new = input("Da li želite da kreiram novu? (y/n): ").strip().lower()
        if create_new == 'y':
            create_sample_prisutnost_file()
            prisutnost_file = "Prisutnost.xlsx"
        else:
            print("❌ Program ne može da nastavi bez Prisutnost.xlsx")
            return
    
    # Proveri da li postoje datumske datoteke
    if not date_files:
        print("⚠️  Nisu pronađene datumske Excel datoteke (format: Mmm-DD-YYYY.xlsx)")
        return
    
    print(f"\n📁 Pronađene datoteke:")
    print(f"   📊 Glavna: {prisutnost_file}")
    print(f"   📅 Datumske ({len(date_files)}):")
    for file in sorted(date_files):
        print(f"      - {file}")
    
    # Interaktivni mód
    if len(sys.argv) == 1:
        print(f"\nOdaberite opciju:")
        print("1. Procesuiraj sve datumske datoteke")
        print("2. Procesuiraj specifičnu datoteku")
        print("3. Izađi")
        
        choice = input("\nUnesite broj opcije (1-3): ").strip()
        
        if choice == "1":
            total_updated = 0
            for date_file in sorted(date_files):
                total_updated += process_single_file(date_file, prisutnost_file)
            
            print(f"\n🎉 ZAVRŠENO! Ukupno ažurirano {total_updated} zapisa.")
            
        elif choice == "2":
            print("\nDostupne datoteke:")
            for i, file in enumerate(sorted(date_files), 1):
                print(f"{i}. {file}")
            
            try:
                file_choice = int(input("\nUnesite broj datoteke: ")) - 1
                if 0 <= file_choice < len(date_files):
                    selected_file = sorted(date_files)[file_choice]
                    updated = process_single_file(selected_file, prisutnost_file)
                    print(f"\n🎉 ZAVRŠENO! Ažurirano {updated} zapisa.")
                else:
                    print("❌ Nevalidan izbor!")
            except ValueError:
                print("❌ Molim unesite validan broj!")
                
        elif choice == "3":
            print("👋 Doviđenja!")
            return
        else:
            print("❌ Nevalidna opcija!")
    
    # Command line mód
    else:
        if len(sys.argv) == 2:
            date_file = sys.argv[1]
            if date_file in date_files:
                updated = process_single_file(date_file, prisutnost_file)
                print(f"\n🎉 ZAVRŠENO! Ažurirano {updated} zapisa.")
            else:
                print(f"❌ Datoteka {date_file} nije pronađena!")

if __name__ == "__main__":
    main()