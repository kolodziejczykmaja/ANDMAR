"""
Program do automatycznej aktualizacji cen sztachet
na podstawie ich parametrów: szerokość, długość, kolor, wykończenie
"""

import pandas as pd
import numpy as np
import re

# Konfiguracja
CSV_INPUT = '/Users/majakolodziejczyk/Documents/ANDMAR/produkty.csv'
XLSX_CENY = '/Users/majakolodziejczyk/Documents/ANDMAR/nowe_ceny.xlsx'
CSV_OUTPUT = '/Users/majakolodziejczyk/Documents/ANDMAR/zaktualizowane_produkty.csv'

def wczytaj_tabele_cen(xlsx_path):
    """
    Wczytuje i parsuje plik Excel z cenami do slownika.
    Struktura: {szerokość: {długość: {kolor: {frez: cena}}}}
    """
    df = pd.read_excel(xlsx_path)
    
    ceny = {}
    
    # Definicje bloków cenowych
    # PODSTAWOWE (wiersze 6-21) - dane liczbowe zaczynają się od wiersza 6
    # FREZOWANE (wiersze 31-46) - od 50 cm do 200 cm
    bloki = [
        {'nazwa': 'PODSTAWOWE', 'start_row': 6, 'end_row': 21},
        {'nazwa': 'FREZOWANE', 'start_row': 31, 'end_row': 46}
    ]
    
    # Mapowanie kolumn do szerokości i kolorów
    # Długości są zawsze w kolumnie z danym blokiem (1, 8, 15, 22)
    # Ceny w kolejnych kolumnach (dla 8cm: 2-6, dla 9cm: 9-13, itd.)
    
    szerokosc_kolumny = {
        '8 cm': {'col_z_dlugoscia': 1, 'poczatek_cen': 2, 'kolory': ['brak', 'mal. 2-10', 'mal. Antracyt', 'mal. Biały/ziel', 'mal. Dąb']},
        '9 cm': {'col_z_dlugoscia': 8, 'poczatek_cen': 9, 'kolory': ['brak', 'mal. 2-10', 'mal. Antracyt', 'mal. Biały/ziel', 'mal. Dąb']},
        '10 cm': {'col_z_dlugoscia': 15, 'poczatek_cen': 16, 'kolory': ['brak', 'mal. 2-10', 'mal. Antracyt', 'mal. Biały/ziel', 'mal. Dąb']},
        '12 cm': {'col_z_dlugoscia': 22, 'poczatek_cen': 23, 'kolory': ['brak', 'mal. 2-10', 'mal. Antracyt', 'mal. Biały/ziel', 'mal. Dąb']}
    }
    
    for blok in bloki:
        frez_typ = 'brak frezu' if blok['nazwa'] == 'PODSTAWOWE' else 'z frezem'
        
        for szer, info in szerokosc_kolumny.items():
            if szer not in ceny:
                ceny[szer] = {}
            
            # Iteruj po wierszach z długościami
            for row_idx in range(blok['start_row'], blok['end_row'] + 1):
                # Długość jest w kolumnie specyficznej dla szerokości
                dlugosc_str = df.iloc[row_idx, info['col_z_dlugoscia']] #odczytuje daną komórkę
                if pd.isna(dlugosc_str): #true jesli jest pusta
                    continue #jeśli komórka jest pusta, przerywa obecną iterację pętli
                
                dlugosc = str(dlugosc_str).strip()
                
                if dlugosc not in ceny[szer]:
                    ceny[szer][dlugosc] = {}
                
                # Pobierz ceny dla każdego koloru
                for i, kolor in enumerate(info['kolory']):
                    col_idx = info['poczatek_cen'] + i
                    cena = df.iloc[row_idx, col_idx]
                    
                    if pd.notna(cena): #true jesli cena nie jest pusta
                        if kolor not in ceny[szer][dlugosc]:
                            ceny[szer][dlugosc][kolor] = {}
                        
                        ceny[szer][dlugosc][kolor][frez_typ] = float(cena)
    return ceny


def normalizuj_kolor(kolor_produktu):
    
    kolor = str(kolor_produktu).strip().lower()
    
    mapowanie = {
        'brak': 'brak',
        'antracyt': 'mal. Antracyt',
        'biały': 'mal. Biały/ziel',
        'zielony': 'mal. Biały/ziel',
        'dąb': 'mal. Dąb',
        'palisander': 'mal. 2-10',
        'teak': 'mal. 2-10',
        'mahoń': 'mal. 2-10',
        'sosna': 'mal. 2-10',
        'kasztan': 'mal. 2-10',
        'heban': 'mal. 2-10',
        'pinia': 'mal. 2-10',
        'oliwka': 'mal. 2-10'
    }
    
    for key, value in mapowanie.items():
        if key in kolor:
            return value

    return None


def normalizuj_frez(wykończenie):
    
    wykończenie = str(wykończenie).lower()
    
    if 'nr 0' in wykończenie or 'brak frezu' in wykończenie:
        return 'brak frezu'
    else:
        return 'z frezem'


def pobierz_szerokosc_z_nazwy(nazwa):

    match = re.search(r'(\d+)\s*cm\s*x', nazwa)
    if match:
        return match.group(1) + ' cm'
    return None


def znajdz_cene(ceny, szerokosc, dlugosc, kolor, frez):
    """
    Znajduje cenę w słowniku cen na podstawie parametrów.
    """
    try:
        if szerokosc not in ceny:
            return None
        
        dlugosc_key = str(dlugosc) + ' cm' if not str(dlugosc).endswith('cm') else str(dlugosc)
        
        if dlugosc_key not in ceny[szerokosc]:
            return None
        
        if kolor not in ceny[szerokosc][dlugosc_key]:
            return None
        
        if frez not in ceny[szerokosc][dlugosc_key][kolor]:
            return None
        
        return ceny[szerokosc][dlugosc_key][kolor][frez]
    except:
        return None


def aktualizuj_ceny_sztachet():
    
    # Wczytaj tabele cen
    ceny = wczytaj_tabele_cen(XLSX_CENY)
    
    # Wczytaj CSV z produktami
    df = pd.read_csv(CSV_INPUT)
    
    # Filtruj tylko sztachety od ID 6183
    mask = (df['ID'] >= 6183) & (df['Nazwa'].str.contains('sztacheta', case=False, na=False)) #ignoruj wielkość liter
    sztachety = df[mask]
    
    # Aktualizuj ceny
    zaktualizowane = 0
    bez_ceny = 0
    bledy = []
    
    for idx in sztachety.index:
        # Pobierz parametry produktu (wartosc wiersza, kolumna)
        nazwa = df.at[idx, 'Nazwa']
        
        # Szerokość z nazwy
        szerokosc = pobierz_szerokosc_z_nazwy(nazwa)
        
        # Długość z atrybutu
        dlugosc = df.at[idx, 'Wartości atrybutu 1']
        if pd.notna(dlugosc): #true jesli dlugosc nie pusta
            dlugosc = str(dlugosc).strip()
        
        # Kolor z atrybutu
        kolor_surowy = df.at[idx, 'Wartości atrybutu 2']
        kolor = normalizuj_kolor(kolor_surowy)
        
        # Wykończenie (frez) z atrybutu
        wykończenie = df.at[idx, 'Wartości atrybutu 3']
        frez = normalizuj_frez(wykończenie)
        
        # Znajdź cenę
        nowa_cena = znajdz_cene(ceny, szerokosc, dlugosc, kolor, frez)
        
        if nowa_cena is not None:
            # Zapisz cenę jako string z przecinkiem (format polski)
            df.at[idx, 'Cena'] = f"{nowa_cena:.2f}".replace('.', ',')
            zaktualizowane += 1
        else:
            bez_ceny += 1
            bledy.append({
                'ID': df.at[idx, 'ID'],
                'Nazwa': nazwa,
                'Szerokość': szerokosc,
                'Długość': dlugosc,
                'Kolor': kolor_surowy,
                'Frez': frez
            })
        
    # Wyświetl produkty bez ceny
    if bez_ceny > 0 and len(bledy) <= 20:
        print("\n   Produkty bez ceny:")
        for b in bledy[:10]:
            print(f"     - ID {b['ID']}: {b['Nazwa'][:50]}")
            print(f"       Szer: {b['Szerokość']}, Dł: {b['Długość']}, Kolor: {b['Kolor']}, Frez: {b['Frez']}")
    
    # Zapisz zaktualizowany plik
    df.to_csv(CSV_OUTPUT, index=False)
    
    # Statystyki
    print(f"Produktów przetworzonych:  {len(sztachety)}")
    print(f"Cen zaktualizowanych:      {zaktualizowane}")
    print(f"Produktów bez ceny:        {bez_ceny}")
    
    return df

if __name__ == '__main__':
    df_wynik = aktualizuj_ceny_sztachet()
