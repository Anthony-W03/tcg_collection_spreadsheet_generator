#!/usr/bin/env python3
"""Pokemon TCG Collection Tracker - Uses TCGdex API to create Excel spreadsheets"""

import requests
import pandas as pd
import os
import urllib.request
import time
from typing import List, Dict, Any, Optional
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation


class PokemonCollectionTracker:
    def __init__(self, language: str = "en"):
        self.base_url = f"https://api.tcgdex.net/v2/{language}"
        self.language = language
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Pokemon Collection Tracker 1.0'
        })
        self.image_quality = "high"
        self.image_extension = "webp"
    
    def fetch_cards_by_dex_ids(self, dex_ids: List[int]) -> List[Dict[str, Any]]:
        all_cards = []
        for dex_id in dex_ids:
            print(f"Fetching cards for Pokedex ID {dex_id}...")
            response = self.session.get(f"{self.base_url}/cards", params={"dexId": f"eq:{dex_id}"})
            if response.status_code == 200:
                cards = response.json()
                print(f"Found {len(cards)} cards for Pokedex ID {dex_id}")
                all_cards.extend(cards)
                time.sleep(0.1)
            else:
                print(f"Error fetching cards for Pokedex ID {dex_id}: {response.status_code}")
        return all_cards
    
    def get_card_details(self, card_id: str) -> Optional[Dict[str, Any]]:
        response = self.session.get(f"{self.base_url}/cards/{card_id}")
        if response.status_code == 200:
            return response.json()
        else:
            print(f"Error fetching details for card {card_id}: {response.status_code}")
            return None

    def create_excel_spreadsheet(self, card_data: List[Dict[str, Any]], filename: str) -> None:
        if not card_data:
            print("No card data to create spreadsheet")
            return

        df = pd.DataFrame(card_data)
        df = df.sort_values(['Series', 'Release_Date', 'Card_Number'], na_position='last')

        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Card Collection', index=False)
            workbook = writer.book
            worksheet = writer.sheets['Card Collection']

            header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True)
            center_alignment = Alignment(horizontal='center', vertical='center')

            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_alignment

            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width

            self._add_data_validation(worksheet, len(df))
            worksheet.freeze_panes = 'A2'

        print(f"Excel spreadsheet created: {filename}")

    def _add_data_validation(self, worksheet, num_rows: int) -> None:
        headers = [cell.value for cell in worksheet[1]]
        try:
            owned_col = chr(65 + headers.index('Owned'))
            condition_col = chr(65 + headers.index('Condition'))

            owned_validation = DataValidation(type="list", formula1='"Yes,No"')
            worksheet.add_data_validation(owned_validation)
            owned_validation.add(f'{owned_col}2:{owned_col}{num_rows+1}')

            condition_validation = DataValidation(
                type="list",
                formula1='"Mint,Near Mint,Excellent,Good,Light Play,Moderate Play,Heavy Play,Damaged"'
            )
            worksheet.add_data_validation(condition_validation)
            condition_validation.add(f'{condition_col}2:{condition_col}{num_rows+1}')

        except (ValueError, IndexError) as e:
            print(f"Could not add data validation: {e}")

    def create_collection_tracker(self, pokemon_names: List[str], output_filename: str,
                                dex_ids: Optional[List[int]] = None) -> List[Dict[str, Any]]:
        print(f"Creating collection tracker for: {' → '.join(pokemon_names)}")

        if dex_ids:
            cards = self.fetch_cards_by_dex_ids(dex_ids)
        else:
            # Search by names if no dex IDs provided
            all_cards = []
            for pokemon in pokemon_names:
                print(f"Fetching cards for {pokemon}...")
                response = self.session.get(f"{self.base_url}/cards", params={"name": f"eq:{pokemon}"})
                if response.status_code == 200:
                    cards = response.json()
                    print(f"Found {len(cards)} cards for {pokemon}")
                    all_cards.extend(cards)
                    time.sleep(0.1)
                else:
                    print(f"Error fetching cards for {pokemon}: {response.status_code}")
            cards = all_cards

        if not cards:
            print("No cards found!")
            return []

        print(f"Found {len(cards)} total cards")
        
        # Process card data directly here
        processed_cards = []
        for i, card in enumerate(cards):
            print(f"Processing card {i+1}/{len(cards)}: {card.get('name', 'Unknown')}")
            full_card = self.get_card_details(card['id'])
            if not full_card:
                continue
            
            set_info = full_card.get('set', {})
            serie_info = set_info.get('serie', {}) if isinstance(set_info.get('serie'), dict) else {}
            legal_info = full_card.get('legal', {})
            variants_info = full_card.get('variants', {})
            
            # Debug: Show variants structure
            if variants_info:
                print(f"  Variants data structure: {variants_info}")
                print(f"  Variants type: {type(variants_info)}")
                print(f"  Variants keys: {list(variants_info.keys()) if isinstance(variants_info, dict) else 'Not a dict'}")

            # Base card data
            base_card_data = {
                'Image_URL': f"{full_card.get('image', '')}/{self.image_quality}.{self.image_extension}",
                'Pokemon_Name': full_card.get('name', ''),
                'Card_ID': full_card.get('id', ''),
                'Set_Name': set_info.get('name', ''),
                'Set_ID': set_info.get('id', ''),
                'Card_Number': full_card.get('localId', ''),
                'Rarity': full_card.get('rarity', ''),
                'HP': full_card.get('hp', ''),
                'Stage': full_card.get('stage', ''),
                'Types': ', '.join(full_card.get('types', [])),
                'Illustrator': full_card.get('illustrator', ''),
                'Release_Date': set_info.get('releaseDate', ''),
                'Series': serie_info.get('serie', {}).get('name', ''),
                'Legal_Standard': legal_info.get('standard', False),
                'Legal_Expanded': legal_info.get('expanded', False),
                'Evolves_From': full_card.get('evolveFrom', ''),
                'Description': full_card.get('description', ''),
                'Owned': False,
                'Condition': '',
                'Price_Paid': '',
                'Notes': ''
            }
            
            # Add base card
            processed_cards.append(base_card_data)
            
            # Debug: Show variants structure
            if variants_info:
                print(f"  Variants found but not processing: {list(variants_info.keys())}")
            else:
                print(f"  No variants found for {full_card.get('name', 'Unknown')}")
            
            time.sleep(0.1)
        
        print(f"Successfully processed {len(processed_cards)} cards")

        if not output_filename.endswith('.xlsx'):
            output_filename += '.xlsx'

        self.create_excel_spreadsheet(processed_cards, output_filename)
        return processed_cards


def main():
    import argparse
    parser = argparse.ArgumentParser(description='Create Pokemon TCG collection tracker')
    parser.add_argument('pokemon_names', help='Comma-separated Pokemon names')
    parser.add_argument('-o', '--output', help='Output filename')
    parser.add_argument('-l', '--language', default='en', help='Language code')
    parser.add_argument('--dex-ids', help='Comma-separated Pokedex IDs instead of names')

    args = parser.parse_args()
    tracker = PokemonCollectionTracker(language=args.language)

    pokemon_names = [name.strip() for name in args.pokemon_names.split(',')]
    dex_ids = None
    if args.dex_ids:
        dex_ids = [int(id.strip()) for id in args.dex_ids.split(',')]
    
    output_name = args.output or f"{'_'.join(pokemon_names).lower()}_collection.xlsx"

    try:
        processed_cards = tracker.create_collection_tracker(
            pokemon_names=pokemon_names,
            output_filename=output_name,
            dex_ids=dex_ids
        )

        print(f"\n✅ Successfully created collection tracker!")
        print(f"📊 Processed {len(processed_cards)} cards")
        print(f"📁 Output file: {output_name}")

        if processed_cards:
            sets = set(card['Set_Name'] for card in processed_cards if card['Set_Name'])
            rarities = set(card['Rarity'] for card in processed_cards if card['Rarity'])
            print(f"\n📈 Collection Summary:")
            print(f"   Sets represented: {len(sets)}")
            print(f"   Rarities found: {', '.join(sorted(rarities))}")
            print(f"   Date range: {min(card['Release_Date'] for card in processed_cards if card['Release_Date'])} to {max(card['Release_Date'] for card in processed_cards if card['Release_Date'])}")

    except Exception as e:
        print(f"❌ Error creating collection tracker: {e}")
        return 1

    return 0


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 1:
        print("🃏 Pokemon TCG Collection Tracker")
        print("=" * 40)
        print("\nUsage:")
        print("python pokemon_collection_tracker.py 'Charizard,Charmeleon,Charmander'")
        print("python pokemon_collection_tracker.py 'Bagon,Shelgon,Salamence'")
        print("python pokemon_collection_tracker.py 'custom' --dex-ids '1,2,3'")
    else:
        sys.exit(main())
