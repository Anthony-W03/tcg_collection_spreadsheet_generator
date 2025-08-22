# Pokemon TCG Collection Tracker

A streamlined Python script that uses the TCGdx API to create Excel spreadsheets for tracking Pokemon card collections. Perfect for organizing your collection in Notion or any other system that supports Excel imports.

## Features

- 🃏 **Flexible Card Fetching**: Fetch cards by Pokemon names or Pokedex IDs
- 📊 **Excel Export**: Creates formatted Excel spreadsheets with tracking columns
- 🌍 **Multi-language**: Supports 10+ languages from the TCGdx API
- 📋 **Collection Tracking**: Built-in columns for ownership, condition, price, and notes
- 🎯 **Smart Search**: Uses both Pokemon names and Pokedex IDs for accurate results
- 🖼️ **Image URLs**: Ready-to-use image URLs with quality/extension appended

## Installation

1. **Clone or download the script files**
2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## Quick Start

### Command Line Usage

```bash
# Basic usage with Pokemon names
python pokemon_collection_tracker.py "Charizard,Charmeleon,Charmander"

# Use Pokedex IDs for more accurate results
python pokemon_collection_tracker.py "Bagon,Shelgon,Salamence" --dex-ids "371,372,373"

# Custom output filename
python pokemon_collection_tracker.py "Pikachu,Raichu" -o my_pikachu_collection.xlsx

# Different language (Japanese)
python pokemon_collection_tracker.py "ピカチュウ,ライチュウ" --language ja
```

### Python Script Usage

```python
from pokemon_collection_tracker import PokemonCollectionTracker

# Initialize tracker
tracker = PokemonCollectionTracker(language="en")

# Create collection for Bagon evolution line
cards = tracker.create_collection_tracker(
    pokemon_names=['Bagon', 'Shelgon', 'Salamence'],
    output_filename='my_bagon_collection.xlsx',
    dex_ids=[371, 372, 373]  # More reliable than names
)

print(f"Created tracker with {len(cards)} cards!")
```

## Excel Output Features

The generated Excel file includes:

### Card Information
- **Image_URL**: Ready-to-use URLs with quality/extension appended (e.g., `/high.webp`)
- Pokemon Name, Card ID, Set Name/ID
- Card Number, Rarity, HP, Stage
- Types, Illustrator, Release Date
- Series, Legal formats (Standard/Expanded)
- Evolution information, Description

### Collection Tracking
- **Owned**: Dropdown (Yes/No)
- **Condition**: Dropdown (Mint, Near Mint, Excellent, etc.)
- **Price Paid**: For tracking purchase prices
- **Notes**: Custom notes field

### Formatting
- Professional header styling with blue headers
- Auto-sized columns
- Frozen header row
- Data validation dropdowns
- Sorted by series, release date, and card number

## Advanced Usage

### Custom Pokemon Lists

```python
# Create tracker for any Pokemon group
tracker = PokemonCollectionTracker()

# Eevee evolutions
eeveelutions = ['Eevee', 'Vaporeon', 'Jolteon', 'Flareon', 'Espeon', 'Umbreon', 'Leafeon', 'Glaceon', 'Sylveon']
cards = tracker.create_collection_tracker(
    pokemon_names=eeveelutions,
    output_filename='eeveelutions_collection.xlsx'
)
```

### Using Pokedex IDs (Recommended)

Pokedex IDs are more reliable than names for finding all cards:

```python
# Charizard line using Pokedex IDs
charizard_ids = [4, 5, 6]  # Charmander, Charmeleon, Charizard
cards = tracker.create_collection_tracker(
    pokemon_names=['Charmander', 'Charmeleon', 'Charizard'],
    output_filename='charizard_collection.xlsx',
    dex_ids=charizard_ids
)
```

### Different Languages

```python
# Japanese cards
tracker_jp = PokemonCollectionTracker(language="ja")
cards = tracker_jp.create_collection_tracker(
    pokemon_names=['フシギダネ', 'フシギソウ', 'フシギバナ'],  # Bulbasaur line in Japanese
    output_filename='bulbasaur_jp_collection.xlsx',
    dex_ids=[1, 2, 3]
)
```

## Notion Integration

The Excel files are designed to work perfectly with Notion databases:

1. Create a new Notion database
2. Import the Excel file
3. The dropdowns and formatting will be preserved
4. Add additional Notion-specific columns as needed

## API Information

This script uses the [TCGdx API](https://tcgdx.dev/):
- Free and open source
- No API key required
- Comprehensive Pokemon TCG database
- Multiple language support
- High-quality card images

## Troubleshooting

### Common Issues

1. **No cards found**: Try using Pokedex IDs instead of names
2. **Excel formatting issues**: Ensure openpyxl is properly installed
3. **API errors**: Check internet connection and try again

### Rate Limiting

The script includes built-in delays to be respectful to the API:
- 0.1 seconds between card searches
- 0.1 seconds between detailed card requests

## Contributing

Feel free to submit issues and enhancement requests! Some ideas for contributions:

- Additional predefined Pokemon groups
- Price integration with TCGPlayer API
- Notion API direct integration
- GUI interface
- Card condition photos integration

## License

This project is open source. The TCGdx API is also open source and free to use.

## Disclaimer

This tool is not affiliated with Nintendo, The Pokemon Company, or TCGdx. It's a community tool for collection management.
