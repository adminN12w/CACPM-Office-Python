"""
Mock HSE Reference data extracted from improv.md
"""

def create_mock_site_data():
    """
    Creates mock data for testing HSE PDF functionality.
    Data extracted from improv.md file.
    """
    mock_entries = [
        {
            "section_title": "SITE!",
            "images": [
                "C:/Users/USER/Pictures/horse1.jpg",  # Empty string for first image
                "C:/Users/USER/Pictures/horse1.jpg"  # Real image path
            ],
            "footers": [
                "Corn",
                "Blue"
            ]
        },
        {
            "section_title": "SITE!",
            "images": [
                "",  # Empty string for first image
                "C:/Users/USER/Pictures/horse1.jpg"  # Real image path
            ],
            "footers": [
                "T",
                "Horse"
            ]
        },
        {
            "section_title": "SITE!",
            "images": [
                "C:/Users/USER/Pictures/horse2.jpg",  # Real image path
                "C:/Users/USER/Pictures/horse1.jpg"   # Real image path
            ],
            "footers": [
                "COW",
                "BAD"
            ]
        },
        {
            "section_title": "SITE Hello",
            "images": [
                "C:/Users/USER/Pictures/horse1.jpg",  # Real image path
                "C:/Users/USER/Pictures/horse2.jpg"   # Real image path
            ],
            "footers": [
                "AGU",
                "HASG"
            ]
        },
        {
            "section_title": "SITE Hello",
            "images": [
                "C:/Users/USER/Pictures/horse2.jpg",  # Real image path
                "C:/Users/USER/Pictures/horse2.jpg"   # Real image path
            ],
            "footers": [
                "AGU",
                "HASG"
            ]
        },
        {
            "section_title": "SITE Hello",
            "images": [
                "C:/Users/USER/Pictures/horse1.jpg",  # Real image path
                "C:/Users/USER/Pictures/horse2.jpg"   # Real image path
            ],
            "footers": [
                "AGU",
                "HASG"
            ]
        },
    ]
    
    return mock_entries

def get_site_title():
    """
    Returns the Site title from improv.md data
    """
    return "Site Activities Photos"