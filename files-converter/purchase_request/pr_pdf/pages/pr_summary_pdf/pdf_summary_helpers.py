def write_currency(value, max_chars=14):
    """
    Format a currency value with padding to fit within a specified number of characters.
    
    Args:
        value: The currency value to format (e.g., 1234.56)
        max_chars: Maximum number of characters a column can have (default: 14)
    
    Returns:
        A string with the currency formatted and padded (e.g., "$1,234.56" with padding)
    """

    val_str = f"${value:,.2f}"
    more_padding = val_str.count(",")
    padding = " " * ((max_chars - len(val_str) + more_padding) * 2)
    return val_str[0] + padding + val_str[1:]