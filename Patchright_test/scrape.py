import asyncio
from patchright.async_api import async_playwright
import pandas as pd
from datetime import datetime
import os

async def scrape_monster_jam_drivers():
    """
    Scrape driver names from Monster Jam website and save to Excel
    """
    
    async with async_playwright() as p:
        # Launch Chrome with best practices for being undetected
        context = await p.chromium.launch_persistent_context(
            user_data_dir="./browser_data",
            channel="chrome",
            headless=False,  # Set to True if you want headless mode
            no_viewport=True
            # Note: Not adding custom headers or user_agent as recommended
        )
        
        # With persistent context, we get a page directly
        page = context.pages[0] if context.pages else await context.new_page()
        
        try:
            print("Navigating to Monster Jam drivers page...")
            # Use a more lenient wait condition and increase timeout
            await page.goto("https://www.monsterjam.com/en-us/drivers/", 
                           wait_until="domcontentloaded", 
                           timeout=60000)
            
            # Wait for the page to load completely and for driver cards to appear
            print("Waiting for driver cards to load...")
            await page.wait_for_timeout(5000)
            
            # Try to wait for driver elements to be visible
            try:
                await page.wait_for_selector('img[alt*="Driver"]', timeout=10000)
                print("Driver elements detected!")
            except:
                print("Driver elements not detected with img selector, continuing anyway...")
            
            print("Scraping driver names...")
            
            # Try multiple possible selectors for driver names
            driver_names = []
            
            # Common selectors that might contain driver names
            # Based on the screenshot, names appear to be in text below driver images
            selectors_to_try = [
                # Try text content near images first
                'img[alt*="Driver"] + *',  # Element right after driver images
                'img[alt*="Driver"] ~ *',  # Any sibling after driver images
                # Standard selectors
                'h1, h2, h3, h4, h5, h6',  # All heading elements
                '.driver-name',
                '.name',
                '[data-testid*="name"]',
                '.card-title',
                '.driver-card h3',
                '.driver-info h3',
                'a[href*="/drivers/"] h3',
                '.driver-profile-name',
                # Try broader selectors
                'figure + *',  # Elements after figure tags
                '.card-body',
                '.driver-card',
                # Very broad - get all text elements
                'p, span, div'
            ]
            
            for selector in selectors_to_try:
                try:
                    elements = await page.query_selector_all(selector)
                    if elements:
                        print(f"Trying selector '{selector}' - found {len(elements)} elements")
                        temp_names = []
                        for element in elements:
                            text = await element.inner_text()
                            text = text.strip()
                            # Look for names (reasonable length, contains letters)
                            if (text and 3 <= len(text) <= 50 and 
                                any(c.isalpha() for c in text) and
                                not text.lower().startswith(('view', 'learn', 'read', 'click', 'see', 'more')) and
                                'driver' not in text.lower()):
                                temp_names.append(text)
                        
                        if temp_names:
                            driver_names.extend(temp_names)
                            print(f"Found {len(temp_names)} potential names with selector: {selector}")
                            if len(temp_names) >= 4:  # If we found several names, this might be the right selector
                                break
                except Exception as e:
                    print(f"Error with selector '{selector}': {e}")
                    continue
            
            # Also try a more direct approach - look for all text and filter by patterns
            if not driver_names:
                print("Trying direct text extraction...")
                try:
                    # Get all text content from the page
                    page_text = await page.evaluate('''() => {
                        const texts = [];
                        const walker = document.createTreeWalker(
                            document.body,
                            NodeFilter.SHOW_TEXT,
                            null,
                            false
                        );
                        let node;
                        while (node = walker.nextNode()) {
                            const text = node.textContent.trim();
                            if (text.length > 2 && text.length < 50) {
                                texts.push(text);
                            }
                        }
                        return texts;
                    }''')
                    
                    # Filter for likely driver names
                    for text in page_text:
                        if (text and 
                            any(c.isalpha() for c in text) and
                            ' ' in text and  # Names usually have spaces
                            len(text.split()) >= 2 and  # At least first and last name
                            len(text.split()) <= 4 and  # Not too many words
                            not any(word in text.lower() for word in ['monster', 'jam', 'truck', 'view', 'profile', 'learn', 'more', 'click', 'see'])):
                            driver_names.append(text)
                            
                    if driver_names:
                        print(f"Found {len(driver_names)} names using direct text extraction")
                        
                except Exception as e:
                    print(f"Error with direct text extraction: {e}")
            
            # If still no names, try getting all visible text elements
            if not driver_names:
                print("Trying to find all visible text elements...")
                try:
                    all_elements = await page.query_selector_all('*')
                    print(f"Found {len(all_elements)} total elements on page")
                    
                    visible_texts = []
                    for element in all_elements[:100]:  # Check first 100 elements
                        try:
                            # Check if element is visible
                            is_visible = await element.is_visible()
                            if is_visible:
                                text = await element.inner_text()
                                text = text.strip()
                                if text and 3 <= len(text) <= 100:
                                    visible_texts.append(text)
                        except:
                            continue
                    
                    print(f"Found {len(visible_texts)} visible text elements")
                    print("Sample visible texts:", visible_texts[:10])
                    
                    # Look for name patterns in visible text
                    for text in visible_texts:
                        words = text.split()
                        if (len(words) == 2 and  # Exactly two words (likely first and last name)
                            all(word.isalpha() for word in words) and  # Only letters
                            all(len(word) >= 2 for word in words)):  # Each word at least 2 chars
                            driver_names.append(text)
                    
                except Exception as e:
                    print(f"Error checking visible elements: {e}")
            
            # Remove duplicates while preserving order
            seen = set()
            unique_drivers = []
            for name in driver_names:
                if name not in seen and name.lower() not in ['view profile', 'learn more', 'read more']:
                    seen.add(name)
                    unique_drivers.append(name)
            
            driver_names = unique_drivers
            
            if not driver_names:
                print("No driver names found. Let's inspect the page structure...")
                # Get page content for debugging
                title = await page.title()
                print(f"Page title: {title}")
                print("Page loaded successfully. Checking for any text content...")
            
        except Exception as e:
            print(f"Error during scraping: {e}")
            driver_names = []
        
        finally:
            await context.close()
    
    return driver_names

def save_to_excel(driver_names, filename="monster_jam_drivers.xlsx"):
    """
    Save driver names to Excel file
    """
    if not driver_names:
        print("No driver names to save!")
        return
    
    # Create DataFrame
    df = pd.DataFrame({
        'Driver Name': driver_names,
        'Scraped Date': [datetime.now().strftime('%Y-%m-%d %H:%M:%S')] * len(driver_names)
    })
    
    # Save to Excel
    df.to_excel(filename, index=False, sheet_name='Monster Jam Drivers')
    print(f"Successfully saved {len(driver_names)} driver names to {filename}")
    
    # Display the results
    print("\nDriver names found:")
    for i, name in enumerate(driver_names, 1):
        print(f"{i}. {name}")

async def main():
    """
    Main function to run the scraper
    """
    print("Starting Monster Jam driver scraper...")
    
    # Scrape driver names
    driver_names = await scrape_monster_jam_drivers()
    
    # Save to Excel
    if driver_names:
        save_to_excel(driver_names)
    else:
        print("No driver names were found. The website structure might have changed.")
        print("Consider checking the website manually and updating the selectors.")

if __name__ == "__main__":
    # Run the scraper
    asyncio.run(main())