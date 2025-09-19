#!/usr/bin/env python3
"""
TikTok Auto - Python Console App for TikTok Automation
Main entry point for the application.
"""

import asyncio
from patchright.async_api import async_playwright
import openpyxl
import random
import os
import sys
import time


# Captcha detection selectors
CAPTCHA_SELECTORS = [
    '[class*="captcha"]',
    '[id*="captcha"]',
    '[data-e2e*="captcha"]',
    '.recaptcha',
    '.hcaptcha',
    '[class*="recaptcha"]',
    '[id*="recaptcha"]'
]

# Global variables for Excel data
COMMENTS = []

async def check_for_captcha(page):
    """
    Check for captcha elements on the page and wait for manual resolution.
    """
    for selector in CAPTCHA_SELECTORS:
        captcha = await page.query_selector(selector)
        if captcha:
            print("Captcha detected! Please solve it manually in the browser.")
            print("Press Enter here when captcha is solved.")
            loop = asyncio.get_running_loop()
            await loop.run_in_executor(None, input)
            return True
    return False

async def check_login(page):
    """
    Navigate to TikTok and check if user is logged in using multiple indicators.
    Checks for presence of profile elements AND absence of login prompts.
    If not logged in, prompt user to log in manually and wait for confirmation.
    """
    try:
        await page.goto("https://www.tiktok.com")
        await page.wait_for_load_state("networkidle")
        await check_for_captcha(page)

        # Check login status with new logic: if login button visible -> not logged in, otherwise if profile visible -> logged in
        login_button_selector = '#header-login-button'
        profile_selector = '[data-e2e="nav-profile"]'

        # Check if login button is visible
        login_button = await page.query_selector(login_button_selector)
        login_button_visible = False
        if login_button:
            login_button_visible = await login_button.is_visible()
        print(f"Login button '{login_button_selector}' visible: {login_button_visible}")

        if login_button_visible:
            print("Login button is visible - not logged in.")
            is_logged_in = False
        else:
            # If login button not visible, check if profile element is visible
            profile_element = await page.query_selector(profile_selector)
            profile_visible = False
            if profile_element:
                profile_visible = await profile_element.is_visible()
            print(f"Profile element '{profile_selector}' visible: {profile_visible}")

            if profile_visible:
                print("Profile element is visible - already logged in.")
                is_logged_in = True
            else:
                print("Neither login button nor profile element visible - assuming not logged in.")
                is_logged_in = False

        if not is_logged_in:
            print("Not logged in. Please log in manually in the browser.")
            print("Press Enter here when you have completed the login.")
            # Wait for user input asynchronously
            loop = asyncio.get_running_loop()
            await loop.run_in_executor(None, input)
            print("Continuing...")
    except Exception as e:
        print(f"Error during login check: {e}")
        raise
async def debug_inspect():
    """
    Debug mode: Launch browser to TikTok, pause for inspection of login elements.
    """
    async with async_playwright() as p:
        browser_context = await p.chromium.launch_persistent_context(
            user_data_dir="./user_data",
            headless=False
        )
        page = await browser_context.new_page()
        await page.goto("https://www.tiktok.com")
        await page.wait_for_load_state("networkidle")
        print("Browser launched to TikTok. Please inspect login elements manually.")
        print("Press Enter here when ready to continue.")
        loop = asyncio.get_running_loop()
        await loop.run_in_executor(None, input)
        await browser_context.close()

async def search_videos(page, keyword):
    """
    Search for videos on TikTok by the given keyword.
    """
    try:
        search_url = f"https://www.tiktok.com/search?q={keyword}"
        await page.goto(search_url)
        await page.wait_for_load_state("networkidle")
        await check_for_captcha(page)
        print(f"Search completed for keyword: {keyword}")
    except Exception as e:
        print(f"Error during search for keyword '{keyword}': {e}")
        raise

def load_excel_data():
    """Load or create Excel file with comments and processed videos."""
    try:
        if not os.path.exists('tiktok_data.xlsx'):
            wb = openpyxl.Workbook()
            # Sheet1: Comments
            ws_comments = wb.active
            ws_comments.title = 'Comments'
            ws_comments['A1'] = 'Comment'
            # Add some default comments
            default_comments = ["Great video!", "Love this!", "Amazing content!", "Nice work!", "Awesome!"]
            for i, comment in enumerate(default_comments, start=2):
                ws_comments[f'A{i}'] = comment
            # Sheet2: ProcessedVideos
            ws_videos = wb.create_sheet('ProcessedVideos')
            ws_videos['A1'] = 'Video Name'
            ws_videos['B1'] = 'Channel Name'
            ws_videos['C1'] = 'Link'
            ws_videos['D1'] = 'Video ID'
            wb.save('tiktok_data.xlsx')
            wb.close()
            return [], default_comments
        else:
            wb = openpyxl.load_workbook('tiktok_data.xlsx')
            ws_comments = wb['Comments']
            comments = [row[0].value for row in ws_comments.iter_rows(min_row=2, max_col=1) if row[0].value]
            ws_videos = wb['ProcessedVideos']
            processed_videos = []
            for row in ws_videos.iter_rows(min_row=2, values_only=True):
                if row[0]:  # Video Name exists
                    processed_videos.append({
                        'video_name': row[0],
                        'channel_name': row[1],
                        'link': row[2],
                        'video_id': row[3]
                    })
            wb.close()
            return processed_videos, comments
    except Exception as e:
        print(f"Error loading Excel data: {e}")
        return [], ["Great video!"]

def load_processed_videos():
    """Load the list of processed video IDs from the Excel file."""
    processed_videos, _ = load_excel_data()
    return [v['video_id'] for v in processed_videos]

def save_excel_data(processed_videos_list, comments):
    """Save processed videos and comments to Excel."""
    try:
        if os.path.exists('tiktok_data.xlsx'):
            wb = openpyxl.load_workbook('tiktok_data.xlsx')
        else:
            wb = openpyxl.Workbook()
        # Update Comments sheet
        if 'Comments' not in wb.sheetnames:
            wb.create_sheet('Comments')
        ws_comments = wb['Comments']
        # Clear and rewrite comments
        for row in ws_comments.iter_rows(min_row=2):
            for cell in row:
                cell.value = None
        for i, comment in enumerate(comments, start=2):
            ws_comments[f'A{i}'] = comment
        # Update ProcessedVideos sheet
        if 'ProcessedVideos' not in wb.sheetnames:
            wb.create_sheet('ProcessedVideos')
        ws_videos = wb['ProcessedVideos']
        # Clear existing and rewrite
        for row in ws_videos.iter_rows(min_row=2):
            for cell in row:
                cell.value = None
        for i, video in enumerate(processed_videos_list, start=2):
            ws_videos[f'A{i}'] = video['video_name']
            ws_videos[f'B{i}'] = video['channel_name']
            ws_videos[f'C{i}'] = video['link']
            ws_videos[f'D{i}'] = video['video_id']
        wb.save('tiktok_data.xlsx')
        wb.close()
        print("Excel data saved successfully.")
    except Exception as e:
        print(f"Error saving Excel data: {e}")

def save_processed_videos(processed_videos):
    """Save the list of processed video IDs to the data file."""
    # This is now handled in save_excel_data, but keep for compatibility
    pass

async def get_videos_list(page):
    """Get a list of video elements and their details from the current search results page."""
    try:
        # Selector for video containers in TikTok search results
        video_selectors = await page.query_selector_all('[data-e2e="search-video-item"]')
        videos = []
        for selector in video_selectors:
            try:
                # Get video ID from href or data attribute
                link_element = await selector.query_selector('a[href*="/video/"]')
                if link_element:
                    href = await link_element.get_attribute('href')
                    if href and '/video/' in href:
                        video_id = href.split('/video/')[1].split('/')[0]
                        # Extract additional details
                        video_name = await extract_video_name(selector)
                        channel_name = await extract_channel_name(selector)
                        videos.append({
                            'element': selector,
                            'video_id': video_id,
                            'link': href,
                            'video_name': video_name.strip() if video_name else "Unknown",
                            'channel_name': channel_name.strip() if channel_name else "Unknown"
                        })
            except Exception as e:
                print(f"Error extracting video details: {e}")
                continue
        return videos
    except Exception as e:
        print(f"Error getting videos list: {e}")
        return []

async def extract_video_name(selector):
    """Extract video name with fallback selectors."""
    selectors = ['[data-e2e="video-desc"]', '[data-testid="video-desc"]', 'div[data-e2e*="desc"]', 'h3', 'p']
    for sel in selectors:
        element = await selector.query_selector(sel)
        if element:
            text = await element.text_content()
            if text and text.strip():
                return text.strip()
    return "Unknown"

async def extract_channel_name(selector):
    """Extract channel name with fallback selectors."""
    selectors = ['[data-e2e="video-author"]', '[data-testid="video-author"]', 'a[href*="/@"]', 'span[data-e2e*="author"]']
    for sel in selectors:
        element = await selector.query_selector(sel)
        if element:
            text = await element.text_content()
            if text and text.strip():
                return text.strip()
    return "Unknown"

async def scroll_to_load_more(page, times=3):
    """Scroll down to load more videos."""
    try:
        for _ in range(times):
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await page.wait_for_timeout(2000)  # Wait for load
            print("Scrolled to load more videos")
    except Exception as e:
        print(f"Error scrolling to load more: {e}")

async def process_videos(page, processed_videos_list, max_scrolls=5):
    """Process videos: like, comment, save if new, with scrolling to load more."""
    try:
        previous_video_count = 0
        scrolls = 0
        while scrolls < max_scrolls:
            videos = await get_videos_list(page)
            print(f"Found {len(videos)} videos on page")
            processed_count = 0
            for video in videos:
                video_id = video['video_id']
                if not is_video_processed(video_id, [v['video_id'] for v in processed_videos_list]):
                    await like_video(page, video['element'])
                    comment = get_random_comment()
                    await post_comment(page, video['element'], comment)
                    save_video_details(video, processed_videos_list)
                    processed_count += 1
                else:
                    print(f"Video {video_id} already processed")
            print(f"Processed {processed_count} new videos in this batch")
            # Scroll to load more if we processed all current videos
            if processed_count == len(videos):
                await scroll_to_load_more(page)
                scrolls += 1
                print(f"Scrolled {scrolls} times")
                # Check if new videos were loaded
                current_videos = await get_videos_list(page)
                if len(current_videos) <= previous_video_count:
                    print("No new videos loaded after scroll, stopping.")
                    break
                previous_video_count = len(current_videos)
            else:
                print("Some videos were already processed, assuming end of list.")
                break
    except Exception as e:
        print(f"Error processing videos: {e}")

def is_video_processed(video_id, processed_videos):
    """Check if a video has already been processed (liked/commented)."""
    # Stub: assume video_id is unique
    return video_id in processed_videos

async def like_video(page, video_element):
    """Click the like button on a video if not already liked."""
    try:
        # Find like button within the video element
        like_button = await video_element.query_selector('[data-e2e="like-icon"]')
        if like_button:
            # Check if already liked (button has 'liked' class or similar)
            class_name = await like_button.get_attribute('class') or ''
            if 'liked' not in class_name.lower():
                await like_button.click()
                print("Liked video")
            else:
                print("Video already liked")
        else:
            print("Like button not found")
    except Exception as e:
        print(f"Error liking video: {e}")

def get_random_comment():
    """Get a random comment from the Excel comments list."""
    if COMMENTS:
        return random.choice(COMMENTS)
    else:
        return "Great video!"  # Fallback

async def post_comment(page, video_element, comment):
    """Post a comment on a video."""
    try:
        # Click comment button
        comment_button = await video_element.query_selector('[data-e2e="comment-icon"]')
        if comment_button:
            await comment_button.click()
            # Find comment input
            comment_input = await page.query_selector('[data-e2e="comment-input"]')
            if comment_input:
                await comment_input.fill(comment)
                # Submit comment
                submit_button = await page.query_selector('[data-e2e="comment-post"]')
                if submit_button:
                    await submit_button.click()
                    print(f"Posted comment: {comment}")
                else:
                    print("Submit comment button not found")
            else:
                print("Comment input not found")
        else:
            print("Comment button not found")
    except Exception as e:
        print(f"Error posting comment: {e}")

def save_video_details(video_details, processed_videos_list):
    """Save video details to the processed list."""
    if video_details['video_id'] not in [v['video_id'] for v in processed_videos_list]:
        processed_videos_list.append(video_details)
        save_excel_data(processed_videos_list, COMMENTS)
        print(f"Saved video details for: {video_details['video_id']}")

async def main():
    """
    Main function to initialize and run the application.
    """
    # Load processed videos and comments
    processed_videos_list, loaded_comments = load_excel_data()
    global COMMENTS
    COMMENTS = loaded_comments
    if len(sys.argv) > 1 and sys.argv[1] == 'inspect':
        await debug_inspect()
        return
    # Check for test mode to decide browser launch type
    is_test_mode = len(sys.argv) > 1 and sys.argv[1] == 'test'
    # Initialize Playwright
    async with async_playwright() as p:
        if is_test_mode:
            # For test mode, use fresh browser session (non-persistent)
            browser = await p.chromium.launch(headless=False, args=["--incognito"])
            context = await browser.new_context()
            page = await context.new_page()
            browser_or_context = browser
        else:
            # For normal mode, use persistent context for session reuse
            browser_or_context = await p.chromium.launch_persistent_context(
                user_data_dir="./user_data",
                headless=False
            )
            page = await browser_or_context.new_page()
        # Check login status and handle manual login if needed
        await check_login(page)
        # Check for test mode
        if is_test_mode:
            keyword = 'python'  # Test keyword
            await search_videos(page, keyword)
            await process_videos(page, processed_videos_list)
            if is_test_mode:
                await browser_or_context.close()
            else:
                await browser_or_context.close()
            return
        # Loop for searching videos by keyword input
        while True:
            keyword = input("Enter keyword to search (or 'exit' to quit): ").strip()
            if keyword.lower() == 'exit':
                break
            await search_videos(page, keyword)
            await process_videos(page, processed_videos_list)
        if is_test_mode:
            await browser_or_context.close()
        else:
            await browser_or_context.close()

if __name__ == "__main__":
    asyncio.run(main())