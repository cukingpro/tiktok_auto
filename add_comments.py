import openpyxl

# List of new promotional comments to add
new_comments = [
    "Vào kênh của mình để xem hướng dẫn tải app \"Live Gold\" cập nhật nhanh giá vàng, ngoại tệ, lãi suất và tin tức tài chính chính xác nhất nhé ạ! 🥰🥰🥰",
    "Hãy ghé kênh mình xem cách cài đặt ứng dụng \"Live Gold\" để theo dõi giá vàng, tỷ giá ngoại tệ, lãi suất ngân hàng và tin tức tài chính tức thì nhé ạ 🥰🥰🥰",
    "Vào kênh này để học cách tải app \"Live Gold\" – nơi cập nhật giá vàng, ngoại tệ, lãi suất và tin tài chính nhanh chóng, tiện lợi! 🥰🥰🥰",
    "Kênh mình có hướng dẫn tải ứng dụng \"Live Gold\" cập nhật giá vàng, ngoại tệ, lãi suất, tin tức tài chính chính xác và nhanh nhất nhé ạ 🥰🥰🥰",
    "Hãy xem kênh mình để biết cách tải app \"Live Gold\" theo dõi giá vàng, tỷ giá ngoại tệ, lãi suất và tin tức tài chính tiện lợi nhé ạ! 🥰🥰🥰",
    "Vào kênh của mình xem video hướng dẫn cài đặt \"Live Gold\" – app cập nhật giá vàng, ngoại tệ, lãi suất, tin tức tài chính chính xác 🥰🥰🥰",
    "Kênh này sẽ hướng dẫn bạn tải ứng dụng \"Live Gold\" để cập nhật nhanh giá vàng, ngoại tệ, lãi suất và tin tài chính nhé ạ 🥰🥰🥰",
    "Ghé kênh mình để xem cách tải app \"Live Gold\" – nơi bạn có giá vàng, tỷ giá ngoại tệ, lãi suất và tin tức tài chính tức thì! 🥰🥰🥰",
    "Vào kênh của mình học cách cài đặt ứng dụng \"Live Gold\" cập nhật giá vàng, ngoại tệ, lãi suất, tin tức tài chính nhanh và chính xác nhé ạ 🥰🥰🥰",
    "Xem kênh mình để biết hướng dẫn tải app \"Live Gold\" theo dõi giá vàng, tỷ giá ngoại tệ, lãi suất và tin tài chính tiện lợi nhất nhé ạ! 🥰🥰🥰"
]

# Load the existing Excel file
wb = openpyxl.load_workbook('tiktok_data.xlsx')

# Get the Comments sheet
ws_comments = wb['Comments']

# Find the last row with data in column A
last_row = ws_comments.max_row

# Append new comments starting from the next row
for i, comment in enumerate(new_comments, start=1):
    ws_comments[f'A{last_row + i}'] = comment

# Save the workbook
wb.save('tiktok_data.xlsx')
wb.close()

print("Successfully added 10 new promotional comments to the 'Comments' sheet.")