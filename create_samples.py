# create_samples.py
"""
ساخت فایل‌های Excel نمونه برای تست
"""

import pandas as pd
import os


def create_sample_files():
    """ساخت ۳ فایل Excel نمونه"""

    folder = 'sample_data'

    print(f"📁 در حال ساخت پوشه: {folder}")
    os.makedirs(folder, exist_ok=True)

    # داده‌های نمونه - فروش ماهانه
    samples = {
        'فروش_فروردین.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی', 'سالاد'],
            'تعداد': [45, 38, 62, 51, 34],
            'قیمت_واحد': [150000, 180000, 15000, 35000, 45000],
            'ماه': ['فروردین'] * 5
        },
        'فروش_اردیبهشت.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی', 'سالاد'],
            'تعداد': [52, 41, 68, 47, 39],
            'قیمت_واحد': [150000, 180000, 15000, 35000, 45000],
            'ماه': ['اردیبهشت'] * 5
        },
        'فروش_خرداد.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی', 'سالاد'],
            'تعداد': [61, 49, 75, 54, 42],
            'قیمت_واحد': [150000, 180000, 15000, 35000, 45000],
            'ماه': ['خرداد'] * 5
        }
    }

    print(f"\n🔄 در حال ساخت {len(samples)} فایل نمونه...\n")

    for filename, data in samples.items():
        filepath = os.path.join(folder, filename)

        # ساخت DataFrame
        df = pd.DataFrame(data)

        # محاسبه مجموع
        df['مجموع'] = df['تعداد'] * df['قیمت_واحد']

        # ذخیره
        df.to_excel(filepath, index=False, engine='openpyxl')

        print(f"✅ ساخته شد: {filename}")
        print(f"   - تعداد ردیف: {len(df)}")
        print(f"   - ستون‌ها: {', '.join(df.columns)}")
        print()

    print("=" * 50)
    print(f"✅ همه فایل‌ها آماده شدند در پوشه: {folder}")
    print("=" * 50)
    print("\n💡 حالا میتوانید excel_merger.py را اجرا کنید")


if __name__ == '__main__':
    create_sample_files()