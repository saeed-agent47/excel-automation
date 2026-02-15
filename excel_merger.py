# excel_merger.py
"""
ابزار ترکیب فایل‌های Excel
این ابزار تمام فایل‌های Excel در یک پوشه را ترکیب میکند
"""

import pandas as pd
from pathlib import Path
import os
from datetime import datetime


def merge_excel_files(input_folder, output_file):
    """
    ترکیب تمام فایل‌های Excel در یک پوشه

    Args:
        input_folder (str): مسیر پوشه ورودی
        output_file (str): نام فایل خروجی

    Returns:
        bool: True اگه موفق بود، False اگه خطا داشت
    """

    print("=" * 50)
    print("🔄 ابزار ترکیب فایل‌های Excel")
    print("=" * 50)
    print(f"\n🔍 در حال جستجو در پوشه: {input_folder}")

    # بررسی وجود پوشه
    if not os.path.exists(input_folder):
        print(f"❌ خطا: پوشه {input_folder} وجود ندارد!")
        return False

    # پیدا کردن فایل‌های Excel
    excel_files = list(Path(input_folder).glob('*.xlsx'))
    excel_files += list(Path(input_folder).glob('*.xls'))

    if not excel_files:
        print("❌ هیچ فایل Excel پیدا نشد!")
        print(f"💡 لطفاً فایل‌های Excel خود را در پوشه {input_folder} قرار دهید")
        return False

    print(f"✅ تعداد فایل‌های پیدا شده: {len(excel_files)}")
    print()

    # خواندن و ترکیب فایل‌ها
    all_data = []

    for idx, file in enumerate(excel_files, 1):
        print(f"📂 [{idx}/{len(excel_files)}] در حال خواندن: {file.name}")

        try:
            # خواندن فایل Excel
            df = pd.read_excel(file)

            # اضافه کردن ستون منبع
            df['منبع_فایل'] = file.name
            df['تاریخ_ترکیب'] = datetime.now().strftime('%Y-%m-%d %H:%M')

            all_data.append(df)
            print(f"   ✓ {len(df)} ردیف خوانده شد")

        except Exception as e:
            print(f"   ⚠️ خطا در خواندن فایل: {e}")
            continue

    if not all_data:
        print("\n❌ هیچ داده‌ای خوانده نشد!")
        return False

    # ترکیب همه داده‌ها
    print(f"\n🔗 در حال ترکیب {len(all_data)} فایل...")

    try:
        final_df = pd.concat(all_data, ignore_index=True)

        # ذخیره فایل خروجی
        final_df.to_excel(output_file, index=False, engine='openpyxl')

        print("\n" + "=" * 50)
        print("✅ کار با موفقیت انجام شد!")
        print("=" * 50)
        print(f"📊 تعداد کل ردیف‌ها: {len(final_df):,}")
        print(f"📊 تعداد کل ستون‌ها: {len(final_df.columns)}")
        print(f"💾 فایل ذخیره شد: {output_file}")
        print(f"📁 حجم فایل: {os.path.getsize(output_file) / 1024:.2f} KB")
        print("=" * 50)

        return True

    except Exception as e:
        print(f"\n❌ خطا در ذخیره فایل: {e}")
        return False


def create_sample_data(folder_name='sample_data'):
    """
    ساخت فایل‌های نمونه برای تست

    Args:
        folder_name (str): نام پوشه برای فایل‌های نمونه
    """

    print(f"📁 در حال ساخت پوشه نمونه: {folder_name}")

    # ساخت پوشه
    os.makedirs(folder_name, exist_ok=True)

    # داده‌های نمونه برای ماه‌های مختلف
    data_samples = {
        'فروش_فروردین.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی'],
            'تعداد': [45, 38, 62, 51],
            'قیمت_واحد': [150000, 180000, 15000, 35000],
            'ماه': ['فروردین'] * 4
        },
        'فروش_اردیبهشت.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی'],
            'تعداد': [52, 41, 68, 47],
            'قیمت_واحد': [150000, 180000, 15000, 35000],
            'ماه': ['اردیبهشت'] * 4
        },
        'فروش_خرداد.xlsx': {
            'محصول': ['پیتزا پپرونی', 'پیتزا مخلوط', 'نوشابه', 'سیب‌زمینی'],
            'تعداد': [61, 49, 75, 54],
            'قیمت_واحد': [150000, 180000, 15000, 35000],
            'ماه': ['خرداد'] * 4
        }
    }

    # ساخت فایل‌ها
    for filename, data in data_samples.items():
        filepath = os.path.join(folder_name, filename)
        df = pd.DataFrame(data)

        # محاسبه مجموع
        df['مجموع'] = df['تعداد'] * df['قیمت_واحد']

        df.to_excel(filepath, index=False)
        print(f"   ✓ ساخته شد: {filename}")

    print(f"\n✅ {len(data_samples)} فایل نمونه ساخته شد در پوشه {folder_name}")


def main():
    """
    تابع اصلی
    """

    print("\n" + "=" * 50)
    print("🔄 ابزار ترکیب فایل‌های Excel")
    print("   نسخه 1.0")
    print("=" * 50)

    # تنظیمات
    input_folder = 'sample_data'
    output_file = 'merged_output.xlsx'

    # بررسی وجود پوشه
    if not os.path.exists(input_folder):
        print(f"\n📁 پوشه {input_folder} وجود ندارد")
        print("💡 آیا میخواهید فایل‌های نمونه ساخته شود؟ (y/n)")

        choice = input("انتخاب: ").strip().lower()

        if choice == 'y' or choice == 'yes':
            create_sample_data(input_folder)
            print("\n🔄 حالا فایل‌ها را ترکیب میکنیم...\n")
        else:
            print("\n💡 لطفاً پوشه را بسازید و فایل‌های Excel را قرار دهید")
            print(f"   سپس دوباره برنامه را اجرا کنید")
            return

    # ترکیب فایل‌ها
    success = merge_excel_files(input_folder, output_file)

    if success:
        print("\n💡 نکته: میتوانید فایل‌های Excel خود را در پوشه sample_data قرار دهید")
        print("   و دوباره این برنامه را اجرا کنید\n")


if __name__ == '__main__':
    main()