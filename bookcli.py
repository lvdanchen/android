import cv2
import pandas as pd
from datetime import datetime
import os


def scan_isbn_from_camera():
    """从摄像头扫描ISBN"""
    cap = cv2.VideoCapture(0)
    print("按空格键拍照扫描，按ESC退出")

    while True:
        ret, frame = cap.read()
        cv2.imshow('Scan ISBN - Press SPACE to capture', frame)

        key = cv2.waitKey(1)
        if key == 32:  # 空格键
            # 这里调用识别函数
            print("扫描中...")
            # 模拟识别结果
            isbn = "9787121134144"  # 示例ISBN
            cap.release()
            cv2.destroyAllWindows()
            return isbn
        elif key == 27:  # ESC
            break

    cap.release()
    cv2.destroyAllWindows()
    return None


def main():
    books = []
    box_num = 1

    print("=== 书籍装箱扫描工具 ===")
    print("命令: scan - 扫描条形码, list - 查看清单, export - 导出, exit - 退出")

    while True:
        cmd = input(f"\n箱子{box_num} > ").strip().lower()

        if cmd == "scan":
            isbn = scan_isbn_from_camera()
            if isbn:
                name = input("请输入书名: ")
                books.append({
                    "书名": name,
                    "ISBN": isbn,
                    "箱子": box_num,
                    "时间": datetime.now().strftime("%Y-%m-%d %H:%M")
                })
                print(f"已添加: {name}")

        elif cmd == "list":
            df = pd.DataFrame(books)
            if not df.empty:
                print(df)
            else:
                print("清单为空")

        elif cmd == "export":
            if books:
                df = pd.DataFrame(books)
                filename = f"books_box_{datetime.now().strftime('%Y%m%d')}.xlsx"
                df.to_excel(filename, index=False)
                print(f"已导出到 {filename}")
            else:
                print("无数据可导出")

        elif cmd == "exit":
            break


if __name__ == "__main__":
    main()
