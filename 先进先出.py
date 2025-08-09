import datetime
from openpyxl import load_workbook
from typing import List, Dict, Optional
import csv


class BatchBase:
    """基础批次类，包含通用属性和方法"""
    def __init__(self, name: str, batch_number: str, date: datetime.datetime, quantity: int):
        self.name = name
        self.batch_number = batch_number
        self.date = date
        self.quantity = quantity
    
    def __str__(self) -> str:
        return f"{self.__class__.__name__}: {self.name} (批次: {self.batch_number}, 数量: {self.quantity})"


class WarehouseItemBatch(BatchBase):
    """仓库物料批次类，包含保质期检查功能"""
    def __init__(self, name: str, batch_number: str, incoming_date: datetime.datetime, 
                 shelf_life: int, quantity: int):
        super().__init__(name, batch_number, incoming_date, quantity)
        self.shelf_life = shelf_life
    
    def is_expired(self, current_date: Optional[datetime.datetime] = None) -> bool:
        """检查是否过期"""
        current_date = current_date or datetime.datetime.now()
        expiration_date = self.date + datetime.timedelta(days=self.shelf_life)
        return current_date > expiration_date
    
    def get_expiration_date(self) -> datetime.datetime:
        """获取过期日期"""
        return self.date + datetime.timedelta(days=self.shelf_life)


class OfficeSupplyBatch(BatchBase):
    """办公用品批次类"""
    pass


class WarehouseManager:
    """仓库管理系统主类"""
    def __init__(self):
        self.warehouse_batches: List[WarehouseItemBatch] = []
        self.office_supply_batches: List[OfficeSupplyBatch] = []
    
    def add_warehouse_item(self, item: WarehouseItemBatch) -> None:
        self.warehouse_batches.append(item)
        print(f"已添加仓库物料: {item}")

    def add_office_supply(self, supply: OfficeSupplyBatch) -> None:
        self.office_supply_batches.append(supply)
        print(f"已添加办公用品: {supply}")

    def get_expired_items(self, current_date: Optional[datetime.datetime] = None) -> List[WarehouseItemBatch]:
        """获取所有过期的仓库物料"""
        return [item for item in self.warehouse_batches if item.is_expired(current_date)]
    
    def get_near_expired_items(self, days: int = 90, current_date: Optional[datetime.datetime] = None) -> List[WarehouseItemBatch]:
        """获取即将过期的仓库物料（提前days天预警）"""
        current_date = current_date or datetime.datetime.now()
        near_expired = []
        for item in self.warehouse_batches:
            expire_date = item.get_expiration_date()
            if 0 < (expire_date - current_date).days <= days:
                near_expired.append(item)
        return near_expired

    def get_items_by_quantity(self, min_quantity: int = 0, max_quantity: Optional[int] = None) -> List[BatchBase]:
        """根据数量范围获取物品"""
        result = []
        for item in self.warehouse_batches + self.office_supply_batches:
            if max_quantity is None:
                if item.quantity >= min_quantity:
                    result.append(item)
            else:
                if min_quantity <= item.quantity <= max_quantity:
                    result.append(item)
        return result
    
    def load_from_excel(self, file_path: str) -> None:
        """从Excel文件导入仓库物料和办公用品数据"""
        try:
            wb = load_workbook(file_path)
            sheet = wb.active

            # 获取表头映射
            headers = [cell.value for cell in sheet[1]]
            column_map = {
                '类型': None,
                '仓储地点的描述': None,
                '仓位': None,
                '内部型号': None,
                '物料': None,
                '物料描述': None,
                '质量检验': None,
                '非限制使用的库存': None
            }

            for i, header in enumerate(headers):
                if header in column_map:
                    column_map[header] = i

            for row in sheet.iter_rows(min_row=2, values_only=True):
                item_type = row[column_map['类型']] if column_map['类型'] is not None else "仓库物料"
                material_name = row[column_map['物料描述']] if column_map['物料描述'] is not None else "未知物料"
                batch_number = row[column_map['物料']] if column_map['物料'] is not None else "未知批次"
                incoming_date = datetime.datetime.now()  # 默认使用当前日期，实际应从Excel读取
                shelf_life = 365  # 默认保质期1年
                quantity = row[column_map['非限制使用的库存']] if column_map['非限制使用的库存'] is not None else 0

                if isinstance(quantity, (int, float)):
                    if item_type == "办公用品":
                        batch = OfficeSupplyBatch(material_name, str(batch_number), incoming_date, int(quantity))
                        self.office_supply_batches.append(batch)
                    else:
                        batch = WarehouseItemBatch(material_name, str(batch_number), incoming_date, shelf_life, int(quantity))
                        self.warehouse_batches.append(batch)
        except FileNotFoundError:
            print(f"错误: 文件 {file_path} 未找到")
        except Exception as e:
            print(f"导入Excel时发生错误: {str(e)}")
    
    def interactive_add_batch(self) -> None:
        """交互式添加批次"""
        print("\n添加新批次")
        print("1. 仓库物料")
        print("2. 办公用品")
        choice = input("请选择类型 (1/2): ")
        
        try:
            name = input("名称: ")
            batch_number = input("批次号: ")
            date_str = input("日期 (YYYY-MM-DD): ")
            date = datetime.datetime.strptime(date_str, '%Y-%m-%d')
            quantity = int(input("数量: "))
            
            if choice == '1':
                shelf_life = int(input("保质期 (天): "))
                batch = WarehouseItemBatch(name, batch_number, date, shelf_life, quantity)
                self.add_warehouse_item(batch)
            else:
                batch = OfficeSupplyBatch(name, batch_number, date, quantity)
                self.add_office_supply(batch)
                
            print("添加成功!")
        except ValueError as e:
            print(f"输入错误: {e}")
    
    def print_summary(self) -> None:
        """打印库存摘要"""
        print("\n库存摘要")
        print(f"仓库物料批次数量: {len(self.warehouse_batches)}")
        print(f"办公用品批次数量: {len(self.office_supply_batches)}")
        
        expired = self.get_expired_items()
        print(f"过期物料数量: {len(expired)}")
        if expired:
            print("\n过期物料列表:")
            for item in expired:
                print(f"- {item.name} (批次: {item.batch_number}, 过期日期: {item.get_expiration_date().date()})")

        near_expired = self.get_near_expired_items(90)
        print(f"临期物料数量（90天内到期）: {len(near_expired)}")
        if near_expired:
            print("\n临期物料列表:")
            for item in near_expired:
                print(f"- {item.name} (批次: {item.batch_number}, 过期日期: {item.get_expiration_date().date()})")
    
    def save_to_csv(self, file_path: str) -> None:
        """保存所有批次到CSV文件"""
        with open(file_path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(['类型', '名称', '批次号', '日期', '保质期', '数量'])
            for item in self.warehouse_batches:
                writer.writerow(['仓库物料', item.name, item.batch_number, item.date.strftime('%Y-%m-%d'), item.shelf_life, item.quantity])
            for item in self.office_supply_batches:
                writer.writerow(['办公用品', item.name, item.batch_number, item.date.strftime('%Y-%m-%d'), '', item.quantity])
        print(f"数据已保存到 {file_path}")
    
    def load_from_csv(self, file_path: str) -> None:
        """从CSV文件加载所有批次"""
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                reader = csv.DictReader(f)
                for row in reader:
                    if row['类型'] == '仓库物料':
                        batch = WarehouseItemBatch(
                            row['名称'],
                            row['批次号'],
                            datetime.datetime.strptime(row['日期'], '%Y-%m-%d'),
                            int(row['保质期']),
                            int(row['数量'])
                        )
                        self.warehouse_batches.append(batch)
                    elif row['类型'] == '办公用品':
                        batch = OfficeSupplyBatch(
                            row['名称'],
                            row['批次号'],
                            datetime.datetime.strptime(row['日期'], '%Y-%m-%d'),
                            int(row['数量'])
                        )
                        self.office_supply_batches.append(batch)
            print(f"已从 {file_path} 加载数据")
        except FileNotFoundError:
            print(f"未找到 {file_path}，将创建新文件。")


def main():
    """主程序"""
    manager = WarehouseManager()
    data_file = "warehouse_data.csv"
    manager.load_from_csv(data_file)

    # 添加一些示例数据
    manager.add_warehouse_item(
        WarehouseItemBatch("苹果", "20240101", datetime.datetime(2024, 1, 1), 30, 100))
    manager.add_warehouse_item(
        WarehouseItemBatch("橙子", "20240102", datetime.datetime(2024, 1, 5), 20, 150))
    manager.add_office_supply(
        OfficeSupplyBatch("笔记本", "20240201", datetime.datetime(2024, 2, 1), 50))
    manager.add_office_supply(
        OfficeSupplyBatch("钢笔", "20240202", datetime.datetime(2024, 2, 5), 30))
    
    while True:
        print("\n仓库管理系统")
        print("1. 查看库存摘要")
        print("2. 添加新批次")
        print("3. 查看过期物料")
        print("4. 从Excel导入数据")
        print("5. 退出")
        
        choice = input("请选择操作 (1-5): ")
        
        if choice == '1':
            manager.print_summary()
        elif choice == '2':
            manager.interactive_add_batch()
            manager.save_to_csv(data_file)
        elif choice == '3':
            expired = manager.get_expired_items()
            if expired:
                print("\n过期物料:")
                for item in expired:
                    print(f"- {item}")
            else:
                print("没有过期物料")
        elif choice == '4':
            file_path = input("请输入Excel文件路径: ")
            manager.load_from_excel(file_path)
            print("导入完成")
            manager.save_to_csv(data_file)
        elif choice == '5':
            print("退出系统")
            break
        else:
            print("无效选择，请重新输入")


if __name__ == "__main__":
    main()