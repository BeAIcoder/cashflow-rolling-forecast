#!/usr/bin/env python3
"""
智能文件整理工具

该脚本用于根据文件名前缀自动整理文件到相应的子目录中。
支持多种文件名模式识别，并生成详细的整理日志。

功能特点：
- 自动识别文件名前缀模式
- 按前缀创建子目录并移动文件
- 处理文件名冲突
- 生成详细的整理日志
- 异常处理和错误记录
"""

import os
import re
import shutil
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Tuple, Optional
import logging


class FileOrganizer:
    """文件整理器类，负责文件的智能分类和整理"""
    
    def __init__(self, target_dir: str = None):
        """
        初始化文件整理器
        
        Args:
            target_dir: 目标目录路径，默认为脚本所在目录
        """
        self.target_dir = Path(target_dir) if target_dir else Path(__file__).parent
        self.timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log_file = self.target_dir / f"文件整理日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        
        self.prefix_groups: Dict[str, List[Path]] = {}
        self.other_files: List[Path] = []
        self.organized_files: List[Dict] = []
        self.errors: List[str] = []
        
        self._setup_logging()
    
    def _setup_logging(self):
        """配置日志记录"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def extract_prefix(self, filename: str) -> Optional[str]:
        """
        从文件名中提取前缀
        
        Args:
            filename: 文件名（不含扩展名）
            
        Returns:
            提取的前缀，如果无法识别则返回None
        """
        base_name = Path(filename).stem
        
        # 模式1: 日期格式 (如 2026.2.27凭证列表_2026-02-27 09_23_58)
        pattern1 = r'^(\d{4}\.\d+\.\d+)(.+?)_\d{4}-\d{2}-\d{2}'
        match1 = re.match(pattern1, base_name)
        if match1:
            return match1.group(1) + match1.group(2)
        
        # 模式2: 年月范围格式 (如 2026年3月-2026年8月现金流量滚动预测模板)
        pattern2 = r'^(\d{4}年\d+月-\d{4}年\d+月)(.+)'
        match2 = re.match(pattern2, base_name)
        if match2:
            return match2.group(1) + match2.group(2)
        
        # 模式3: 下划线分隔 (取第一部分)
        pattern3 = r'^([^_]+)'
        match3 = re.match(pattern3, base_name)
        if match3:
            prefix = match3.group(1)
            if len(prefix) >= 4:
                return prefix
        
        return None
    
    def scan_files(self) -> List[Path]:
        """
        扫描目标目录中的所有文件
        
        Returns:
            文件路径列表
        """
        files = []
        for item in self.target_dir.iterdir():
            if item.is_file():
                # 跳过日志文件和脚本本身
                if (item.name.startswith("文件整理日志") or 
                    item.name == "智能文件整理.py" or
                    item.name == "智能文件整理.ps1"):
                    continue
                files.append(item)
        return files
    
    def analyze_files(self, files: List[Path]):
        """
        分析文件并按前缀分组
        
        Args:
            files: 文件路径列表
        """
        for file_path in files:
            prefix = self.extract_prefix(file_path.name)
            
            if prefix:
                if prefix not in self.prefix_groups:
                    self.prefix_groups[prefix] = []
                self.prefix_groups[prefix].append(file_path)
            else:
                self.other_files.append(file_path)
    
    def sanitize_directory_name(self, name: str) -> str:
        """
        清理目录名称，移除非法字符
        
        Args:
            name: 原始名称
            
        Returns:
            清理后的名称
        """
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            name = name.replace(char, '_')
        return name
    
    def get_unique_filename(self, target_dir: Path, filename: str) -> Path:
        """
        获取唯一的文件名，处理文件名冲突
        
        Args:
            target_dir: 目标目录
            filename: 原始文件名
            
        Returns:
            唯一的文件路径
        """
        target_path = target_dir / filename
        counter = 1
        
        while target_path.exists():
            stem = Path(filename).stem
            suffix = Path(filename).suffix
            new_name = f"{stem}_{counter}{suffix}"
            target_path = target_dir / new_name
            counter += 1
        
        return target_path
    
    def move_files_to_directory(self, files: List[Path], target_dir: Path, prefix: str):
        """
        将文件移动到目标目录
        
        Args:
            files: 文件路径列表
            target_dir: 目标目录
            prefix: 前缀名称
        """
        for file_path in files:
            try:
                target_path = self.get_unique_filename(target_dir, file_path.name)
                shutil.move(str(file_path), str(target_path))
                
                self.organized_files.append({
                    'original_path': str(file_path),
                    'new_path': str(target_path),
                    'filename': file_path.name,
                    'prefix': prefix,
                    'status': '成功'
                })
                
                self.logger.info(f"成功移动文件: {file_path.name} -> {target_path}")
                
            except Exception as e:
                error_msg = f"移动文件 '{file_path.name}' 时出错: {str(e)}"
                self.errors.append(error_msg)
                self.logger.error(error_msg)
    
    def organize_by_prefix(self):
        """按前缀整理文件"""
        for prefix, files in self.prefix_groups.items():
            safe_prefix = self.sanitize_directory_name(prefix)
            target_dir = self.target_dir / safe_prefix
            
            try:
                target_dir.mkdir(exist_ok=True)
                self.move_files_to_directory(files, target_dir, prefix)
                
            except Exception as e:
                error_msg = f"处理前缀 '{prefix}' 时出错: {str(e)}"
                self.errors.append(error_msg)
                self.logger.error(error_msg)
    
    def organize_other_files(self):
        """整理无法识别前缀的文件"""
        if not self.other_files:
            return
        
        other_dir = self.target_dir / "其他文件"
        
        try:
            other_dir.mkdir(exist_ok=True)
            self.move_files_to_directory(self.other_files, other_dir, "其他文件")
            
        except Exception as e:
            error_msg = f"处理'其他文件'目录时出错: {str(e)}"
            self.errors.append(error_msg)
            self.logger.error(error_msg)
    
    def generate_log_content(self) -> str:
        """
        生成整理日志内容
        
        Returns:
            日志内容字符串
        """
        log_lines = []
        
        # 标题
        log_lines.append("═" * 65)
        log_lines.append("                    智能文件整理日志")
        log_lines.append("═" * 65)
        log_lines.append("")
        log_lines.append(f"整理时间戳: {self.timestamp}")
        log_lines.append(f"源目录: {self.target_dir}")
        log_lines.append("")
        
        # 统计信息
        total_files = len(self.prefix_groups) + len(self.other_files)
        log_lines.append("═" * 65)
        log_lines.append("                    整理统计")
        log_lines.append("═" * 65)
        log_lines.append("")
        log_lines.append(f"原始文件总数: {total_files}")
        log_lines.append(f"分类数量: {len(self.prefix_groups)}")
        log_lines.append(f"其他文件数量: {len(self.other_files)}")
        log_lines.append(f"成功整理文件数: {len(self.organized_files)}")
        log_lines.append(f"遇到错误数: {len(self.errors)}")
        log_lines.append("")
        
        # 分类详情
        log_lines.append("═" * 65)
        log_lines.append("                    分类详情")
        log_lines.append("═" * 65)
        
        for prefix, files in self.prefix_groups.items():
            log_lines.append("")
            log_lines.append(f"【{prefix}】")
            log_lines.append(f"  文件数量: {len(files)}")
            log_lines.append("  文件列表:")
            for file_path in files:
                log_lines.append(f"    - {file_path.name}")
        
        if self.other_files:
            log_lines.append("")
            log_lines.append("【其他文件】")
            log_lines.append(f"  文件数量: {len(self.other_files)}")
            log_lines.append("  文件列表:")
            for file_path in self.other_files:
                log_lines.append(f"    - {file_path.name}")
        
        # 文件移动详情
        log_lines.append("")
        log_lines.append("═" * 65)
        log_lines.append("                    文件移动详情")
        log_lines.append("═" * 65)
        
        for file_info in self.organized_files:
            log_lines.append("")
            log_lines.append(f"文件名: {file_info['filename']}")
            log_lines.append(f"  分类: {file_info['prefix']}")
            log_lines.append(f"  原始路径: {file_info['original_path']}")
            log_lines.append(f"  新路径: {file_info['new_path']}")
            log_lines.append(f"  状态: {file_info['status']}")
        
        # 异常情况
        if self.errors:
            log_lines.append("")
            log_lines.append("═" * 65)
            log_lines.append("                    异常情况记录")
            log_lines.append("═" * 65)
            
            for idx, error in enumerate(self.errors, 1):
                log_lines.append("")
                log_lines.append(f"错误 {idx}: {error}")
        
        # 完成信息
        status = "成功完成" if not self.errors else "完成但有错误"
        log_lines.append("")
        log_lines.append("═" * 65)
        log_lines.append("                    整理完成")
        log_lines.append("═" * 65)
        log_lines.append("")
        log_lines.append(f"整理时间: {self.timestamp}")
        log_lines.append(f"整理状态: {status}")
        
        return "\n".join(log_lines)
    
    def save_log(self):
        """保存整理日志到文件"""
        try:
            log_content = self.generate_log_content()
            with open(self.log_file, 'w', encoding='utf-8') as f:
                f.write(log_content)
            self.logger.info(f"日志已保存到: {self.log_file}")
        except Exception as e:
            self.logger.error(f"保存日志文件时出错: {str(e)}")
    
    def print_summary(self):
        """打印整理摘要"""
        print("\n" + "═" * 65)
        print("                  文件整理完成！")
        print("═" * 65)
        print("\n整理统计:")
        total_files = len(self.prefix_groups) + len(self.other_files)
        print(f"  - 原始文件总数: {total_files}")
        print(f"  - 分类数量: {len(self.prefix_groups)}")
        print(f"  - 其他文件数量: {len(self.other_files)}")
        print(f"  - 成功整理文件数: {len(self.organized_files)}")
        if self.errors:
            print(f"  - 遇到错误数: {len(self.errors)}")
        print(f"\n详细日志已保存到: {self.log_file}")
        print()
    
    def run(self):
        """执行文件整理流程"""
        self.logger.info("开始文件整理...")
        
        # 扫描文件
        files = self.scan_files()
        self.logger.info(f"扫描到 {len(files)} 个文件")
        
        # 分析文件
        self.analyze_files(files)
        self.logger.info(f"识别到 {len(self.prefix_groups)} 个分类")
        
        # 整理文件
        self.organize_by_prefix()
        self.organize_other_files()
        
        # 生成日志
        self.save_log()
        
        # 打印摘要
        self.print_summary()
        
        self.logger.info("文件整理完成！")


def main():
    """主函数"""
    try:
        organizer = FileOrganizer()
        organizer.run()
    except Exception as e:
        logging.error(f"程序运行出错: {str(e)}")
        raise


if __name__ == "__main__":
    main()
