"""Backend chỉnh sửa Office; dùng office.py để có staging và verify trước publish.

Mỗi module cung cấp inspect(source), edit(source, staged, spec),
verify(source, output, spec); Excel bổ sung recalculate(source, staged).
Không import backend tại đây để launcher tạo file không cần dependency editing.
"""

__version__ = "0.4.0"
