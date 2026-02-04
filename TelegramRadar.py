import os
import sys
import time
import json
import csv
import asyncio
from datetime import datetime, timedelta
from pathlib import Path
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich.prompt import Prompt, IntPrompt, Confirm
from rich.align import Align
from rich.columns import Columns
from rich.text import Text
from rich import box
from art import text2art
from telethon import TelegramClient, events, functions, types
from telethon.tl.types import Channel, User, UserStatusOnline, UserStatusRecently
from telethon.errors import (
    SessionPasswordNeededError,
    PhoneCodeInvalidError,
    FloodWaitError,
    AuthRestartError
)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

console = Console()

class TelegramRadar:
    def __init__(self):
        self.authorized = False
        self.current_group = "None"
        self.current_group_entity = None
        self.current_chat = None
        self.current_chat_entity = None
        self.api_id = None
        self.api_hash = None
        self.phone = None
        self.theme_color = "cyan"
        self.client = None
        self.groups = {}
        self.chats = {}
        self.participants = {}
        self.messages_log = []
        self.blocked_users = []
        self.monitoring = False
        self.me_info = {}
        self.menu_options = {
            1: "Мониторинг группы",
            2: "Статистика группы",
            3: "Статистика участников",
            4: "Экспорт данных (txt/csv/json/html)",
            5: "Добавить участников/бота",
            6: "Блокировка участников",
            7: "Управление правами",
            8: "Настройки",
            9: "Выход",
            10: "Личные чаты",
            11: "Отправить сообщение"
        }
        self.export_dir = Path("exports")
        self.export_dir.mkdir(exist_ok=True)
        self.config_file = Path("telegram_radar_config.json")

    def save_credentials(self):
        """Сохраняет API credentials в файл"""
        try:
            config = {
                "api_id": self.api_id,
                "api_hash": self.api_hash,
                "phone": self.phone
            }
            with open(self.config_file, 'w') as f:
                json.dump(config, f)
        except Exception as e:
            console.print(f"[yellow]Не удалось сохранить credentials: {e}[/yellow]")

    def load_credentials(self):
        """Загружает API credentials из файла"""
        try:
            if self.config_file.exists():
                with open(self.config_file, 'r') as f:
                    config = json.load(f)
                    self.api_id = config.get("api_id")
                    self.api_hash = config.get("api_hash")
                    self.phone = config.get("phone")
                    return True
        except Exception as e:
            console.print(f"[yellow]Не удалось загрузить credentials: {e}[/yellow]")
        return False

    def clear(self):
        os.system('cls' if os.name == 'nt' else 'clear')

    def draw_banner(self):
        ascii_art = r"""
⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀
⡀⡀⡀⡀⡀⡀⡀⡀⢀⣿⣆⡀⡀⡀⡀⡀⡀⡀⡀⡀⡀
⡀⡀⡀⡀⡀⡀⡀⡀⢀⣿⣿⣿⣆⡀⡀⡀⡀⡀⡀⡀⡀⡀
⡀⡀⡀⡀⡀⡀⡀⡀⣾⣿⣿⣿⣿⣄⡀⡀⡀⡀⡀⣾⣿⣷⡀
⡀⡀⡀⡀⡀⡀⡀⡀⣿⣿⣿⣿⣿⣿⡄⣤⣶⣿⣿⠟⠿⠋⡀
⡀⡀⡀⡀⡀⣀⣀⣀⣿⣿⣿⣿⣿⣿⣿⡌⣿⡿⠁⡀⡀⡀⡀
⡀⡀⡀⡀⡀⢹⣿⢹⣿⣿⣿⣿⣿⣿⣿⣿⡌⡀⡀⡀⡀⡀⡀
⡀⡀⡀⡀⣼⣿⣆⢿⣿⣿⣿⣿⣿⣿⣿⣿⡀⡀⡀⡀⡀⡀
⡀⡀⡀⡀⢿⣿⣿⣿⣦⢻⣿⣿⣿⣿⣿⣿⣿⣿⡀⡀⡀⡀⡀
⡀⡀⡀⡀⡀⡀⣴⠿⣶⣀⣌⠿⣿⣿⣿⣿⣿⣿⣿⡀⡀⡀⡀
⡀⡀⡀⡀⢀⣾⣿⣾⠿⠛⣿⣤⣶⡉⠙⠛⠛⠛⠋⡀⡀⡀⡀
⡀⡀⡀⣠⡿⠁⢙⣻⣿⣶⣾⠿⢿⡇⡀⡀⡀⡀⡀⡀⡀⡀⡀
⡀⡀⠰⠿⠿⠿⠛⠉⠁⡀⠉⠻⠿⠟⡀⡀⡀⡀⡀⡀⡀⡀⡀"""
        figlet_text = text2art("Telegram Radar", font="small")
        banner_content = Text.from_markup(f"[{self.theme_color}]{ascii_art}\n{figlet_text}[/{self.theme_color}]")
        banner_content.append("\ncoder - @vksmitov", style="dim")
        banner_panel = Panel(Align.center(banner_content), border_style=self.theme_color, box=box.ROUNDED, padding=(0, 1), expand=True)
        console.print(banner_panel)

    async def auth(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(Align.center(f"[bold {self.theme_color}]Доступ ограничен: Авторизация[/bold {self.theme_color}]"), border_style=self.theme_color, box=box.ROUNDED))

        session_path = Path('telegram_radar_session.session')
        credentials_path = Path('telegram_radar_credentials.json')
        
        # Попытка восстановить из существующей сессии
        if session_path.exists() and credentials_path.exists():
            console.print(f"[dim]Найдена сессия. Попытка восстановления...[/dim]")
            try:
                with open(credentials_path, 'r') as f:
                    creds = json.load(f)
                    self.api_id = creds['api_id']
                    self.api_hash = creds['api_hash']
                
                self.client = TelegramClient('telegram_radar_session', int(self.api_id), self.api_hash)
                await self.client.connect()
                if await self.client.is_user_authorized():
                    console.print(f"[bold {self.theme_color}]✓ сессия действительна.[/bold {self.theme_color}]")
                    me = await self.client.get_me()
                    self.me_info = {'first_name': me.first_name or '', 'last_name': me.last_name or '', 'username': me.username or '—', 'id': me.id, 'phone': me.phone}
                    await self._load_dialogs()
                    self.authorized = True
                    time.sleep(2)
                    return
                else:
                    console.print(f"[yellow]сессия неавторизована. требуется вход.[/yellow]")
            except Exception as e:
                console.print(f"[red]ошибка восстановления: {e}[/red]")
                time.sleep(2)

        try:
            self.api_id = Prompt.ask(f"[{self.theme_color}]API_ID[/{self.theme_color}]")
            self.api_hash = Prompt.ask(f"[{self.theme_color}]API_HASH[/{self.theme_color}]")
            self.phone = Prompt.ask(f"[{self.theme_color}]Номер телефона (+...)[/{self.theme_color}]")

            self.client = TelegramClient('telegram_radar_session', int(self.api_id), self.api_hash)
            await self.client.connect()

            if not await self.client.is_user_authorized():
                phone_code_hash = await self.client.send_code_request(self.phone)
                attempts = 3
                while attempts > 0:
                    code = Prompt.ask(f"[{self.theme_color}]код из telegram[/{self.theme_color}]")
                    try:
                        await self.client.sign_in(self.phone, code, phone_code_hash=phone_code_hash.phone_code_hash)
                        break
                    except PhoneCodeInvalidError:
                        attempts -= 1
                        console.print(f"[red]Неверный код. Осталось: {attempts}[/red]")
                        if attempts == 0:
                            console.print(f"[red]выход.[/red]")
                            sys.exit(1)
                    except SessionPasswordNeededError:
                        password = Prompt.ask(f"[{self.theme_color}]пароль 2fa (облачный)[/{self.theme_color}]", password=True)
                        await self.client.sign_in(password=password)
                        break

            me = await self.client.get_me()
            self.me_info = {'first_name': me.first_name or '', 'last_name': me.last_name or '', 'username': me.username or '—', 'id': me.id, 'phone': me.phone}

            # Сохраняем credentials для автоматического входа
            credentials_path = Path('telegram_radar_credentials.json')
            with open(credentials_path, 'w') as f:
                json.dump({'api_id': self.api_id, 'api_hash': self.api_hash}, f)
            
            await self._load_dialogs()
            self.authorized = True
            console.print(f"[bold {self.theme_color}]✓ авторизация успешна[/bold {self.theme_color}]")
            console.print(f"[dim]групп: {len(self.groups)}, чатов: {len(self.chats)}[/dim]")
            time.sleep(2)
        except KeyboardInterrupt:
            console.print(f"\n[yellow]Прервано пользователем[/yellow]")
            if self.client:
                await self.client.disconnect()
            sys.exit(0)
        except FloodWaitError as e:
            console.print(f"[bold red]FloodWait: подождите {e.seconds} секунд[/bold red]")
            time.sleep(3)
            sys.exit(1)
        except Exception as e:
            console.print(f"[bold red]ошибка: {e}[/bold red]")
            time.sleep(3)
            sys.exit(1)

    async def _load_dialogs(self):
        self.groups = {}
        self.chats = {}
        try:
            async for dialog in self.client.iter_dialogs():
                ent = dialog.entity
                if hasattr(ent, 'megagroup') and ent.megagroup:
                    self.groups[dialog.name] = {"id": ent.id, "entity": ent}
                elif isinstance(ent, User) and not ent.bot:
                    name = ent.first_name or ent.last_name or "unknown"
                    username = f"@{ent.username}" if ent.username else ""
                    self.chats[f"{name} {username}".strip()] = {"id": ent.id, "entity": ent}
        except Exception as e:
            console.print(f"[yellow]Ошибка загрузки диалогов: {e}[/yellow]")

    def make_menu_table(self):
        table = Table(show_header=False, box=None, padding=(0, 1))
        for num, text in self.menu_options.items():
            table.add_row(f"[{num}] ", f"[white]{text}[/white]")
        return table

    def make_status_panel(self):
        status = "онлайн" if self.client and self.client.is_connected() else "офлайн"
        first_name = self.me_info.get('first_name', '—')
        last_name = self.me_info.get('last_name', '')
        username = self.me_info.get('username', '—')
        full_name = f"{first_name} {last_name}".strip() if last_name else first_name

        status_text = Text.from_markup(f"""
[bold {self.theme_color}]Пользователь:[/bold {self.theme_color}] [white]{full_name} ({username})[/white]
[bold {self.theme_color}]ID:[/bold {self.theme_color}] [white]{self.me_info.get('id', 'n/a')}[/white]
[bold {self.theme_color}]Статус:[/bold {self.theme_color}] [white]{status}[/white]
[bold {self.theme_color}]Групп:[/bold {self.theme_color}] [white]{len(self.groups)}[/white]
[bold {self.theme_color}]Чаты:[/bold {self.theme_color}] [white]{len(self.chats)}[/white]
[bold {self.theme_color}]Описание:[/bold {self.theme_color}] [dim]Помните: Империя заботится о вас![/dim]
""")
        return Panel(status_text, border_style=self.theme_color, box=box.ROUNDED, padding=(1, 2))

    async def run_async(self):
        if not self.authorized:
            await self.auth()
        while True:
            try:
                self.clear()
                self.draw_banner()
                menu_panel = Panel(self.make_menu_table(), border_style=self.theme_color, box=box.ROUNDED, padding=(1, 2))
                status_panel = self.make_status_panel()
                columns_layout = Columns([menu_panel, status_panel], equal=True, expand=True)
                console.print(columns_layout)
                choice = IntPrompt.ask(f"\n[bold {self.theme_color}]$root[/bold {self.theme_color}] > ", choices=[str(i) for i in self.menu_options.keys()], show_choices=False)
                if choice == 9:
                    console.print(f"[{self.theme_color}]Выход...[/{self.theme_color}]")
                    if self.client:
                        await self.client.disconnect()
                    sys.exit(0)
                await self.handle_action(choice)
            except KeyboardInterrupt:
                time.sleep(1)

    async def handle_action(self, choice: int):
        actions = {
            1: self.monitor_group,
            2: self.group_statistics,
            3: self.participant_statistics,
            4: self.export_data,
            5: self.add_participants,
            6: self.block_participants,
            7: self.manage_permissions,
            8: self.settings,
            10: self.private_chats_menu,
            11: self.send_message_to_chat
        }
        action = actions.get(choice)
        if action:
            await action()

    async def private_chats_menu(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]личные чаты[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not self.chats:
            console.print("[red]Нет личных чатов. Обновите список в настройках.[/red]")
            Prompt.ask("\n[dim]enter[/dim]")
            return

        console.print("\n[bold]Доступные чаты:[/bold]\n")
        chat_list = list(self.chats.keys())
        for idx, name in enumerate(chat_list, 1):
            console.print(f"[{idx}] {name}")
        choice = IntPrompt.ask(f"\n[{self.theme_color}]Выберите чат (0 - назад)[/{self.theme_color}]", choices=[str(i) for i in range(len(chat_list)+1)], show_choices=False)
        if choice == 0:
            return
        self.current_chat = chat_list[choice - 1]
        self.current_chat_entity = self.chats[self.current_chat]["entity"]

        console.print("\n[bold]Действия:[/bold]")
        console.print(f"[1] Экспорт Чата")
        console.print(f"[2] Заблокировать")
        console.print(f"[3] Очистить логи")
        console.print(f"[4] Отправить Сообщение")
        act = IntPrompt.ask(f"\n[{self.theme_color}]действие[/{self.theme_color}]", choices=["1", "2", "3", "4"], show_choices=False)

        if act == 1:
            await self.export_private_chat()
        elif act == 2:
            await self.block_private_chat()
        elif act == 3:
            self.messages_log.clear()
            console.print(f"[bold green]✓ лог очищен[/bold green]")
        elif act == 4:
            text = Prompt.ask(f"[{self.theme_color}]текст[/{self.theme_color}]", default="hi world")
            if not text.strip():
                console.print("[red]Текст не может быть пустым[/red]")
                Prompt.ask("\n[dim]enter[/dim]")
                return
            final = f"[$tg_radar] {text}"
            try:
                await self.client.send_message(self.current_chat_entity, final)
                console.print(f"[bold green]✓ отправлено: {final}[/bold green]")
            except FloodWaitError as e:
                console.print(f"[red]FloodWait: подождите {e.seconds} секунд[/red]")
            except Exception as e:
                console.print(f"[red]ошибка: {e}[/red]")
        Prompt.ask("\n[dim]enter[/dim]")

    async def export_private_chat(self):
        if not self.current_chat_entity:
            return
        
        self.clear()
        console.print(Panel(f"[bold {self.theme_color}]Экспорт личного чата[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        
        console.print("\n[bold]Формат:[/bold]")
        console.print(f"[1] TXT (текстовый)")
        console.print(f"[2] JSON (данные)")
        console.print(f"[3] CSV (таблица)")
        console.print(f"[4] XLSX (Excel)")
        console.print(f"[5] HTML (веб-страница с полной историей)")
        
        fmt = IntPrompt.ask(f"\n[{self.theme_color}]выбор формата[/{self.theme_color}]", choices=["1","2","3","4","5"], show_choices=False)
        
        # Спрашиваем сколько сообщений экспортировать
        console.print("\n[bold]Количество сообщений:[/bold]")
        console.print(f"[1] Последние 100")
        console.print(f"[2] Последние 500")
        console.print(f"[3] Последние 1000")
        console.print(f"[4] Последние 5000")
        console.print(f"[5] ВСЯ ИСТОРИЯ (может быть долго)")
        
        limit_choice = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["1","2","3","4","5"], show_choices=False)
        limits = {1: 100, 2: 500, 3: 1000, 4: 5000, 5: None}
        message_limit = limits[limit_choice]
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        with console.status(f"Загрузка {'всей истории' if message_limit is None else f'{message_limit} сообщений'}..."):
            try:
                messages = []
                me = await self.client.get_me()
                my_id = me.id
                
                async for msg in self.client.iter_messages(self.current_chat_entity, limit=message_limit):
                    try:
                        sender = await msg.get_sender()
                        sender_name = sender.first_name or sender.username or "Unknown"
                        sender_id = sender.id
                        is_me = (sender_id == my_id)
                        
                        # Определяем тип сообщения
                        if msg.text:
                            content = msg.text
                            content_type = "text"
                        elif msg.photo:
                            content = "[Фотография]"
                            content_type = "photo"
                        elif msg.video:
                            content = "[Видео]"
                            content_type = "video"
                        elif msg.voice:
                            content = "[Голосовое сообщение]"
                            content_type = "voice"
                        elif msg.document:
                            content = f"[Файл: {msg.file.name if hasattr(msg, 'file') and msg.file else 'документ'}]"
                            content_type = "file"
                        elif msg.sticker:
                            content = "[Стикер]"
                            content_type = "sticker"
                        else:
                            content = "[Медиа]"
                            content_type = "media"
                        
                        messages.append({
                            'id': msg.id,
                            'date': msg.date,
                            'sender_id': sender_id,
                            'sender_name': sender_name,
                            'is_me': is_me,
                            'content': content,
                            'content_type': content_type
                        })
                    except Exception:
                        continue
                
                messages.reverse()
                
                if not messages:
                    console.print("[yellow]Нет сообщений для экспорта[/yellow]")
                    Prompt.ask("\n[dim]enter[/dim]")
                    return
                
                console.print(f"[dim]Найдено {len(messages)} сообщений. Создание файла...[/dim]")
                
                if fmt == 1:  # TXT
                    filename = self.export_dir / f"chat_{timestamp}.txt"
                    with open(filename, 'w', encoding='utf-8') as f:
                        f.write(f"═══════════════════════════════════════════════════\n")
                        f.write(f"  ИСТОРИЯ ЧАТА: {self.current_chat}\n")
                        f.write(f"═══════════════════════════════════════════════════\n")
                        f.write(f"Экспорт создан: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                        f.write(f"Всего сообщений: {len(messages)}\n")
                        f.write(f"═══════════════════════════════════════════════════\n\n")
                        
                        for msg in messages:
                            date_str = msg['date'].strftime("%Y-%m-%d %H:%M:%S")
                            sender = "Вы" if msg['is_me'] else msg['sender_name']
                            f.write(f"[{date_str}] {sender}:\n{msg['content']}\n\n")
                
                elif fmt == 2:  # JSON
                    filename = self.export_dir / f"chat_{timestamp}.json"
                    data = {
                        'chat_name': self.current_chat,
                        'export_date': datetime.now().isoformat(),
                        'total_messages': len(messages),
                        'messages': [{
                            'id': m['id'],
                            'date': m['date'].isoformat(),
                            'sender_id': m['sender_id'],
                            'sender_name': m['sender_name'],
                            'is_my_message': m['is_me'],
                            'content': m['content'],
                            'type': m['content_type']
                        } for m in messages]
                    }
                    with open(filename, 'w', encoding='utf-8') as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                
                elif fmt == 3:  # CSV
                    filename = self.export_dir / f"chat_{timestamp}.csv"
                    with open(filename, 'w', encoding='utf-8', newline='') as f:
                        writer = csv.writer(f)
                        writer.writerow(['ID', 'Дата', 'Время', 'Отправитель', 'Сообщение', 'Тип'])
                        for m in messages:
                            sender = "Вы" if m['is_me'] else m['sender_name']
                            date = m['date'].strftime("%Y-%m-%d")
                            time = m['date'].strftime("%H:%M:%S")
                            writer.writerow([m['id'], date, time, sender, m['content'], m['content_type']])
                
                elif fmt == 4:  # XLSX
                    filename = self.export_dir / f"chat_{timestamp}.xlsx"
                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "История чата"
                    
                    headers = ['ID', 'Дата', 'Время', 'Отправитель', 'Сообщение', 'Тип']
                    for col, h in enumerate(headers, 1):
                        cell = ws.cell(1, col, h)
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    
                    for row, m in enumerate(messages, 2):
                        sender = "Вы" if m['is_me'] else m['sender_name']
                        ws.cell(row, 1, m['id'])
                        ws.cell(row, 2, m['date'].strftime("%Y-%m-%d"))
                        ws.cell(row, 3, m['date'].strftime("%H:%M:%S"))
                        ws.cell(row, 4, sender)
                        ws.cell(row, 5, m['content'])
                        ws.cell(row, 6, m['content_type'])
                    
                    for col in ws.columns:
                        max_length = 0
                        column = col[0].column_letter
                        for cell in col:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        ws.column_dimensions[column].width = adjusted_width
                    
                    wb.save(filename)
                
                elif fmt == 5:  # HTML - ПОЛНАЯ ИСТОРИЯ
                    filename = self.export_dir / f"chat_{timestamp}.html"
                    
                    with open(filename, 'w', encoding='utf-8') as f:
                        f.write(f"""<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>История чата: {self.current_chat}</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: #0d1117;
            padding: 20px;
        }}
        .container {{
            max-width: 900px;
            margin: 0 auto;
            background: #161b22;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.5);
            overflow: hidden;
            border: 1px solid #30363d;
        }}
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }}
        .header h1 {{
            font-size: 2em;
            margin-bottom: 10px;
        }}
        .chat-area {{
            padding: 20px;
            max-height: 80vh;
            overflow-y: auto;
            background: #0d1117;
        }}
        .message {{
            margin-bottom: 15px;
            display: flex;
            animation: fadeIn 0.3s;
        }}
        @keyframes fadeIn {{
            from {{ opacity: 0; transform: translateY(10px); }}
            to {{ opacity: 1; transform: translateY(0); }}
        }}
        .message.sent {{
            justify-content: flex-end;
        }}
        .message.received {{
            justify-content: flex-start;
        }}
        .bubble {{
            max-width: 65%;
            padding: 10px 15px;
            border-radius: 15px;
            position: relative;
            box-shadow: 0 2px 5px rgba(0,0,0,0.3);
            border: 1px solid #30363d;
        }}
        .message.sent .bubble {{
            background: #1f6feb;
            color: white;
            border-bottom-right-radius: 5px;
        }}
        .message.received .bubble {{
            background: #21262d;
            color: #c9d1d9;
            border-bottom-left-radius: 5px;
        }}
        .sender {{
            font-weight: bold;
            color: #667eea;
            margin-bottom: 5px;
            font-size: 0.9em;
        }}
        .content {{
            word-wrap: break-word;
            white-space: pre-wrap;
            line-height: 1.4;
        }}
        .timestamp {{
            font-size: 0.75em;
            color: rgba(255,255,255,0.5);
            margin-top: 5px;
            text-align: right;
        }}
        .message.received .timestamp {{
            color: #8b949e;
        }}
        .media-tag {{
            background: #30363d;
            padding: 5px 10px;
            border-radius: 5px;
            font-style: italic;
            color: #8b949e;
        }}
        .stats {{
            background: #161b22;
            padding: 20px;
            text-align: center;
            border-top: 2px solid #30363d;
        }}
        .stats-item {{
            display: inline-block;
            margin: 0 20px;
            font-size: 0.9em;
            color: #8b949e;
        }}
        .stats-item strong {{
            color: #667eea;
            font-size: 1.2em;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>💬 {self.current_chat}</h1>
            <p style="opacity: 0.9; margin-top: 10px;">История переписки</p>
        </div>
        
        <div class="chat-area">
""")
                        
                        for msg in messages:
                            msg_class = "sent" if msg['is_me'] else "received"
                            sender_name = "Вы" if msg['is_me'] else msg['sender_name']
                            date_str = msg['date'].strftime("%d.%m.%Y %H:%M")
                            
                            is_media = msg['content_type'] != 'text'
                            content_html = f'<span class="media-tag">{msg["content"]}</span>' if is_media else msg['content']
                            
                            f.write(f"""
            <div class="message {msg_class}">
                <div class="bubble">
                    {"<div class='sender'>" + sender_name + "</div>" if not msg['is_me'] else ""}
                    <div class="content">{content_html}</div>
                    <div class="timestamp">{date_str}</div>
                </div>
            </div>
""")
                        
                        # Статистика
                        total = len(messages)
                        my_msgs = sum(1 for m in messages if m['is_me'])
                        their_msgs = total - my_msgs
                        media_count = sum(1 for m in messages if m['content_type'] != 'text')
                        
                        f.write(f"""
        </div>
        
        <div class="stats">
            <div class="stats-item">
                <strong>{total}</strong><br>
                Всего сообщений
            </div>
            <div class="stats-item">
                <strong>{my_msgs}</strong><br>
                От вас
            </div>
            <div class="stats-item">
                <strong>{their_msgs}</strong><br>
                От собеседника
            </div>
            <div class="stats-item">
                <strong>{media_count}</strong><br>
                Медиа файлов
            </div>
        </div>
        
        <div style="background: #161b22; padding: 15px; text-align: center; font-size: 0.85em; color: #8b949e; border-top: 1px solid #30363d;">
            Экспорт создан: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} • Telegram Radar
        </div>
    </div>
</body>
</html>
""")
                
                console.print(f"[bold green]✓ Экспорт завершён: {filename}[/bold green]")
                console.print(f"[dim]Экспортировано {len(messages)} сообщений[/dim]")
                
            except Exception as e:
                console.print(f"[red]Ошибка экспорта: {e}[/red]")
                import traceback
                traceback.print_exc()
        
        Prompt.ask("\n[dim]enter[/dim]")

    async def block_private_chat(self):
        if not self.current_chat_entity:
            return
        confirm = Confirm.ask(f"[yellow]заблокировать {self.current_chat}?[/yellow]")
        if not confirm:
            return
        try:
            await self.client(functions.contacts.BlockRequest(id=self.current_chat_entity))
            console.print(f"[bold red]✓ заблокирован: {self.current_chat}[/bold red]")
        except Exception as e:
            console.print(f"[red]ошибка: {e}[/red]")

    async def monitor_group(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]мониторинг группы[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        console.print(f"\n[{self.theme_color}]мониторинг: {self.current_group}[/{self.theme_color}]")
        console.print("[dim]ctrl+c — остановка[/dim]")
        self.monitoring = True

        @self.client.on(events.NewMessage(chats=self.current_group_entity))
        async def handler(event):
            if not self.monitoring:
                return
            try:
                sender = await event.get_sender()
                user = sender.first_name or sender.username or "unknown"
                ts = event.date.strftime("%H:%M:%S")
                txt = event.text or "[медиа]"
                self.messages_log.append({"time": ts, "user": user, "text": txt[:100]})
                console.print(f"[{self.theme_color}]{ts}[/{self.theme_color}] [bold]{user}[/bold]: {txt[:100]}")
            except Exception:
                pass

        try:
            while self.monitoring:
                await asyncio.sleep(1)
        except KeyboardInterrupt:
            self.monitoring = False
        finally:
            try:
                self.client.remove_event_handler(handler)
            except:
                pass
            if self.messages_log:
                self.export_monitoring_report_xlsx()
        Prompt.ask("\n[dim]enter[/dim]")

    def export_monitoring_report_xlsx(self):
        if not self.messages_log:
            return
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = self.export_dir / f"monitor_{timestamp}.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "мониторинг"
        headers = ["время", "пользователь", "текст"]
        for col, h in enumerate(headers, 1):
            c = ws.cell(1, col, h)
            c.font = Font(bold=True)
            c.fill = PatternFill(start_color="D3D3D3", fill_type="solid")
        for row, msg in enumerate(self.messages_log, 2):
            ws.cell(row, 1, msg["time"])
            ws.cell(row, 2, msg["user"])
            ws.cell(row, 3, msg["text"])
        for col in ws.columns:
            max_w = 0
            for cell in col:
                if len(str(cell.value)) > max_w:
                    max_w = len(str(cell.value))
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_w+2, 50)
        wb.save(filename)
        console.print(f"[bold green]✓ xlsx: {filename}[/bold green]")

    async def select_group(self) -> bool:
        if not self.groups:
            console.print("[red]нет групп. обновите в настройках.[/red]")
            Prompt.ask("\n[dim]enter[/dim]")
            return False
        console.print("\n[bold]группы:[/bold]\n")
        names = list(self.groups.keys())
        for i, n in enumerate(names, 1):
            console.print(f"[{i}] {n}")
        ch = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=[str(i) for i in range(1, len(names)+1)] + ["0"], show_choices=False)
        if ch == 0:
            return False
        self.current_group = names[ch-1]
        self.current_group_entity = self.groups[self.current_group]["entity"]
        return True

    async def group_statistics(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]статистика группы[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        with console.status("Загрузка данных..."):
            try:
                # Получаем полную информацию о группе
                full_chat = await self.client.get_entity(self.current_group_entity)
                participants = await self.client.get_participants(self.current_group_entity)
                
                # Подсчёт по ролям
                admins = 0
                bots = 0
                members = 0
                
                for p in participants:
                    if hasattr(p, 'bot') and p.bot:
                        bots += 1
                    elif hasattr(p, 'participant'):
                        if hasattr(p.participant, 'admin_rights') and p.participant.admin_rights:
                            admins += 1
                        else:
                            members += 1
                    else:
                        members += 1
                
                # Подсчёт сообщений
                messages_count = 0
                users_with_messages = set()
                async for msg in self.client.iter_messages(self.current_group_entity, limit=1000):
                    messages_count += 1
                    if msg.sender_id:
                        users_with_messages.add(msg.sender_id)
                
                # Информация о группе
                info_table = Table(show_header=True, box=box.ROUNDED, border_style="cyan")
                info_table.add_column("Параметр", style="cyan", width=20)
                info_table.add_column("Значение", style="white", width=50)
                
                info_table.add_row("Название", self.current_group)
                info_table.add_row("ID группы", str(full_chat.id))
                info_table.add_row("Username", f"@{full_chat.username}" if hasattr(full_chat, 'username') and full_chat.username else "—")
                info_table.add_row("Описание", (full_chat.about[:50] + "...") if hasattr(full_chat, 'about') and full_chat.about else "—")
                
                console.print(info_table)
                
                # Статистика участников
                members_table = Table(show_header=True, box=box.ROUNDED, border_style="green")
                members_table.add_column("Категория", style="cyan", width=45)
                members_table.add_column("Количество", style="green", justify="right", width=15)
                
                members_table.add_row("Всего участников", str(len(participants)))
                members_table.add_row("Администраторов", str(admins))
                members_table.add_row("Обычных участников", str(members))
                members_table.add_row("Ботов", str(bots))
                members_table.add_row("Активных (писали в последних 1000 сообщений)", str(len(users_with_messages)))
                
                console.print(members_table)
                
                # Статистика сообщений
                msg_table = Table(show_header=True, box=box.ROUNDED, border_style="yellow")
                msg_table.add_column("Параметр", style="cyan", width=30)
                msg_table.add_column("Значение", style="yellow", width=40)
                
                msg_table.add_row("Проанализировано сообщений", str(messages_count))
                msg_table.add_row("Средняя активность", f"{messages_count / len(participants):.2f} сообщений/участник" if participants else "0")
                
                console.print(msg_table)
                
            except Exception as e:
                console.print(f"[red]Ошибка: {e}[/red]")
        
        Prompt.ask("\n[dim]enter[/dim]")

    async def participant_statistics(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]статистика участников[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        with console.status("Анализ участников..."):
            try:
                participants = await self.client.get_participants(self.current_group_entity)
                
                # Создаём таблицу
                table = Table(box=box.ROUNDED, border_style=self.theme_color, show_lines=True)
                table.add_column("#", style="cyan", justify="center", width=4)
                table.add_column("Имя", style="white", justify="left", width=25)
                table.add_column("Username", style="blue", justify="left", width=20)
                table.add_column("Сообщений", style="green", justify="center", width=10)
                table.add_column("Роль", style="yellow", justify="center", width=10)
                
                # Получаем информацию о сообщениях
                message_counts = {}
                async for msg in self.client.iter_messages(self.current_group_entity, limit=1000):
                    if msg.sender_id:
                        message_counts[msg.sender_id] = message_counts.get(msg.sender_id, 0) + 1
                
                # Заполняем таблицу
                for idx, p in enumerate(participants[:10], 1):
                    name = f"{p.first_name or ''} {p.last_name or ''}".strip() or "—"
                    username = f"@{p.username}" if p.username else "—"
                    msg_count = str(message_counts.get(p.id, 0))
                    
                    # Определяем роль
                    if hasattr(p.participant, 'admin_rights') and p.participant.admin_rights:
                        role = "admin"
                    elif hasattr(p, 'bot') and p.bot:
                        role = "bot"
                    else:
                        role = "member"
                    
                    table.add_row(str(idx), name[:25], username[:20], msg_count, role)
                
                console.print(f"\n[bold]Группа:[/bold] {self.current_group}")
                console.print(f"[{self.theme_color}]Всего участников:[/{self.theme_color}] {len(participants)}\n")
                console.print(table)
                console.print(f"\n[dim]Показано первых 10 участников из {len(participants)}[/dim]")
                
            except Exception as e:
                console.print(f"[red]Ошибка: {e}[/red]")
        
        Prompt.ask("\n[dim]enter[/dim]")

    async def export_data(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]экспорт данных группы[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        console.print("\n[bold]Формат:[/bold]")
        console.print(f"[1] TXT (простой список)")
        console.print(f"[2] CSV (таблица)")
        console.print(f"[3] JSON (данные)")
        console.print(f"[4] HTML (полная статистика)")
        
        fmt = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["1","2","3","4"], show_choices=False)
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        with console.status("Сбор данных..."):
            try:
                # Получаем информацию о группе
                full_chat = await self.client.get_entity(self.current_group_entity)
                participants = await self.client.get_participants(self.current_group_entity)
                
                if not participants:
                    console.print("[yellow]Нет участников для экспорта[/yellow]")
                    Prompt.ask("\n[dim]enter[/dim]")
                    return
                
                admins = []
                members = []
                bots = []
                
                for p in participants:
                    if hasattr(p, 'bot') and p.bot:
                        bots.append(p)
                    elif hasattr(p, 'participant'):
                        if hasattr(p.participant, 'admin_rights') and p.participant.admin_rights:
                            admins.append(p)
                        else:
                            members.append(p)
                    else:
                        members.append(p)
                
                # Анализ сообщений (ВСЕ СООБЩЕНИЯ!)
                console.print("[dim]Анализ ВСЕХ сообщений группы (может занять время)...[/dim]")
                messages_count = 0
                media_count = 0
                links_count = 0
                files_count = 0
                photos_count = 0
                videos_count = 0
                voice_count = 0
                
                progress_counter = 0
                
                async for msg in self.client.iter_messages(self.current_group_entity):
                    messages_count += 1
                    progress_counter += 1
                    
                    # Показываем прогресс каждые 1000 сообщений
                    if progress_counter % 1000 == 0:
                        console.print(f"[dim]Обработано {progress_counter} сообщений...[/dim]")
                    
                    # Подсчёт медиа
                    if msg.media:
                        media_count += 1
                        if hasattr(msg.media, 'photo'):
                            photos_count += 1
                        elif hasattr(msg.media, 'document'):
                            if hasattr(msg.media.document, 'mime_type'):
                                mime = msg.media.document.mime_type
                                if 'video' in mime:
                                    videos_count += 1
                                elif 'audio' in mime or 'ogg' in mime:
                                    voice_count += 1
                                else:
                                    files_count += 1
                            else:
                                files_count += 1
                    
                    # Подсчёт ссылок
                    if msg.text and ('http://' in msg.text or 'https://' in msg.text):
                        links_count += 1
                
                console.print(f"[bold green]✓ Проанализировано {messages_count} сообщений![/bold green]")
                
                if fmt == 1:  # TXT
                    filename = self.export_dir / f"group_{timestamp}.txt"
                    with open(filename, 'w', encoding='utf-8') as f:
                        f.write(f"ЭКСПОРТ ГРУППЫ: {self.current_group}\n")
                        f.write(f"Дата экспорта: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                        f.write("=" * 70 + "\n\n")
                        
                        f.write(f"Всего участников: {len(participants)}\n")
                        f.write(f"Администраторов: {len(admins)}\n")
                        f.write(f"Обычных участников: {len(members)}\n")
                        f.write(f"Ботов: {len(bots)}\n\n")
                        
                        f.write("УЧАСТНИКИ:\n")
                        f.write("-" * 70 + "\n")
                        for p in participants:
                            name = f"{p.first_name or ''} {p.last_name or ''}".strip()
                            username = f"@{p.username}" if p.username else "—"
                            f.write(f"ID: {p.id} | {name} | {username}\n")
                
                elif fmt == 2:  # CSV
                    filename = self.export_dir / f"group_{timestamp}.csv"
                    with open(filename, 'w', encoding='utf-8', newline='') as f:
                        writer = csv.writer(f)
                        writer.writerow(['ID', 'Имя', 'Фамилия', 'Username', 'Телефон', 'Роль'])
                        for p in participants:
                            role = 'Админ' if p in admins else ('Бот' if p in bots else 'Участник')
                            writer.writerow([p.id, p.first_name or '', p.last_name or '', p.username or '', p.phone or '', role])
                
                elif fmt == 3:  # JSON
                    filename = self.export_dir / f"group_{timestamp}.json"
                    data = {
                        'group_name': self.current_group,
                        'group_id': full_chat.id,
                        'export_date': datetime.now().isoformat(),
                        'statistics': {
                            'total_participants': len(participants),
                            'admins': len(admins),
                            'members': len(members),
                            'bots': len(bots),
                            'messages_analyzed': messages_count,
                            'media_count': media_count,
                            'photos': photos_count,
                            'videos': videos_count,
                            'voice_messages': voice_count,
                            'files': files_count,
                            'links': links_count
                        },
                        'participants': [{
                            'id': p.id,
                            'first_name': p.first_name or '',
                            'last_name': p.last_name or '',
                            'username': p.username or '',
                            'phone': p.phone or '',
                            'role': 'admin' if p in admins else ('bot' if p in bots else 'member')
                        } for p in participants]
                    }
                    with open(filename, 'w', encoding='utf-8') as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                
                elif fmt == 4:  # HTML - ПОЛНАЯ СТАТИСТИКА
                    filename = self.export_dir / f"group_{timestamp}.html"
                    
                    # Скачиваем аватар группы
                    avatar_path = None
                    try:
                        photo = await self.client.download_profile_photo(self.current_group_entity, file=self.export_dir / f"avatar_{timestamp}.jpg")
                        if photo:
                            avatar_path = f"avatar_{timestamp}.jpg"
                    except:
                        pass
                    
                    with open(filename, 'w', encoding='utf-8') as f:
                        f.write(f"""<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Статистика группы: {self.current_group}</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: #0d1117;
            padding: 20px;
            color: #c9d1d9;
        }}
        .container {{
            max-width: 1200px;
            margin: 0 auto;
            background: #161b22;
            border-radius: 15px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.5);
            overflow: hidden;
            border: 1px solid #30363d;
        }}
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 40px;
            text-align: center;
        }}
        .header h1 {{
            font-size: 2.5em;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
        }}
        .header .avatar {{
            width: 150px;
            height: 150px;
            border-radius: 50%;
            border: 5px solid white;
            margin: 20px auto;
            display: block;
            box-shadow: 0 5px 15px rgba(0,0,0,0.5);
        }}
        .stats-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            padding: 30px;
            background: #0d1117;
        }}
        .stat-card {{
            background: linear-gradient(135deg, #1f2937 0%, #111827 100%);
            padding: 25px;
            border-radius: 10px;
            text-align: center;
            box-shadow: 0 3px 10px rgba(0,0,0,0.3);
            transition: transform 0.3s;
            border: 1px solid #30363d;
        }}
        .stat-card:hover {{
            transform: translateY(-5px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
            border-color: #667eea;
        }}
        .stat-card .number {{
            font-size: 3em;
            font-weight: bold;
            color: #667eea;
            margin: 10px 0;
        }}
        .stat-card .label {{
            font-size: 1em;
            color: #8b949e;
            text-transform: uppercase;
            letter-spacing: 1px;
        }}
        .section {{
            padding: 30px;
            border-top: 2px solid #30363d;
            background: #0d1117;
        }}
        .section h2 {{
            color: #667eea;
            margin-bottom: 20px;
            font-size: 1.8em;
            border-bottom: 3px solid #667eea;
            padding-bottom: 10px;
        }}
        table {{
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
        }}
        th {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 15px;
            text-align: left;
            font-weight: 600;
        }}
        td {{
            padding: 12px 15px;
            border-bottom: 1px solid #30363d;
            color: #c9d1d9;
        }}
        tr:hover {{
            background: #161b22;
        }}
        .role-badge {{
            display: inline-block;
            padding: 5px 12px;
            border-radius: 20px;
            font-size: 0.85em;
            font-weight: 600;
        }}
        .role-admin {{ background: #ff6b6b; color: white; }}
        .role-member {{ background: #4ecdc4; color: white; }}
        .role-bot {{ background: #ffd93d; color: #333; }}
        .footer {{
            background: #161b22;
            padding: 20px;
            text-align: center;
            color: #8b949e;
            font-size: 0.9em;
            border-top: 1px solid #30363d;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 {self.current_group}</h1>
            {"<img class='avatar' src='" + avatar_path + "' alt='Аватар группы'>" if avatar_path else "<div style='height: 50px;'></div>"}
            <p style="opacity: 0.9; margin-top: 10px;">ID: {full_chat.id}</p>
            <p style="opacity: 0.9;">{"@" + full_chat.username if hasattr(full_chat, 'username') and full_chat.username else "Нет username"}</p>
        </div>
        
        <div class="stats-grid">
            <div class="stat-card">
                <div class="label">👥 Всего участников</div>
                <div class="number">{len(participants)}</div>
            </div>
            <div class="stat-card">
                <div class="label">👑 Администраторов</div>
                <div class="number">{len(admins)}</div>
            </div>
            <div class="stat-card">
                <div class="label">💬 Сообщений</div>
                <div class="number">{messages_count}</div>
            </div>
            <div class="stat-card">
                <div class="label">📎 Медиа файлов</div>
                <div class="number">{media_count}</div>
            </div>
            <div class="stat-card">
                <div class="label">📸 Фотографий</div>
                <div class="number">{photos_count}</div>
            </div>
            <div class="stat-card">
                <div class="label">🎥 Видео</div>
                <div class="number">{videos_count}</div>
            </div>
            <div class="stat-card">
                <div class="label">🔗 Ссылок</div>
                <div class="number">{links_count}</div>
            </div>
            <div class="stat-card">
                <div class="label">📁 Файлов</div>
                <div class="number">{files_count}</div>
            </div>
        </div>
""")
                        
                        # Администраторы
                        if admins:
                            f.write("""
        <div class="section">
            <h2>👑 Администраторы</h2>
            <table>
                <thead>
                    <tr>
                        <th>ID</th>
                        <th>Имя</th>
                        <th>Username</th>
                        <th>Роль</th>
                    </tr>
                </thead>
                <tbody>
""")
                            for admin in admins:
                                name = f"{admin.first_name or ''} {admin.last_name or ''}".strip() or "Без имени"
                                username = f"@{admin.username}" if admin.username else "—"
                                f.write(f"""
                    <tr>
                        <td>{admin.id}</td>
                        <td>{name}</td>
                        <td>{username}</td>
                        <td><span class="role-badge role-admin">Администратор</span></td>
                    </tr>
""")
                            f.write("""
                </tbody>
            </table>
        </div>
""")
                        
                        # Все участники
                        f.write("""
        <div class="section">
            <h2>👥 Все участники</h2>
            <table>
                <thead>
                    <tr>
                        <th>№</th>
                        <th>ID</th>
                        <th>Имя</th>
                        <th>Username</th>
                        <th>Роль</th>
                    </tr>
                </thead>
                <tbody>
""")
                        for idx, p in enumerate(participants, 1):
                            name = f"{p.first_name or ''} {p.last_name or ''}".strip() or "Без имени"
                            username = f"@{p.username}" if p.username else "—"
                            if p in admins:
                                role = '<span class="role-badge role-admin">Админ</span>'
                            elif p in bots:
                                role = '<span class="role-badge role-bot">Бот</span>'
                            else:
                                role = '<span class="role-badge role-member">Участник</span>'
                            
                            f.write(f"""
                    <tr>
                        <td>{idx}</td>
                        <td>{p.id}</td>
                        <td>{name}</td>
                        <td>{username}</td>
                        <td>{role}</td>
                    </tr>
""")
                        
                        f.write(f"""
                </tbody>
            </table>
        </div>
        
        <div class="footer">
            <p>Экспорт создан: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
            <p>Telegram Radar by @vksmitov</p>
        </div>
    </div>
</body>
</html>
""")
                
                console.print(f"[bold green]✓ Экспорт: {filename}[/bold green]")
            except Exception as e:
                console.print(f"[red]Ошибка: {e}[/red]")
                import traceback
                traceback.print_exc()
        
        Prompt.ask("\n[dim]enter[/dim]")

    async def add_participants(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]добавление участников[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        console.print("\n[bold]Способ добавления:[/bold]")
        console.print(f"[1] По username")
        console.print(f"[2] По ID")
        console.print(f"[3] По номеру телефона")
        console.print(f"[0] Назад")
        
        choice = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["0","1","2","3"], show_choices=False)
        
        if choice == 0:
            return
        
        users_to_add = []
        
        if choice == 1:  # Username
            console.print("\n[dim]Введите username (с @ или без). Несколько через запятую.[/dim]")
            usernames = Prompt.ask(f"[{self.theme_color}]username[/{self.theme_color}]")
            for username in usernames.split(','):
                username = username.strip().lstrip('@')
                if username:
                    users_to_add.append(username)
        
        elif choice == 2:  # ID
            console.print("\n[dim]Введите ID пользователя. Несколько через запятую.[/dim]")
            ids = Prompt.ask(f"[{self.theme_color}]ID[/{self.theme_color}]")
            for user_id in ids.split(','):
                user_id = user_id.strip()
                if user_id.isdigit():
                    users_to_add.append(int(user_id))
        
        elif choice == 3:  # Телефон
            console.print("\n[dim]Введите номер телефона (+79...). Несколько через запятую.[/dim]")
            phones = Prompt.ask(f"[{self.theme_color}]телефон[/{self.theme_color}]")
            for phone in phones.split(','):
                phone = phone.strip()
                if phone:
                    users_to_add.append(phone)
        
        if not users_to_add:
            console.print("[red]Не указаны пользователи[/red]")
            Prompt.ask("\n[dim]enter[/dim]")
            return
        
        console.print(f"\n[dim]Будет добавлено: {len(users_to_add)} пользователей[/dim]")
        if not Confirm.ask(f"[yellow]Продолжить?[/yellow]"):
            return
        
        added = 0
        failed = 0
        
        with console.status("Добавление участников..."):
            for user in users_to_add:
                try:
                    await self.client(functions.channels.InviteToChannelRequest(
                        channel=self.current_group_entity,
                        users=[user]
                    ))
                    added += 1
                    console.print(f"[green]✓ Добавлен: {user}[/green]")
                    await asyncio.sleep(2)  # Задержка против флуда
                except FloodWaitError as e:
                    console.print(f"[red]FloodWait: подождите {e.seconds} секунд[/red]")
                    await asyncio.sleep(e.seconds)
                except Exception as e:
                    failed += 1
                    console.print(f"[red]✗ Ошибка для {user}: {str(e)[:50]}[/red]")
        
        console.print(f"\n[bold]Итого:[/bold]")
        console.print(f"[green]Добавлено: {added}[/green]")
        console.print(f"[red]Ошибок: {failed}[/red]")
        Prompt.ask("\n[dim]enter[/dim]")

    async def block_participants(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]блокировка участников[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        console.print("\n[bold]Действие:[/bold]")
        console.print(f"[1] Удалить из группы (kick)")
        console.print(f"[2] Забанить (ban)")
        console.print(f"[3] Показать список забаненных")
        console.print(f"[0] Назад")
        
        action = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["0","1","2","3"], show_choices=False)
        
        if action == 0:
            return
        
        if action == 3:  # Показать забаненных
            try:
                with console.status("Загрузка списка..."):
                    banned = await self.client(functions.channels.GetParticipantsRequest(
                        channel=self.current_group_entity,
                        filter=types.ChannelParticipantsKicked(),
                        offset=0,
                        limit=100,
                        hash=0
                    ))
                
                if not banned.users:
                    console.print("[yellow]Нет забаненных пользователей[/yellow]")
                else:
                    console.print(f"\n[bold]Забанено: {len(banned.users)}[/bold]\n")
                    table = Table(show_header=True, box=box.ROUNDED)
                    table.add_column("ID", style="cyan")
                    table.add_column("Имя", style="white")
                    table.add_column("Username", style="yellow")
                    
                    for user in banned.users:
                        name = f"{user.first_name or ''} {user.last_name or ''}".strip() or "—"
                        username = f"@{user.username}" if user.username else "—"
                        table.add_row(str(user.id), name, username)
                    
                    console.print(table)
            except Exception as e:
                console.print(f"[red]Ошибка: {e}[/red]")
            
            Prompt.ask("\n[dim]enter[/dim]")
            return
        
        # Для kick и ban
        console.print("\n[bold]Способ указания:[/bold]")
        console.print(f"[1] По username")
        console.print(f"[2] По ID")
        
        method = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["1","2"], show_choices=False)
        
        users_to_process = []
        
        if method == 1:  # Username
            console.print("\n[dim]Введите username (с @ или без). Несколько через запятую.[/dim]")
            usernames = Prompt.ask(f"[{self.theme_color}]username[/{self.theme_color}]")
            for username in usernames.split(','):
                username = username.strip().lstrip('@')
                if username:
                    users_to_process.append(username)
        
        elif method == 2:  # ID
            console.print("\n[dim]Введите ID пользователя. Несколько через запятую.[/dim]")
            ids = Prompt.ask(f"[{self.theme_color}]ID[/{self.theme_color}]")
            for user_id in ids.split(','):
                user_id = user_id.strip()
                if user_id.isdigit():
                    users_to_process.append(int(user_id))
        
        if not users_to_process:
            console.print("[red]Не указаны пользователи[/red]")
            Prompt.ask("\n[dim]enter[/dim]")
            return
        
        action_text = "удалить" if action == 1 else "забанить"
        console.print(f"\n[dim]Будет {action_text}: {len(users_to_process)} пользователей[/dim]")
        if not Confirm.ask(f"[yellow]Вы уверены?[/yellow]"):
            return
        
        success = 0
        failed = 0
        
        with console.status(f"{action_text.capitalize()}..."):
            for user in users_to_process:
                try:
                    if action == 1:  # Kick
                        await self.client(functions.channels.EditBannedRequest(
                            channel=self.current_group_entity,
                            participant=user,
                            banned_rights=types.ChatBannedRights(
                                until_date=None,
                                view_messages=True
                            )
                        ))
                        # Сразу разбаним чтобы просто выкинуть
                        await self.client(functions.channels.EditBannedRequest(
                            channel=self.current_group_entity,
                            participant=user,
                            banned_rights=types.ChatBannedRights(
                                until_date=None,
                                view_messages=False
                            )
                        ))
                    else:  # Ban
                        await self.client(functions.channels.EditBannedRequest(
                            channel=self.current_group_entity,
                            participant=user,
                            banned_rights=types.ChatBannedRights(
                                until_date=None,
                                view_messages=True,
                                send_messages=True,
                                send_media=True
                            )
                        ))
                    
                    success += 1
                    console.print(f"[green]✓ {action_text.capitalize()}: {user}[/green]")
                    await asyncio.sleep(1)  # Задержка
                except FloodWaitError as e:
                    console.print(f"[red]FloodWait: подождите {e.seconds} секунд[/red]")
                    await asyncio.sleep(e.seconds)
                except Exception as e:
                    failed += 1
                    console.print(f"[red]✗ Ошибка для {user}: {str(e)[:50]}[/red]")
        
        console.print(f"\n[bold]Итого:[/bold]")
        console.print(f"[green]Успешно: {success}[/green]")
        console.print(f"[red]Ошибок: {failed}[/red]")
        Prompt.ask("\n[dim]enter[/dim]")

    async def manage_permissions(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]управление правами[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        if not await self.select_group():
            return
        
        console.print("\n[bold]Действие:[/bold]")
        console.print(f"[1] Назначить администратором")
        console.print(f"[2] Снять права администратора")
        console.print(f"[3] Ограничить права участника")
        console.print(f"[4] Снять ограничения")
        console.print(f"[0] Назад")
        
        action = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["0","1","2","3","4"], show_choices=False)
        
        if action == 0:
            return
        
        # Получаем пользователя
        console.print("\n[bold]Способ указания:[/bold]")
        console.print(f"[1] По username")
        console.print(f"[2] По ID")
        
        method = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["1","2"], show_choices=False)
        
        if method == 1:
            username = Prompt.ask(f"[{self.theme_color}]username (с @ или без)[/{self.theme_color}]")
            user = username.strip().lstrip('@')
        else:
            user_id = Prompt.ask(f"[{self.theme_color}]ID пользователя[/{self.theme_color}]")
            user = int(user_id)
        
        try:
            if action == 1:  # Назначить админом
                console.print("\n[bold]Права администратора:[/bold]")
                console.print("[dim]Оставьте пустым для полных прав или выберите:[/dim]")
                
                full_rights = Confirm.ask("[yellow]Дать полные права?[/yellow]", default=True)
                
                if full_rights:
                    admin_rights = types.ChatAdminRights(
                        change_info=True,
                        post_messages=True,
                        edit_messages=True,
                        delete_messages=True,
                        ban_users=True,
                        invite_users=True,
                        pin_messages=True,
                        add_admins=True,
                        manage_call=True
                    )
                else:
                    console.print("\n[dim]Выберите права (y/n):[/dim]")
                    admin_rights = types.ChatAdminRights(
                        change_info=Confirm.ask("Изменять информацию о группе?"),
                        post_messages=Confirm.ask("Отправлять сообщения?"),
                        edit_messages=Confirm.ask("Редактировать сообщения?"),
                        delete_messages=Confirm.ask("Удалять сообщения?"),
                        ban_users=Confirm.ask("Банить пользователей?"),
                        invite_users=Confirm.ask("Приглашать пользователей?"),
                        pin_messages=Confirm.ask("Закреплять сообщения?"),
                        add_admins=Confirm.ask("Назначать админов?"),
                        manage_call=Confirm.ask("Управлять звонками?")
                    )
                
                rank = Prompt.ask(f"[{self.theme_color}]Должность (необязательно)[/{self.theme_color}]", default="")
                
                await self.client(functions.channels.EditAdminRequest(
                    channel=self.current_group_entity,
                    user_id=user,
                    admin_rights=admin_rights,
                    rank=rank
                ))
                console.print(f"[bold green]✓ {user} назначен администратором[/bold green]")
            
            elif action == 2:  # Снять права админа
                await self.client(functions.channels.EditAdminRequest(
                    channel=self.current_group_entity,
                    user_id=user,
                    admin_rights=types.ChatAdminRights(),
                    rank=""
                ))
                console.print(f"[bold green]✓ Права администратора сняты с {user}[/bold green]")
            
            elif action == 3:  # Ограничить
                console.print("\n[bold]Ограничения:[/bold]")
                console.print("[dim]Выберите что запретить (y/n):[/dim]")
                
                banned_rights = types.ChatBannedRights(
                    until_date=None,
                    view_messages=False,
                    send_messages=Confirm.ask("Запретить отправку сообщений?"),
                    send_media=Confirm.ask("Запретить отправку медиа?"),
                    send_stickers=Confirm.ask("Запретить стикеры?"),
                    send_gifs=Confirm.ask("Запретить GIF?"),
                    send_games=Confirm.ask("Запретить игры?"),
                    send_inline=Confirm.ask("Запретить inline ботов?"),
                    embed_links=Confirm.ask("Запретить ссылки?"),
                    send_polls=Confirm.ask("Запретить опросы?"),
                    change_info=Confirm.ask("Запретить изменение инфо?"),
                    invite_users=Confirm.ask("Запретить приглашение?"),
                    pin_messages=Confirm.ask("Запретить закрепление?")
                )
                
                await self.client(functions.channels.EditBannedRequest(
                    channel=self.current_group_entity,
                    participant=user,
                    banned_rights=banned_rights
                ))
                console.print(f"[bold green]✓ Ограничения применены к {user}[/bold green]")
            
            elif action == 4:  # Снять ограничения
                await self.client(functions.channels.EditBannedRequest(
                    channel=self.current_group_entity,
                    participant=user,
                    banned_rights=types.ChatBannedRights(
                        until_date=None
                    )
                ))
                console.print(f"[bold green]✓ Ограничения сняты с {user}[/bold green]")
        
        except Exception as e:
            console.print(f"[red]Ошибка: {e}[/red]")
        
        Prompt.ask("\n[dim]enter[/dim]")

    async def settings(self):
        self.clear()
        self.draw_banner()
        console.print(Panel(f"[bold {self.theme_color}]настройки[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        console.print("\n[bold]опции:[/bold]")
        console.print(f"[1] Смена темы программы")
        console.print(f"[2] Обновить диалоги")
        console.print(f"[3] Выбор группы")
        console.print(f"[4] Инфо о сессии")
        console.print(f"[5] Назад")
        ch = IntPrompt.ask(f"\n[{self.theme_color}]выбор[/{self.theme_color}]", choices=["1","2","3","4","5"], show_choices=False)
        if ch == 1:
            colors = {1:"cyan",2:"green",3:"magenta",4:"yellow",5:"red",6:"blue",7:"bright_cyan",8:"bright_green",9:"white"}
            for k,v in colors.items():
                console.print(f"[{k}] [{v}]{v}[/{v}]")
            c = IntPrompt.ask("", choices=list(map(str, colors.keys())), show_choices=False)
            self.theme_color = colors[c]
            console.print(f"[bold green]✓ цвет: {self.theme_color}[/bold green]")
        elif ch == 2:
            with console.status("обновление..."):
                await self._load_dialogs()
            console.print(f"[bold green]✓ групп: {len(self.groups)}, чатов: {len(self.chats)}[/bold green]")
        elif ch == 3:
            await self.select_group()
        elif ch == 4:
            me = await self.client.get_me()
            console.print(f"\nимя: {me.first_name} {me.last_name or ''}\nid: {me.id}\nusername: @{me.username or '—'}")
        if ch != 5:
            Prompt.ask("\n[dim]enter[/dim]")

    async def send_message_to_chat(self):
        self.clear()
        console.print(Panel(f"[bold {self.theme_color}]отправка сообщения[/bold {self.theme_color}]", border_style=self.theme_color, box=box.ROUNDED))
        console.print("\n[bold]тип:[/bold]")
        console.print(f"[1] Группа")
        console.print(f"[2] Личный Чат")
        t = IntPrompt.ask("", choices=["1","2"], show_choices=False)
        entity = None
        if t == 1:
            if not await self.select_group(): return
            entity = self.current_group_entity
        else:
            if not self.chats:
                console.print("[red]Нет личных чатов.[/red]")
                Prompt.ask("\n[dim]enter[/dim]")
                return
            names = list(self.chats.keys())
            for i,n in enumerate(names,1):
                console.print(f"[{i}] {n}")
            ch = IntPrompt.ask("", choices=[str(i) for i in range(1,len(names)+1)]+["0"], show_choices=False)
            if ch == 0: return
            entity = self.chats[names[ch-1]]["entity"]
        text = Prompt.ask(f"[{self.theme_color}]текст[/{self.theme_color}]", default="hi world")
        if not text.strip():
            console.print("[red]Текст не может быть пустым[/red]")
            Prompt.ask("\n[dim]enter[/dim]")
            return
        msg = f"[$tg_radar] {text}"
        try:
            await self.client.send_message(entity, msg)
            console.print(f"[bold green]✓ Отправлено[/bold green]")
        except FloodWaitError as e:
            console.print(f"[red]FloodWait: подождите {e.seconds} секунд[/red]")
        except Exception as e:
            console.print(f"[red]ошибка: {e}[/red]")
        Prompt.ask("\n[dim]enter[/dim]")

    def run(self):
        try:
            asyncio.run(self.run_async())
        except KeyboardInterrupt:
            console.print(f"\n[{self.theme_color}]завершено.[/{self.theme_color}]")
            sys.exit(0)

if __name__ == "__main__":
    try:
        radar = TelegramRadar()
        radar.run()
    except Exception as e:
        console.print(f"\n[bold red]ошибка: {e}[/bold red]")
        sys.exit(1)