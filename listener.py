# region Imported libraries
import os
import sys
import argparse
sys.stdout.reconfigure(line_buffering=True)
sys.stderr.reconfigure(line_buffering=True)
import signal
import threading
import logging
import time
import base64
import random
import requests
import pandas as pd
import pytz
from zk import ZK
from zk.exception import ZKNetworkError, ZKErrorResponse
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openpyxl.styles import Alignment, Font
from flask import Flask, request, jsonify
from flask_cors import CORS
# endregion

# This program written to support the action from X105 fingerprint devices

# Currently only support 1 fingerprint devices
# Use class abstraction if we going to support more than 1 devices

# Also we have to kept all the fingerprint ID the same from all the devices
# Since we just going to push all events to the ERP attendance service

# region Global variables
os_exit = False
device = None 
device_info_buffer = {} # Buffer for device information
punch_map = { # Device setting of punch details
	0: "Clock-in",
	1: "Clock-out",
	4: "Overtime-in",
	5: "Overtime-out",
}
punch_map_dev = { # This is direct 1:1 text from the device
	0: "Masuk",
	1: "Pulang",
	4: "LembrMsk",
	5: "LembrKlr",
}
# Triggers to stop the main loop and run the required trigger
sync_trigger = False
export_trigger = False
export_dates = None
# Web server variables
app = Flask(__name__) 
CORS(app)
# Suppress flask logging since it is unused and felt trashy
log = logging.getLogger('werkzeug')
log.disabled = True
# endregion

# region Environment setup
load_dotenv()
env_whatsapp_notifapi_key = os.getenv("WHATSAPP_NOTIFAPI_KEY")
env_whatsapp_send_export_to_number = os.getenv("WHATSAPP_SEND_EXPORT_TO_NUMBER")
env_attendance_file_service_key = os.getenv("ATTENDANCE_FILE_SERVICE_KEY")
# endregion

# region Heartbeat counter (each int values represent 10s)
def _heartbeat_rand():
	return random.randint(5, 8) * 6 # 5~8 minutes

heartbeat_trigger = False # Heartbeat trigger will run sync_device_time()
mx_hb_counter = _heartbeat_rand()
hb_counter = 0

def _heartbeat_add():
	global hb_counter, heartbeat_trigger
	if hb_counter >= mx_hb_counter:
		heartbeat_trigger = True
	hb_counter += 1

def _heartbeat_reset(rand_mxhb_counter: bool = False):
	global hb_counter, mx_hb_counter, heartbeat_trigger
	heartbeat_trigger = False
	hb_counter = 0
	if rand_mxhb_counter:
		mx_hb_counter = _heartbeat_rand()
# endregion

# region Helper function

def _is_env_valid() -> bool:
	if (env_whatsapp_notifapi_key == "" or env_whatsapp_send_export_to_number == "" or
		env_whatsapp_notifapi_key == None or env_whatsapp_send_export_to_number == None):
		return False
	return True

def _any_trigger_running() -> bool:
	return sync_trigger or export_trigger

def _is_data_stale(filename_with_ext: str) -> bool:
	return (datetime.now() - datetime.fromtimestamp(os.path.getmtime(filename_with_ext))).days > 1

def _filename_to_xlsx(plain_filename_without_ext: str) -> str:
	return f"{plain_filename_without_ext}.xlsx"

def _filename_to_txt(plain_filename_without_ext: str) -> str:
	return f"{plain_filename_without_ext}.txt"

def _get_file_ext(filename_with_ext: str) -> str: # This includes the dot
	return os.path.splitext(filename_with_ext)[1]

def _create_plain_filename(start_date: str, end_date: str) -> str:
	return f"{_create_plain_filename_prefix()}{start_date}_to_{end_date}"

# You can use this if we have 2 same device/hardware models to differiante the export documents
# return f"{device_info_buffer["name"]}_{device_info_buffer["serial_number"]}_attendance_report_"
def _create_plain_filename_prefix() -> str:
	return f"{device_info_buffer["name"]}_attendance_report_"

# endregion

# region Web-server routes
@app.route("/health", methods=["GET"])
def route_health():
	# Make exception on device error and return error status for the health routes
	# Retrying also included in here since it is downtime as well
	if device == None or device_info_buffer == {} or device_info_buffer["status"] == "Retrying to listen to fingerprint event":
		return "", 503
	return jsonify({
		"message": "ok"
	})

@app.route("/device-status", methods=["GET"])
def route_device_status():
	global device_info_buffer
	return jsonify(device_info_buffer)

@app.route("/sync-time", methods=["GET"])
def route_sync_time():
	global sync_trigger
	if _any_trigger_running():
		return jsonify({
			"message": "Another trigger is currently running, wait a while before retry",
			"status": "failed"
		}), 409
	sync_trigger = True
	return jsonify({
		"message": "Sync time is requested",
		"status": "success"
	})

@app.route('/export-attendance', methods=["GET"])
def route_export_attendance():
	global export_trigger, export_dates
	# Early return if there is already export request on process
	if export_trigger:
		return jsonify({
			"message": "Another export is already on process, wait a while before retry",
			"status": "failed"
		}), 409
	if _any_trigger_running():
		return jsonify({
			"message": "Another trigger is currently running, wait a while before retry",
			"status": "failed"
		}), 409
	# Get query parameter
	args_from = request.args.get("from")
	args_to = request.args.get("to")
	# Check for required query parameter
	if not args_from or not args_to:
		return jsonify({
			"message": "Query parameters 'from' and 'to' are required (dd-mm-yyyy)",
			"status": "failed"
		}), 400
	try: # Validate date format dd-mm-yyyy
		datetime.strptime(args_from, "%d-%m-%Y")
		datetime.strptime(args_to, "%d-%m-%Y")
	except ValueError:
		return jsonify({
			"message": "Query parameters 'from' and 'to' are required (dd-mm-yyyy)",
			"status": "failed"
		}), 400
	# Get the possible name of the output file after the process are finished
	plain_filename = _create_plain_filename(args_from, args_to)
	output_xlsx = _filename_to_xlsx(plain_filename)
	output_txt = _filename_to_txt(plain_filename)
	# Send notification to notice the requestor that the export is on-progress
	send_export_notice_via_whatsapp(plain_filename)
	# Check local cache for the requested data, re-use the data if possible, stale data beyond 1-day will be regenerated
	if os.path.exists(output_xlsx) and os.path.exists(output_txt): # Check for existing data
		if not _is_data_stale(output_xlsx) and not _is_data_stale(output_txt): # Check for staleness
			send_export_result_via_whatsapp(output_xlsx)
			send_export_result_via_whatsapp(output_txt)
			send_export_result_to_erp(output_xlsx)
			send_export_result_to_erp(output_txt)
			return jsonify({
				"message": "Export requested, please wait a while for the export to complete",
				"status": "success"
			})
	# Set global values to disable device temporary to let the exporter run
	export_trigger = True
	export_dates = (args_from, args_to) # Now use dd-mm-yyyy format instead of dd/mm/yyyy for function call
	return jsonify({
		"message": "Export requested, please wait a while for the export to complete",
		"status": "success"
	})
# endregion

def signal_handler(sig, frame):
	global os_exit
	print("\nShutting down gracefully...")
	os_exit = True
	if device:
		device.end_live_capture = True

# region Send data to external services

# With multi-threading to support high-load request
# This didn't care about the response back from the api call whatsoever
def send_event_to_erp(fingerprint_id, timestamp):
	# This nested fuction can be brought back to global scope if this is needed for some reasons
	def _send(): # Is this function being redeclared everytime?
		try:
			payload = { # This need to be explicitly cast
				"fingerprint_id": int(fingerprint_id),
				"timestamp": str(timestamp), # This is fingerprint machine time, we dont care about this one, we gonna use server time
				# Below are being used to check as limiter for valid devices
				"serial_number": str(device_info_buffer["serial_number"]), 
				"mac_address": str(device_info_buffer["mac_address"])
			}
			r = requests.post("https://api.UNSET.com/ext/fingerprint/event", json=payload, timeout=500)
			print(f"[ErpResp] Fingerprint ID: {fingerprint_id}, Status: {r.status_code} {r.reason}")
		except Exception as e:
			print(f"[ErpResp] Fingerprint ID: {fingerprint_id}, Exception: {e}")
	# Create new thread to execute the nested function
	threading.Thread(target=_send).start()

def send_export_notice_via_whatsapp(plain_filename_without_ext): # This can just be string date from/to for args
	def _send():
		try:
			# Check for the env variables and the file itself
			if not _is_env_valid():
				print("Missing environment variables")
				return
			# Send normal message
			filename_date = plain_filename_without_ext.replace(_create_plain_filename_prefix(), "").split("_to_") # Split done last in the middle, use front and back array index
			message_payload = {
				"key": str(env_whatsapp_notifapi_key),
				"phone_no": str(env_whatsapp_send_export_to_number),
				"message": str(f"Permintaan export data pada fingerprint {device_info_buffer["name"]} s/n: {device_info_buffer["serial_number"]}\nUntuk data absensi dari {filename_date[0]} s/d {filename_date[-1]} sedang diproses.\nJika tidak ada dokumen yang terkirim dalam waktu ~2 menit silakan coba lagi...")
			}
			message_response = requests.post("https://notifapi.com/send_message", json=message_payload)
			print(f"Message status (woo-wa): {message_response.status_code}")
		except:
			pass
	threading.Thread(target=_send).start()

def send_export_result_via_whatsapp(filename_with_ext):
	def _send():
		try:
			# Check for the env variables and the file itself
			if not _is_env_valid():
				print("Missing environment variables")
				return
			if not os.path.exists(filename_with_ext):
				return
			print(f"Sending export result: {filename_with_ext}")

			# Upload the file as multi-form data
			files = {"file": open(filename_with_ext, "rb")} # Apparently you need to open the file first
			upload_response = requests.post(f"https://notifapi.com/upload/{env_whatsapp_notifapi_key}", files=files)

			# Upload xlsx file to woo-wa
			print(f"Upload {filename_with_ext} status (woo-wa): {upload_response.status_code}")
			if upload_response.status_code != 200:
				return
			# Get uploaded file URL from results
			response_data = upload_response.json()
			file_url = response_data.get("results", {}).get("url")
			if not file_url:
				return
			print(f"Uploaded {filename_with_ext} (woo-wa): {file_url}")

			time.sleep(5) # Wait before do another request since sometimes it failed for no reason whatsoever

			upload_success = False
			attempt_counter = 0
			attempt_limit = 10
			while not upload_success and attempt_counter < attempt_limit:
				# Send uploaded file URL to the WhatsApp chat
				send_payload = {
					"key": str(env_whatsapp_notifapi_key),
					"phone_no": str(env_whatsapp_send_export_to_number),
					"url": str(file_url)
				}
				send_response = requests.post("https://notifapi.com/send_file_url", json=send_payload)
				print(f"Send {filename_with_ext} status (woo-wa) attempt({attempt_counter+1}/{attempt_limit}): {send_response.status_code}")
				# print(f"Send file response (woo-wa): {send_response.text}")
				if send_response.status_code == 200:
					upload_success = True
					break
				attempt_counter += 1
				time.sleep(3)

			# Send normal message as fallback to download via URL directly when send file failed
			if not upload_success:
				fallback_message_with_url = f"Pengiriman dokumen ({_get_file_ext(filename_with_ext)}) gagal, silakan download pada link berikut (aktif selama 3 hari):\n\n{file_url}"
				message_payload = {
					"key": str(env_whatsapp_notifapi_key),
					"phone_no": str(env_whatsapp_send_export_to_number),
					"message": str(fallback_message_with_url)
				}
				message_response = requests.post("https://notifapi.com/send_message", json=message_payload)
				print(f"Message status (woo-wa): {message_response.status_code}")
		except Exception as e:
			print(f"Unexpected send result error: {e}")
	threading.Thread(target=_send).start()

# This will call (post)ext/fingerprint/export from gateway (open routes)
def send_export_result_to_erp(filename_with_ext):
	def _send():
		try:
			# Check for the env variables and the file itself
			if env_attendance_file_service_key == "" or env_attendance_file_service_key == None:
				return
			# region Upload the file into ERP file-service
			# Set the payload for the request
			files = {"file": open(filename_with_ext, "rb")} # Apparently you need to open the file first
			minio_object = "attendance/fingerprint-export/" + filename_with_ext
			data = {"minio_object": minio_object}
			# Send the request to ERP file service
			upload_response = requests.post(f"https://api.UNSET.com/api/file/upload?key={env_attendance_file_service_key}", files=files, data=data)
			print(f"Upload {filename_with_ext} status (erp file-service): {upload_response.status_code}")
			if upload_response.status_code != 200:
				return
			# Next pass that result to ERP attendance service to be inserted
			send_payload = {
				"name": device_info_buffer["name"],
				"platform": device_info_buffer["platform"],
				"serial_number": device_info_buffer["serial_number"],
				"file": upload_response.json()
			}
			send_response = requests.post("https://api.UNSET.com/ext/fingerprint/export", json=send_payload)
			print(f"Send {filename_with_ext} status (erp attendance-service): {send_response.status_code}")
		except Exception as e:
				print(f"Unexpected send result error: {e}")
	threading.Thread(target=_send).start()

# endregion

# region Fingerprint device
def connect(): 
	global device
	try:
		device = zk_connection.connect()
		print("Connected to fingerprint machine!")
		return device
	except ZKNetworkError as e:
		print(f"Connection failed: {e}")
		sys.exit(1)
	except Exception as e:
		print(f"Unexpected connection error: {e}")
		sys.exit(1)

def disconnect():
	global device
	if device:
		try: # Break live capture gracefully, no idea if this even do anything since in here live capture already broken from the try-catch
			device.end_live_capture = True
			device.disconnect()
			print("Disconnected from fingerprint machine!")
		except Exception as e:
			print(f"Disconnect error: {e}")
		finally:
				device = None

def setup_device_info():
	try:
		global device_info_buffer
		device.read_sizes()
		device_info_buffer = {
			"name": device.get_device_name(),
			"serial_number": device.get_serialnumber(),
			"platform": device.get_platform(),
			"mac_address": device.get_mac(),
			"firmware": device.get_firmware_version(),
			"memory_users": f"{device.users} / {device.users_cap} ({device.users / device.users_cap * 100:.1f}% used)",
			"memory_fingerprints": f"{device.fingers} / {device.fingers_cap} ({device.fingers / device.fingers_cap * 100:.1f}% used)",
			"memory_records": f"{device.records} / {device.rec_cap} ({device.records / device.rec_cap * 100:.1f}% used)",
			"status": "Initialized",
		}
		# Base device information
		print(f"Device Name: {device_info_buffer["name"]}")
		print(f"Serial Number: {device_info_buffer["serial_number"]}")
		print(f"Platform: {device_info_buffer["platform"]}")
		print(f"MAC Address: {device_info_buffer["mac_address"]}")
		print(f"Firmware: {device_info_buffer["firmware"]}")
		# Memory information usage used/max
		print(f"Memory Users: {device_info_buffer["memory_users"]}")
		print(f"Memory Fingerprints: {device_info_buffer["memory_fingerprints"]}")
		print(f"Memory Records: {device_info_buffer["memory_records"]}")
	except Exception as e:
		print(f"Device info error: {e}")
		raise

def refresh_device_info():
	try:
		global device_info_buffer
		device.read_sizes()
		device_info_buffer["memory_users"] = f"{device.users} / {device.users_cap} ({device.users / device.users_cap * 100:.1f}% used)"
		device_info_buffer["memory_fingerprints"] = f"{device.fingers} / {device.fingers_cap} ({device.fingers / device.fingers_cap * 100:.1f}% used)"
		device_info_buffer["memory_records"] = f"{device.records} / {device.rec_cap} ({device.records / device.rec_cap * 100:.1f}% used)"
	except Exception as e:
		print(f"Device info error: {e}")
		raise

def sync_device_time(suppress_log: bool = False): # Sync to local time of Asia/Jakarta (UTC+7)
	try: 
		if not suppress_log: print("Sync device time to Asia/Jakarta (UTC+7)")
		stale_time = device.get_time()
		sync_time = datetime.now(pytz.timezone('Asia/Jakarta'))
		device.set_time(sync_time)
		if not suppress_log: print(f"(Current) {stale_time} -> (Synced) {sync_time}")
	except Exception as e:
		print(f"Sync device time error: {e}")

# Main loop to listen to verified fingerprint events
def fingerprint_event_listener():
	try:
		global device_info_buffer
		if device_info_buffer["status"] != "Heartbeat check":
			print("Listening for fingerprint events...")
		device_info_buffer["status"] = "Listening to fingerprint event"
		for attendance in device.live_capture(): # Default values for timeout is 10s
			if attendance is None:
				# On downtime it will check for trigger flags on each 10s
				if export_trigger or sync_trigger or os_exit or heartbeat_trigger: 
					device.end_live_capture = True
					device.disable_device() # Disable the device immediately
					break
				_heartbeat_add()
			if attendance: # Fingerprint validate event triggered, push to ERP endpoints
				_heartbeat_reset()
				print(f"[FpEvent] Fingerprint ID: {attendance.user_id}, Timestamp: {attendance.timestamp}")
				send_event_to_erp(attendance.user_id, attendance.timestamp)
	except ZKNetworkError as e:
		print(f"Listener connection lost: {e}")
		raise # Push exception to main thread
	except Exception as e:
		print(f"Listener error: {e}")
		raise # Push exception to main thread

def export_attendance(start_date_str, end_date_str): # Return void, parameter string of 'dd-mm-yyyy'
	print(f"Exporting attendance from {start_date_str} to {end_date_str}")
	jakarta_tz = pytz.timezone('Asia/Jakarta') # Set timezone and preare the day time
	start_date = jakarta_tz.localize(datetime.strptime(start_date_str, "%d-%m-%Y").replace(hour=0, minute=0, second=0)) # Set to 00:00:00
	end_date = jakarta_tz.localize(datetime.strptime(end_date_str, "%d-%m-%Y").replace(hour=23, minute=59, second=59)) # Set to 23:59:59
	try: 
		# Get users and create hashmap lookup since this is needed to give the entries name
		timer_start = time.time()
		users = device.get_users()
		user_map = {}
		for u in users:
			user_map[u.user_id] = u.name
		timer_end = time.time()
		duration_ms = (timer_end - timer_start) * 1000
		print(f"Function to map device.get_users() took {duration_ms:.2f}ms")
		# Get attendance entries
		attendances = device.get_attendance()
		attendance_filtered = []
		for att in attendances: # Start filtering the attendance entries
			# If directly check with this datetime without proper conversion you will get this error: can't compare offset-naive and offset-aware datetimes
			att_datetime = att.timestamp # Cast this to datetime so we can do comparation for filtering
			if att_datetime.tzinfo is None: # In-case the device save the datetime in UTC+0
				att_datetime = jakarta_tz.localize(att_datetime) # Cast it back to UTC+7
			if start_date <= att_datetime <= end_date:
				attendance_filtered.append(att)
		
		plain_filename = _create_plain_filename(start_date_str, end_date_str)

		# Export the dirty attendance report to .txt for manual resolve
		# Export this properly, maybe set something in here then write on last of keep writing in here?
		output_txt = _filename_to_txt(plain_filename)
		print(f"Total records (dirty): {len(attendance_filtered)}")

		# Get fingerprint ID from various device models appropriately
		match device_info_buffer["name"]: 
			# Main devices supported on this program
			case "X105": # Unable to sort dirty.txt nicely with att.user_id
				get_fid = lambda att: att.uid
			case "X609": # Uses att.uid as auto-increment for records
				get_fid = lambda att: att.user_id
			case _: # Default cases to use att.user_id as this is the standard for new device/hardware
				get_fid = lambda att: att.user_id

		# Sort the filtered entries properly for easy search like below: 
		# [date] [sorted fid] - punch status [timestamp]
		attendance_filtered_sorted = sorted(attendance_filtered, key=lambda att: (
			att.timestamp.date(), # Sort by date first
			get_fid(att), # Then by fingerprint ID
			att.timestamp.time() # Last by timestamp to make each of those nicely sorted
		))
		with open(output_txt, "w", encoding="utf-8") as f:
			f.write("Attendance Dirty Export\n")
			f.write(f"Range: {start_date_str} to {end_date_str}\n")
			f.write(f"Total records: {len(attendance_filtered_sorted)}\n")
			f.write("=" * 38 + "\n")
			for att in attendance_filtered_sorted:
				name = user_map.get(att.user_id, "N/A")
				punch = punch_map_dev.get(att.punch, "N/A")
				att_time = att.timestamp
				if att_time.tzinfo is None:
					att_time = jakarta_tz.localize(att_time)
				user_field = f"{name}({get_fid(att)})"
				f.write(
					f"\n{att_time.strftime('%d/%m')} {user_field} - {punch} {att_time.strftime('%H:%M')}"
				)
		print(f"Dirty attendance exported to {output_txt}")

		# Generate date range array for excel exporting
		date_list = []
		current = start_date
		while current <= end_date:
			date_list.append(current.date())
			current += timedelta(days=1)
		# Group attendance by user and date
		user_attendance = {}
		for att in attendance_filtered:
			user_id = att.user_id
			name = user_map.get(user_id, "N/A")
			if user_id not in user_attendance:
				user_attendance[user_id] = {
					'name': name,
					'uid': get_fid(att),
					'dates': {}
				}
			att_date = att.timestamp.date()
			# Create field data model
			if att_date not in user_attendance[user_id]['dates']:
				user_attendance[user_id]['dates'][att_date] = {
					'clock_in': None,
					'clock_out': None
				}
			# See global punch_map for this information
			att_time_str = att.timestamp.strftime("%H:%M")
			att_day = user_attendance[user_id]['dates'][att_date]
			if att.punch == 0: # Clock-in get the earliest entries
				if att_day['clock_in'] is None or att_time_str < att_day['clock_in']:
					att_day['clock_in'] = att_time_str
			elif att.punch == 1: # Clock-out get the latest entries
				if att_day['clock_out'] is None or att_time_str > att_day['clock_out']:
					att_day['clock_out'] = att_time_str
		# Build excel data, sort data based on the fingerprint id number
		excel_data = []
		# for user_id in sorted(user_attendance.keys()): # This sort is broken since user_id is changed into name, the proper fingerprint id is uid
		for user_id in sorted( user_attendance, key=lambda uid: int(user_attendance[uid]['uid'])): # Sort using uid since user_id is mapped to name
			user_info = user_attendance[user_id]
			row = {'Name': f"{user_info['name']}({user_info['uid']})"}
			for date in date_list:
				date_str = date.strftime("%d/%m")
				# Set clock-in/out data into the table
				if date in user_info['dates']:
					clock_in = user_info['dates'][date]['clock_in']
					clock_out = user_info['dates'][date]['clock_out']
					clock_in_text = f"{clock_in}" if clock_in else "-"
					clock_out_text = f"{clock_out}" if clock_out else "-"
					row[date_str] = f"{clock_in_text}\n{clock_out_text}"
				else: # No data exist then just put empty field
					row[date_str] = ""
			excel_data.append(row)
		# Create data frame and output path for excel file
		output_xlsx = _filename_to_xlsx(plain_filename)
		df = pd.DataFrame(excel_data)
		# Set column order: Name first, then dates
		cols = ['Name'] + [d.strftime("%d/%m") for d in date_list]
		df = df[cols]
		# Write data into excel file with proper formatting (basically data post-process)
		# df.to_excel(output_xlsx, index=False) # Plain pandas export to excel without formatting
		with pd.ExcelWriter(output_xlsx, engine='openpyxl') as writer:
			df.to_excel(writer, index=False, sheet_name='Attendance')
			worksheet = writer.sheets['Attendance']
			worksheet.freeze_panes = "A2" # Sticky header, anyting above A2 will be sticky
			for row in range(1, len(df) + 2): # Set all row heights the same
				worksheet.row_dimensions[row].height = 35
			for col in range(1, len(cols) + 1): # Set base formatting
				cell = worksheet.cell(1, col)
				if col == 1: # Header and name
					worksheet.column_dimensions[cell.column_letter].width = 25
				else: # Date
					worksheet.column_dimensions[cell.column_letter].width = 7
				# Header formatting
				cell.alignment = Alignment(horizontal='center', vertical='center')
				cell.font = Font(bold=True)
			for row in range(2, len(df) + 2): # Set data cells, +2 because header is row 1
				cell = worksheet.cell(row, 1) # Name cells
				cell.alignment = Alignment(horizontal='left', vertical='center')
				cell.font = Font(bold=True)
				for col in range(2, len(cols) + 1): # Date cells
					cell = worksheet.cell(row, col)
					cell.alignment = Alignment(horizontal='center', vertical='center', wrapText=True)
		print(f"Exported to {output_xlsx}")
		# Send the exported file into HR WhatsApp chat for now (temporary solution with third-party from woo-wa services)
		send_export_result_via_whatsapp(output_xlsx) 
		send_export_result_via_whatsapp(output_txt)
		# TODO: Post-process to upload the output_file into ERP minIO, will required open access post route on the ERP on /ext routes
		# Upload the exported file into ERP MinIO as well (so we aren't dependent to woo-wa services)
		send_export_result_to_erp(output_xlsx)
		send_export_result_to_erp(output_txt)
	except Exception as e:
		print(f"Export attendance error: {e}")
		return []
# endregion

# Since the fingerprint machine port only allow for 1 connection therefore everything need to handled properly
# If the graceful disconnect failed then we would need to restart the hardware...

def main_loop():
	global device_info_buffer, sync_trigger, export_trigger, export_dates, heartbeat_trigger
	while not os_exit:
		fingerprint_event_listener() # This exits when end_live_capture = True

		# All the state below will be called after the listener buffer are cleared
		# In here we don't need to renable the device since it will be auto-enable on the listener
		# This also minimized the loss data because of the few second down-time between states

		# Heartbeat trigger will run sync_device_time()
		if heartbeat_trigger:
			if device.is_enabled:
				device.disable_device()
			device_info_buffer["status"] = "Heartbeat check"
			sync_device_time(heartbeat_trigger)
			refresh_device_info()
			# Clean-up buffer data
			heartbeat_trigger = False
			device.free_data()
			time.sleep(3)
			# device.enable_device()
			_heartbeat_reset(True)
			continue
		# Check other states below
		if export_trigger and export_dates:
			print("Export triggered, halting device temporary...")
			if device.is_enabled:
				device.disable_device()
			device_info_buffer["status"] = f"Exporting attendance: {export_dates[0].replace("-", "/")} - {export_dates[1].replace("-", "/")}"
			export_attendance(export_dates[0], export_dates[1])
			# Clean-up buffer data
			export_trigger = False
			export_dates = None
			device.free_data()
			time.sleep(3)
			# device.enable_device()
			print("Export completed, re-enabling device...")
		if sync_trigger: 
			print("Sync time triggered, halting device temporary...")
			if device.is_enabled:
				device.disable_device()
			device_info_buffer["status"] = "Synchronizing device time"
			sync_device_time()
			# Clean-up buffer data
			heartbeat_trigger = False
			sync_trigger = False
			device.free_data()
			time.sleep(3)
			# device.enable_device()
			print("Sync time completed, re-enabling device...")
		if not os_exit:
			_heartbeat_reset(True)
			print("Restarting listener...")
			device_info_buffer["status"] = "Retrying to listen to fingerprint event"
			time.sleep(5)

def start_flask_server():
	flask_port = 4339 # Debugging port
	match device_info_buffer["serial_number"]: # Port-mapping for known devices
		case "example-sn-1":
			flask_port = 4370
		case "example-sn-2":
			flask_port = 4371
		case _:
			print("Unknown device serial number, port-mapping resolve to debugging port...")
	print(f"Starting flask server for {device_info_buffer["name"]} on port {flask_port}")
	threading.Thread(target=lambda: app.run(host="0.0.0.0", port=flask_port), daemon=True).start()

if __name__ == "__main__":
	parser = argparse.ArgumentParser()
	parser.add_argument("--ip", required=True, metavar="", help="fingerprint device IP address")
	parser.add_argument("--port", default=4370, metavar="", help="fingerprint device port (default: 4370)")
	args = parser.parse_args()
	zk_connection = ZK(args.ip, args.port)

	# Connection detail into the fingerprint device, prefer UDP socket if available to reduce the risk of ghost sessions

	# OS signal will be executed even if this application is running the main loop
	signal.signal(signal.SIGINT, signal_handler) # Direct device signal like keyboard Ctrl + C
	signal.signal(signal.SIGTERM, signal_handler) # Other application requesting termination

	try:
		if not _is_env_valid(): print("Missing environment variables, some features may fail...")
		connect()
		setup_device_info()
		sync_device_time()
		start_flask_server() # Run in different thread (to trigger stop) before running main loop
		main_loop() # Run main loop in main thread
	except Exception as e:
		print(f"Unexpected error (main thread): {e}")
	finally:
		disconnect()
