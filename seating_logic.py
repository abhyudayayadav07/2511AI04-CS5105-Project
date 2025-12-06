#Sanand Tripathi (2511AI03) & Abhyuday Yadav (2511AI04)
#CS5101

import pandas as pd
import os
import logging
import math

# Configure Logging
logging.basicConfig(filename='execution_error.log', level=logging.ERROR, 
                    format='%(asctime)s - %(levelname)s - %(message)s')

class ExamSeatingSystem:
    def __init__(self, input_file, buffer=0, mode='dense'):
        self.input_file = input_file
        self.buffer = buffer
        self.mode = mode.lower()
        self.data = {}
        self.allocations = [] 
        
    def load_data(self):
        """Reads Excel file and cleans string data."""
        try:
            xls = pd.ExcelFile(self.input_file)
            
            # Load sheets
            self.data['timetable'] = pd.read_excel(xls, 'in_timetable')
            self.data['course_map'] = pd.read_excel(xls, 'in_course_roll_mapping')
            self.data['rooms'] = pd.read_excel(xls, 'in_room_capacity')
            self.data['student_names'] = pd.read_excel(xls, 'in_roll_name_mapping')
            
            # Clean headers and data
            for key in self.data:
                df = self.data[key]
                df.columns = df.columns.str.strip()
                for col in df.select_dtypes(['object']).columns:
                    df[col] = df[col].astype(str).str.strip()
            
            print("\n--- Data Loaded Successfully ---")
            print(f"Course Map Cols: {list(self.data['course_map'].columns)}")
            print("---------------------------------------\n")
            return True
        except Exception as e:
            print(f"Error loading data: {e}")
            return False

    def get_students_for_course(self, course_code):
        """Finds students based on your specific file structure."""
        df = self.data['course_map']
        
       
        # 1. Find the column containing 'course_code'
        course_col = next((c for c in df.columns if 'course_code' in c.lower()), None)
        # 2. Find the column containing 'rollno'
        roll_col = next((c for c in df.columns if 'rollno' in c.lower()), None)
        
        # Fallback to indices if names don't match exactly
        if not course_col: course_col = df.columns[3] # Column D
        if not roll_col: roll_col = df.columns[0]     # Column A

        # Exact match filtering
        matches = df[df[course_col].astype(str) == str(course_code).strip()]
        
        if matches.empty:
            return []
            
        return [str(x).strip() for x in matches[roll_col].tolist()]

    def check_clashes(self):
        print("Checking for clashes...")
        timetable = self.data['timetable']
        date_col = timetable.columns[0]
        clashes_found = False

        for _, row in timetable.iterrows():
            date = row[date_col]
            for session in ['Morning', 'Evening']:
                if session not in timetable.columns: continue
                val = row[session]
                if pd.isna(val) or str(val).upper() in ['NO EXAM', 'NAN', '']: continue
                
                subjects = [s.strip() for s in str(val).split(';') if s.strip()]
                student_subject_map = {}

                for sub in subjects:
                    students = self.get_students_for_course(sub)
                    for student in students:
                        if student in student_subject_map:
                            print(f"CLASH: Student {student} has {sub} and {student_subject_map[student]} on {date}")
                            clashes_found = True
                        else:
                            student_subject_map[student] = sub
        return not clashes_found

    def get_room_capacity(self, actual_capacity):
        usable = actual_capacity - self.buffer
        if usable < 0: return 0
        if self.mode == 'sparse': return usable // 2
        return usable

    def process_allocation(self):
        print("Starting allocation process...")
        timetable = self.data['timetable']
        
        
        cap_col = next((c for c in self.data['rooms'].columns if 'Exam Capacity' in c), self.data['rooms'].columns[1])
        room_no_col = self.data['rooms'].columns[0]
        
        rooms_df = self.data['rooms'].sort_values(by=cap_col, ascending=False)
        date_col = timetable.columns[0]
        
        count = 0
        for _, row in timetable.iterrows():
            # Handle Date
            date_val = row[date_col]
            date_str = date_val.strftime('%Y-%m-%d') if isinstance(date_val, pd.Timestamp) else str(date_val).split(' ')[0]
            
            for session in ['Morning', 'Evening']:
                if session not in timetable.columns: continue
                val = row[session]
                if pd.isna(val) or str(val).upper() in ['NO EXAM', 'NAN', '']: continue

                subjects = [s.strip() for s in str(val).split(';') if s.strip()]
                course_counts = []
                
                for sub in subjects:
                    stu_list = self.get_students_for_course(sub)
                    if stu_list:
                        course_counts.append({'code': sub, 'students': stu_list, 'count': len(stu_list)})
                        print(f"   > Allocating {sub}: {len(stu_list)} students")
                        count += 1
                
                course_counts.sort(key=lambda x: x['count'], reverse=True)
                
                # Allocate to rooms
                current_session_rooms = rooms_df.copy()
                current_session_rooms['Effective_Cap'] = current_session_rooms[cap_col].apply(self.get_room_capacity)
                current_session_rooms['Occupied'] = 0
                
                for course in course_counts:
                    students_to_seat = course['students']
                    for idx, room in current_session_rooms.iterrows():
                        if not students_to_seat: break
                        available = room['Effective_Cap'] - room['Occupied']
                        
                        if available > 0:
                            to_take = int(min(len(students_to_seat), available))
                            chunk = students_to_seat[:to_take]
                            students_to_seat = students_to_seat[to_take:]
                            current_session_rooms.at[idx, 'Occupied'] += to_take
                            
                            self.allocations.append({
                                'Date': date_str,
                                'Session': session,
                                'Course_Code': course['code'],
                                'Room_No': room[room_no_col],
                                'Student_Count': to_take,
                                'Roll_List': ";".join(chunk)
                            })
                    if students_to_seat:
                        print(f"Overflow: {len(students_to_seat)} students left for {course['code']}")

        if count == 0:
            print("WARNING: No students found for any courses. Check course codes in input file vs timetable.")

    def generate_outputs(self):
        print("Generating Output Files...")
        if not self.allocations:
            print("CRITICAL: No allocations to save.")
            return

        master_df = pd.DataFrame(self.allocations)
        master_df.to_excel('op_overall_seating_arrangement.xlsx', index=False)
        
        name_df = self.data['student_names']
        roll_col = name_df.columns[0]
        name_col = name_df.columns[1]

        for (date, session), group in master_df.groupby(['Date', 'Session']):
            folder_name = f"{date}_{session}"
            if not os.path.exists(folder_name): os.makedirs(folder_name)
            
            for _, row in group.iterrows():
                room = str(row['Room_No'])
                course = str(row['Course_Code'])
                filename = f"{course}_{room}.xlsx".replace('/', '_')
                filepath = os.path.join(folder_name, filename)
                
                student_data = []
                for roll in str(row['Roll_List']).split(';'):
                    roll = roll.strip()
                    name_row = name_df[name_df[roll_col].astype(str).str.strip() == roll]
                    name = name_row.iloc[0][name_col] if not name_row.empty else "Unknown Name"
                    student_data.append({'Roll_No': roll, 'Name': name, 'Signature': ''})
                
                with pd.ExcelWriter(filepath, engine='xlsxwriter') as writer:
                    wb = writer.book
                    ws = wb.add_worksheet('Sheet1')
                    ws.write(0, 0, f"Date: {date}")
                    ws.write(0, 2, f"Session: {session}")
                    ws.write(1, 0, f"Course: {course}")
                    ws.write(1, 2, f"Room: {room}")
                    pd.DataFrame(student_data).to_excel(writer, sheet_name='Sheet1', startrow=3, index=False)
                    ws.write(len(student_data)+5, 0, "Invigilator Name:")
                    ws.write(len(student_data)+5, 2, "Signature:")

        print("Processing Complete. Folders created successfully.")

if __name__ == "__main__":
    system = ExamSeatingSystem(input_file='input_data_tt.xlsx', buffer=0, mode='dense')
    if system.load_data():
        if system.check_clashes():
            system.process_allocation()
            system.generate_outputs()