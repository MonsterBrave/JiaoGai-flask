import ctypes


def run_dll(
    dll_pth: str,
    course_id: str,
    semester_name: str,
    teacher_name: str,
    is_fine_config: str
    ):
    # Load the DLL
    dll = ctypes.cdll.LoadLibrary(dll_pth)

    # Define argument and result types
    func = dll.Run
    func.argtypes = [ctypes.c_char_p, ctypes.c_char_p, ctypes.c_char_p, ctypes.c_char_p]
    func.restype = ctypes.c_int

    course_id = course_id.encode('utf-8')
    semester_name = semester_name.encode('utf-8')
    teacher_name = teacher_name.encode('utf-8')
    is_fine_config = is_fine_config.encode('utf-8')

    res = func(course_id, semester_name, teacher_name, is_fine_config)

    return res