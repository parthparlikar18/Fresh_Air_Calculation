#!/usr/bin/env python3
"""
Fresh Air Calculation Tool for HVAC Design

A Python-based calculation tool for creating input sheets for heat-load & cooling load
calculation of buildings. The features of this tool are as follows:
1. Fresh air requirement in building/room can be calculated based on pressurization
   requirement, Air change per hour (ACPH), ASHRAE 62.1, Local standard (flow rate
   per area or flow rate per person)
2. The input requirement for heat load calculation is furnished in an excel file.
3. Calculation of roof, false ceiling and flooring area is performed based on
   coefficients which are attributes of the dimension of the room.
4. A directory of door and windows can be built to calculate leakage through them
   and infiltration.
"""

import os
import numpy as np
import pandas as pd
import xlsxwriter


# Leakage coefficient database based on type of construction
WALL_LEAKAGE_COEFFICIENTS = {
    'Wall_Tightness': ['Tight', 'Average', 'Loose', 'V.Loose'],
    'Area Ratio': [5.0E-5, 1.7E-4, 3.5E-4, 1.2E-3]
}

FLOOR_LEAKAGE_COEFFICIENTS = {
    'Floor_Tightness': ['Tight', 'Average', 'Loose'],
    'Area Ratio': [6.6E-6, 5.2E-5, 1.7E-4]
}


def get_ashrae_file_path():
    """Get the path to the ASHRAE 62.1 excel file."""
    # First check if it exists in the current directory
    current_dir = os.path.dirname(os.path.abspath(__file__))
    ashrae_file = os.path.join(current_dir, 'Ashrae_62.1.xlsx')

    if os.path.exists(ashrae_file):
        return ashrae_file
    else:
        print(f"Warning: Ashrae_62.1.xlsx not found in {current_dir}")
        print("Please enter the full path to Ashrae_62.1.xlsx:")
        return input().strip()


def display_leakage_tables():
    """Display wall and floor tightness tables."""
    lw_coeff = pd.DataFrame(WALL_LEAKAGE_COEFFICIENTS)
    lf_coeff = pd.DataFrame(FLOOR_LEAKAGE_COEFFICIENTS)

    print('Wall Tightness Table')
    print(lw_coeff)
    print('\nFloor & Roof Tightness Table')
    print(lf_coeff)

    return lw_coeff, lf_coeff


def get_yes_no_input(prompt):
    """Get yes/no input from user."""
    print(prompt)
    response = input().strip().lower()
    return response


def get_calculation_criteria():
    """Get the criteria for fresh air calculation."""
    print('\nSelect the following criteria for fresh air calculation:')

    print('Pressurization (yes/no):')
    pressurization = get_yes_no_input('')

    print('Air change per hour (yes/no):')
    acph = get_yes_no_input('')

    print('Ashrae 62.1 (yes/no):')
    ashrae = get_yes_no_input('')

    print('Local Standard (yes/no):')
    local_standard = get_yes_no_input('')

    return pressurization, acph, ashrae, local_standard


def create_door_database():
    """Create door database with types, dimensions, and areas."""
    door_type = []
    door_height = []
    door_width = []
    door_area = []
    door_perimeter = []

    print('Enter the types of door in building')
    d_type_num = int(input())

    for num in range(0, d_type_num):
        print('Enter the type of door (SD for Single Door, DD for Double Door):')
        d_type = input().strip().upper()

        print('Enter the height of door (m):')
        d_h = float(input())

        print('Enter the width of door (m):')
        d_w = float(input())

        d_a = d_w * d_h

        if d_type == 'SD':
            d_p = 2 * (d_h + d_w)
        elif d_type == 'DD':
            d_p = 2 * (d_h + d_w) + d_h
        else:
            d_p = 2 * (d_h + d_w)  # Default calculation

        door_perimeter.append(d_p)
        door_type.append(d_type)
        door_height.append(d_h)
        door_width.append(d_w)
        door_area.append(d_a)

    print(door_type, door_height, door_width, door_perimeter)
    door_data = {
        'Type': door_type,
        'Height': door_height,
        'Width': door_width,
        'Area': door_area,
        'Perimeter': door_perimeter
    }
    door_df = pd.DataFrame(door_data)
    print(door_df)

    return door_df


def get_discharge_coefficients():
    """Get discharge coefficients for pressurization calculations."""
    print('Enter the wall tightness of the building (Tight/Average/Loose/V.Loose):')
    ao = str(input()).strip()

    print('Enter the discharge coefficient of walls:')
    cw = float(input())

    print('Enter the discharge coefficient of doors:')
    cd = float(input())

    return ao, cw, cd


def calculate_door_leakage(door_df, room_name, d_gap, cd, pr):
    """Calculate door leakage for a room."""
    tot_dl = []

    print(f'Enter the number for each type of door in {room_name}')
    d_no = list(map(int, input().split()))
    print(d_no)

    for no in d_no:
        print(f'Enter the type of door in {room_name}:')
        t = input().strip().upper()

        d_p = float(door_df.query('Type == @t')['Perimeter'])
        d_lv = round(no * d_gap * d_p * cd * (((2 * pr) / 1.2) ** 0.5) * 3600, 2)

        print(f'The total leakage door area for {t} is: {d_lv}')
        tot_dl.append(d_lv)
        print('\n')
        print(tot_dl)

    tot_dlv = sum(tot_dl)
    return tot_dlv


def calculate_wall_leakage(lw_coeff, ao, cw, exp_wall, pr):
    """Calculate wall leakage."""
    area_ratio_for_wall = float(lw_coeff.query('Wall_Tightness == @ao')['Area Ratio'])
    w_l = round(3600 * cw * exp_wall * area_ratio_for_wall * (((2 * pr) / 1.2) ** 0.5), 2)
    return w_l


def calculate_roof_floor_leakage(lf_coeff, ao, cw, area, pr):
    """Calculate roof or floor leakage."""
    area_ratio_for_r_f = float(lf_coeff.query('Floor_Tightness == @ao')['Area Ratio'])
    leakage = round(3600 * cw * area * area_ratio_for_r_f * (((2 * pr) / 1.2) ** 0.5), 2)
    return leakage


def calculate_acph_fresh_air(aph, volume):
    """Calculate fresh air based on Air Changes Per Hour."""
    fa_acph = round((aph * volume) / 3.6, 2)
    return fa_acph


def calculate_ashrae_fresh_air(ashrae_file_path, room_category, no_of_occupants, area):
    """Calculate fresh air based on ASHRAE 62.1."""
    table_62 = pd.read_excel(ashrae_file_path)
    rp = float(table_62.query('Occupancy_Category == @room_category')['Rp_L/s.person'])
    ra = float(table_62.query('Occupancy_Category == @room_category')['Ra_L/s.m2'])
    fa_ashrae = (rp * no_of_occupants) + (ra * area)
    return fa_ashrae


def calculate_local_standard_fresh_air(var_1, var_2, area, volume):
    """Calculate fresh air based on local standard."""
    if var_1 == 'area':
        fa_ls = area * var_2
    elif var_1 == 'volume':
        fa_ls = volume * var_2
    else:
        try:
            var_0 = float(var_1)
            fa_ls = var_2 * var_0
        except ValueError:
            print('Invalid input for local standard calculation')
            fa_ls = 0

    return fa_ls


def process_building(building_name, pressurization, acph, ashrae, local_standard,
                     door_df, lw_coeff, lf_coeff, ao=None, cw=None, cd=None,
                     ashrae_file_path=None):
    """Process a single building and calculate fresh air requirements."""
    print(f'\n{"="*60}')
    print(f'Processing Building: {building_name}')
    print(f'{"="*60}\n')

    print('Enter the Building orientation (N-S or NE-SW):')
    building_orientation = input().strip()

    print('Enter the number of rooms:')
    rooms_no = int(input())

    # Initialize data collection lists
    room_name = []
    pressure = []
    temperature = []
    relative_humidity = []
    length = []
    width = []
    height = []
    false_height = []
    area_list = []
    volume = []
    exposed_wall = []
    roof = []
    false_flooring = []
    partition_wall = []
    partition_ceiling = []
    wall_leakage = []
    roof_leakage = []
    floor_leakage = []
    door_leakage = []
    total_leakage = []
    fresh_air_ashrae = []
    fresh_air_acph = []
    fresh_air_local_standard = []
    max_fresh_air = []
    occupancy = []
    north_wall = []
    south_wall = []
    east_wall = []
    west_wall = []
    northeast_wall = []
    southeast_wall = []
    northwest_wall = []
    southwest_wall = []
    electrical_load = []
    instrument_load = []
    lighting_load = []

    # Get room names
    for j in range(0, rooms_no):
        print(f'Enter the name of room {j}:')
        room = input().strip()
        room_name.append(room)

    print('\n')

    # Process each room
    for k in room_name:
        print(f'\n{"-"*50}')
        print(f'Processing Room: {k}')
        print(f'{"-"*50}\n')

        print('Enter the pressure of the room to be maintained (Pa):')
        pr = int(input())

        print(f'Enter the design temperature (°C) for {k}:')
        temp = int(input())

        print(f'Enter the relative humidity (%) for {k}:')
        humid = int(input())

        pressure.append(pr)
        temperature.append(temp)
        relative_humidity.append(humid)

        print(f'Enter the Length of room (m) for {k}:')
        l = float(input())

        print(f'Enter the Width of room (m) for {k}:')
        w = float(input())

        print(f'Enter the Height of room (m) for {k}:')
        h = float(input())

        print(f'Enter the False Height of room (m, enter 0 if none) for {k}:')
        f_h = float(input())

        length.append(l)
        width.append(w)
        height.append(h)
        false_height.append(f_h)

        print('Enter the number of Occupants:')
        no_of_occupants = int(input())
        occupancy.append(no_of_occupants)
        print('\n')

        # Calculate area and volume
        a = l * w
        area_list.append(a)

        if f_h == 0:
            vol = a * h
        else:
            vol = a * f_h
        volume.append(vol)

        print('\n')
        print('Roof & Floor area calculation (m²):')
        print('\n')

        # Roof calculation
        if f_h == 0:
            print('Is the roof of the room partial (yes/no):')
            if get_yes_no_input('') == 'yes':
                print('Enter the coefficient c for length:')
                c = float(input())
                print('Enter the coefficient d for width:')
                d = float(input())
                r = (c * l) * (d * w)
            else:
                r = a
            roof.append(r)
        else:
            print('Enter the ceiling partition coefficient x for length:')
            x = float(input())
            print('Enter the ceiling partition coefficient y for width:')
            y = float(input())
            c_p = (x * l) * (y * w)
            partition_ceiling.append(c_p)
            roof.append(c_p)

        # Floor calculation
        print('Is the floor of room raised (yes/no):')
        if get_yes_no_input('') == 'yes':
            if f_h != 0:
                f = c_p
            else:
                f = r
        else:
            f = 0
        false_flooring.append(f)

        # Pressurization calculations
        if pressurization == 'yes':
            print('Exposed wall calculation (m²):')
            print('Enter the coefficient a for length:')
            a_coef = float(input())
            print('Enter the coefficient b for width:')
            b_coef = float(input())

            if f_h != 0:
                exp_wall = ((a_coef * l) + (b_coef * w)) * f_h
            else:
                exp_wall = ((a_coef * l) + (b_coef * w)) * h

            exposed_wall.append(exp_wall)

            print('Door Classification and area calculation.')
            print('\n')
            print('Enter the gap of door (m):')
            d_gap = float(input())
            print('\n')

            # Calculate door leakage
            tot_dlv = calculate_door_leakage(door_df, k, d_gap, cd, pr)

            # Calculate wall leakage
            w_l = calculate_wall_leakage(lw_coeff, ao, cw, exp_wall, pr)

            # Calculate roof and floor leakage
            if f_h == 0:
                r_l = calculate_roof_floor_leakage(lf_coeff, ao, cw, r, pr)
            else:
                r_l = 0

            f_l = calculate_roof_floor_leakage(lf_coeff, ao, cw, f, pr)

            # Calculate total leakage
            fa_leakage = w_l + r_l + f_l + tot_dlv
        else:
            w_l = 0
            r_l = 0
            f_l = 0
            tot_dlv = 0
            fa_leakage = 0

        total_leakage.append(fa_leakage)
        door_leakage.append(tot_dlv)
        wall_leakage.append(w_l)
        roof_leakage.append(r_l)
        floor_leakage.append(f_l)

        # ACPH calculation
        if acph == 'yes':
            print('Enter the Air change per hour:')
            aph = float(input())
            fa_acph = calculate_acph_fresh_air(aph, vol)
        else:
            fa_acph = 0

        fresh_air_acph.append(fa_acph)

        # ASHRAE 62.1 calculation
        if ashrae == 'yes':
            print('Enter the category of room based on Ashrae 62.1 table:')
            room_category = str(input()).strip()
            fa_ashrae = calculate_ashrae_fresh_air(ashrae_file_path, room_category,
                                                   no_of_occupants, a)
        else:
            fa_ashrae = 0

        fresh_air_ashrae.append(fa_ashrae)

        # Local standard calculation
        if local_standard == 'yes':
            print('Enter "area"/"volume"/value required for fresh air calculation based on local standard:')
            var_1 = input().strip()
            print('Enter the value:')
            var_2 = float(input())
            fa_ls = calculate_local_standard_fresh_air(var_1, var_2, a, vol)
        else:
            fa_ls = 0

        fresh_air_local_standard.append(fa_ls)

        # Calculate maximum fresh air
        max_fa = max(fa_ls, fa_ashrae, fa_leakage, fa_acph)
        max_fresh_air.append(max_fa)

        # Exposed wall area calculation based on building orientation
        print('Do you want to consider false ceiling as partition for heat load calculation (yes/no):')
        var_3 = get_yes_no_input('')
        if var_3 == 'yes':
            exposed_height = f_h
        else:
            exposed_height = h

        # Partition wall area calculation
        print('Enter the length of partition wall (m):')
        var_4 = float(input())
        part_wall = var_4 * exposed_height
        partition_wall.append(part_wall)

        # Directional wall calculations
        if building_orientation == 'N-S':
            print('Enter the lengths of walls for N, E, S, W facing (space-separated):')
            var_5 = list(map(float, input().split()))
            n = var_5[0] * exposed_height
            e = var_5[1] * exposed_height
            s = var_5[2] * exposed_height
            w_wall = var_5[3] * exposed_height
        else:
            n = e = s = w_wall = 0

        if building_orientation == 'NE-SW':
            print('Enter the lengths of walls for NE, SE, NW, SW facing (space-separated):')
            var_6 = list(map(float, input().split()))
            ne = var_6[0] * exposed_height
            se = var_6[1] * exposed_height
            nw = var_6[2] * exposed_height
            sw = var_6[3] * exposed_height
        else:
            ne = se = sw = nw = 0

        north_wall.append(n)
        south_wall.append(s)
        east_wall.append(e)
        west_wall.append(w_wall)
        northeast_wall.append(ne)
        southeast_wall.append(se)
        northwest_wall.append(nw)
        southwest_wall.append(sw)

        # Heat dissipation data
        print('\n')
        print('Enter the heat dissipation of Electrical equipment (Watts):')
        el = float(input())

        print('Enter the heat dissipation of Instrumentation equipment (Watts):')
        inst = float(input())

        print('\n')
        print('Enter the lighting load (Watts):')
        light_load = float(input())

        electrical_load.append(el)
        instrument_load.append(inst)
        lighting_load.append(light_load)

    # Create DataFrame with all calculated values
    fresh_air_data = {
        'Room': room_name,
        'Room Pressure': pressure,
        'Temperature': temperature,
        'RH(%)': relative_humidity,
        'No of Occupants': occupancy,
        'Length': length,
        'Width': width,
        'Height': height,
        'False Height': false_height,
        'Room Area': area_list,
        'Room Volume': volume,
        'Roof Area': roof,
        'False Flooring Area': false_flooring,
        'Wall Leakage': wall_leakage,
        'Roof Leakage': roof_leakage,
        'Floor Leakage': floor_leakage,
        'Door Leakage': door_leakage,
        'Total Leakage': total_leakage,
        'Fresh Air (ACPH)': fresh_air_acph,
        'Fresh Air Ashrae 62.1': fresh_air_ashrae,
        'Fresh_Air_Local': fresh_air_local_standard,
        'Max Fresh Air': max_fresh_air,
        'North Wall': north_wall,
        'South Wall': south_wall,
        'East Wall': east_wall,
        'West Wall': west_wall,
        'NE Wall': northeast_wall,
        'SE Wall': southeast_wall,
        'NW Wall': northwest_wall,
        'SW Wall': southwest_wall,
        'Partition Wall': partition_wall,
        'Electrical Load': electrical_load,
        'Instrument Load': instrument_load,
        'Lighting Load': lighting_load
    }

    fa_cal = pd.DataFrame(fresh_air_data)

    return fa_cal, building_name


def save_to_excel(dataframes, building_names, output_filename='Fresh_Air_Calculation.xlsx'):
    """Save the calculated data to an Excel file."""
    writer = pd.ExcelWriter(output_filename, engine='xlsxwriter')

    for df, building_name in zip(dataframes, building_names):
        # Clean building name for sheet name (Excel has restrictions)
        sheet_name = building_name.replace(' ', '_')[:31]  # Excel max sheet name is 31 chars
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    writer.close()
    print(f'\nData successfully saved to {output_filename}')


def main():
    """Main function to run the Fresh Air Calculation tool."""
    print("Fresh Air Calculation Sheet")
    print('\n')

    # Display leakage tables
    lw_coeff, lf_coeff = display_leakage_tables()

    # Get calculation criteria
    pressurization, acph, ashrae, local_standard = get_calculation_criteria()

    # Get number of buildings
    print('\nEnter the number of Buildings:')
    no_of_buildings = int(input())
    print(f'The No of Buildings are: {no_of_buildings}')

    # Get building names
    name_of_buildings = []
    for i in range(0, no_of_buildings):
        print(f'The name of building {i}:')
        building = input().strip()
        name_of_buildings.append(building)

    print(f'The name of buildings are: {name_of_buildings}')

    # Get discharge coefficients if pressurization is enabled
    ao, cw, cd = None, None, None
    if pressurization == 'yes':
        ao, cw, cd = get_discharge_coefficients()

    # Create door database
    door_df = create_door_database()

    # Get ASHRAE file path if needed
    ashrae_file_path = None
    if ashrae == 'yes':
        ashrae_file_path = get_ashrae_file_path()

    # Process each building
    all_dataframes = []
    for building_name in name_of_buildings:
        df, bldg_name = process_building(
            building_name, pressurization, acph, ashrae, local_standard,
            door_df, lw_coeff, lf_coeff, ao, cw, cd, ashrae_file_path
        )
        all_dataframes.append(df)
        print(f'\n{"-"*60}')
        print(f'Results for {bldg_name}:')
        print(f'{"-"*60}')
        print(df)

    # Save all data to Excel
    save_to_excel(all_dataframes, name_of_buildings)

    print('\n' + '='*60)
    print('Fresh Air Calculation Complete!')
    print('='*60)


if __name__ == '__main__':
    main()
