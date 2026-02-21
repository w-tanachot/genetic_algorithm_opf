import time
import random
import numpy as np
import pandas as pd
import sounddevice as sd
import win32com.client
import matplotlib.pyplot as plt

# Connect to PowerWorld Simulator
simauto = win32com.client.Dispatch('pwrworld.SimulatorAuto')
simauto.UIVisible = True

case_file = r"xxx\xxx\xxx.pwb"
simauto.OpenCase(case_file)

oneline_file = r"xxx\xxx\xxx.pwd"
simauto.RunScriptCommand(f'Openoneline("{oneline_file}", "", NO, NO);')

# Initialization
simauto.RunScriptCommand('EnterMode(EDIT);')

def check_error(output, message):
    """Checks for errors in SimulatorAuto commands."""
    if output[0] != '':
        print('Error', output[0])
    elif len(output) == 2:
        return output[1]

def run_mode():
    simauto.RunScriptCommand('EnterMode(RUN);')

def run_nr():
    simauto.RunScriptCommand("SolvePowerFlow(RECTNEWT, '', '',,);")

def initialize(cir, gene, pop):
    return np.random.choice(np.arange(0, cir + 1, 10), size=(pop, gene)).tolist()

gene = 10
pop = 50
cir = 3000
exam = initialize(cir, gene, pop)

print(f"\n{'-' * 150}")
print("\nexam all\n")
print("-" * 150)
print(f"\n{exam}")
print(f"\n{'-' * 150}")

csv_file = r"xxx\xxx\xxx.csv"
df = pd.read_csv(csv_file)

gen = [df.iloc[:, 0].tolist(), df.iloc[:, 1].tolist()]
print(gen)

run_mode()

def fitness_cost(gene, pop, exam, gen):
    cost = []

    for i in range(pop):
        simauto.RunScriptCommand('RestoreState("USER","Reset to Base")')

        # Generate data
        obj = 'Gen'
        noo = 10 
        par = ['GenID', 'BusNum', 'GenMW'] 
        val = []
        cost.append(0)

        for j in range(gene):
            for k in [exam[i][j]]:
                val.extend([str(gen[0][j]), int(gen[1][j]), k])
                
        check_error(simauto.ChangeParametersMultipleElementFlatInput(obj, par, noo, val), f'Create or Update {obj} Data')
        run_nr()

        # Generator production cost
        area_params = simauto.GetParametersMultipleElement('Area', ['AreaNum', 'GenProdCost'], '')
        cost[i] += float(area_params[1][1][0])

        # Branch penalty calculation
        par = ['BusNum', 'BusNum:1', 'LineCircuit', 'LineMaxMVA', 'LineAMVA', 'CustomInteger', 'LineMaxPercent']
        sol = check_error(simauto.GetParametersMultipleElement('Branch', par, ''), 'Get Branch Parameters')
        
        branch_penalty = 0
        branch_penalty2 = 0
        if sol:
            for l in range(len(sol[1])):
                line_max_mva = float(sol[3][l])
                line_a_mva = float(sol[4][l])
                line_max_percent = float(sol[6][l])

                # Condition 1: LineMaxMVA > LineAMVA
                penalty = 1_000_000 * (line_max_mva - line_a_mva if line_max_mva > line_a_mva else 0)
                branch_penalty += penalty
                
                # Condition 2: LineMaxPercent > 85 
                penalty2 = 1_000_000 * (line_max_percent - 85 if line_max_percent > 85 else 0)
                branch_penalty2 += penalty2
        
        cost[i] += branch_penalty + branch_penalty2
        
        # Generator penalty calculation
        par = ['GenID', 'BusNum', 'GenMW', 'GenMWMax', 'GenMWMin']
        sol = check_error(simauto.GetParametersMultipleElement('Gen', par, ''), 'Get Gen Parameters')

        gen_penalty = 0
        gen_penalty2 = 0
        if sol:
            for g in range(len(sol[1])):
                gen_mw = float(sol[2][g])
                gen_mw_max = float(sol[3][g])
                gen_mw_min = float(sol[4][g])

                # Condition 3: GenMW > GenMWMax
                penalty = 10_000_000 * (gen_mw - gen_mw_max if gen_mw > gen_mw_max else 0)
                gen_penalty += penalty
                
                # Condition 4: GenMW < GenMWMin
                penalty2 = 10_000_000 * (gen_mw_min - gen_mw if gen_mw < gen_mw_min else 0)
                gen_penalty2 += penalty2
        
        cost[i] += gen_penalty + gen_penalty2

        # Bus penalty calculation
        par = ['BusNum', 'BusPUVolt']
        sol = check_error(simauto.GetParametersMultipleElement('Bus', par, ''), 'Get Bus Parameters')

        bus_penalty = 0
        bus_penalty2 = 0
        if sol:
            for b in range(len(sol[1])):
                bus_pu_volt = float(sol[1][b])

                # Condition 5: BusPUVolt > 1.05
                penalty = 20_000_000 * (bus_pu_volt - 1.05 if bus_pu_volt > 1.05 else 0)
                bus_penalty += penalty
                
                # Condition 6: BusPUVolt < 0.95
                penalty2 = 20_000_000 * (0.95 - bus_pu_volt if bus_pu_volt < 0.95 else 0)
                bus_penalty2 += penalty2

        cost[i] += bus_penalty + bus_penalty2

    return cost

pc = 0.9
pm = [0.2]
mu = 2
keep = 5
bestg = []
bestc = []
ti = 0
a = []

def shuffle_chrom(cir, gene, sel):
    """Swap positions in sel between two random selections."""
    print(f"\nBefore Cossover : {sel}")
    pos = [i for i, val in enumerate(sel) if val != 0]

    if not pos:
        return initialize(cir, gene, 1)[0]
    
    ran1 = int(np.random.randint(low=0, high=len(pos), size=1)[0])
    ran2 = int(np.random.randint(low=0, high=gene, size=1)[0])
    print(f"ran1 , ran2 = {ran1} , {ran2}")
    
    sel[pos[ran1]], sel[ran2] = sel[ran2], sel[pos[ran1]]
    print(f"Cossover Finish : {sel}\n")
    return sel

simauto.RunScriptCommand('StoreState("Reset to Base");')

iteration = 0
start = time.time()

while True:
    iteration += 1
    a.append(0)

    print(f'\niteration = {iteration}')

    if iteration != 1:
        exam = sel.copy()

    cost = fitness_cost(gene, pop, exam, gen)

    # Elitism Selection
    if iteration != 1:
        exam.extend([bestg[-1]] * keep)
        cost.extend([bestc[-1]] * keep)

    print("best chromosome = ")
    for i, chromosome in enumerate(bestg):
        print(f"{i + 1}. {chromosome} = {bestc[i]}")

    # Roulette Wheel Selection
    print("\n:::::Selection:::::")
    sel = []
    costs = []

    # Probability based on cost fitness
    pi = [1 / i if i != 0 else 0 for i in cost]
    total_pi = sum(pi)
    pi = [i / total_pi for i in pi]
    print(f"\nsumpi = {sum(pi)}")
    
    # Cumulative probability percentage
    pi = [sum(pi[:i+1]) * 100 / sum(pi) for i in range(len(pi))]
    ran = np.random.uniform(low=0, high=100, size=(pop)).tolist()
    print(f"\nrandom roulette = {ran} : count = {len(ran)}")
    
    for r in ran:
        idx = sum([1 if r > p else 0 for p in pi])
        sel.append(exam[idx])
        costs.append(cost[idx])
        
    print(f"\nselect = {sel} : count = {len(sel)}")

    # 2-Point Crossover
    print("\n:::::Crossover:::::\n")
    ran = np.random.randint(low=0, high=gene, size=(pop, 2)).tolist()
    for i in range(0, pop, 2):
        if np.random.rand(1) < pc:
            print("np.random.rand(1) < pc")
            pos_sorted = sorted(ran[i])
            p1, p2 = pos_sorted[0], pos_sorted[1]
            
            sel[i], sel[i+1] = (
                sel[i+1][:p1] + sel[i][p1:p2] + sel[i+1][p2:], 
                sel[i][:p1] + sel[i+1][p1:p2] + sel[i][p2:]
            )
            
            if sel[i] == sel[i+1]:
                print("\nsel[i] == sel[i+1]")
                shuffle_chrom(cir, gene, sel[i+1])
                a[iteration-1] += 1

    # Mutation
    print("\n:::::Mutation:::::")
    condition = (len(bestc) > 5 + ti and 
                 bestc[-6-ti:-1].count(bestc[-1]) == len(bestc[-6-ti:-1]) and 
                 len(pm) < mu + 1)
                 
    if condition:
        print("\nlen(bestc) > 5 + ti and bestc[-6-ti:-1].count(bestc[-1]) == len(bestc[-6-ti:-1]) and len(pm) < mu + 1")
        print(f"bestc = {bestc} : count = {len(bestc)}")
        print(f"bestc[-6-ti:-1] = {bestc[-6-ti:-1]} : count = {len(bestc[-6-ti:-1])}")
        
        # Increase mutation probability
        if pm[-1] == 0.8:
            if len(pm) != mu:
                pm.append(0.2)
        else:
            pm[-1] = round(pm[-1] + 0.2, 1)
            ti += 2
    else:
        print("\nnormal config")
        ti = 0
        pm = [0.2]
        
    print(f"\nti = {ti}")
    print(f"pm = {pm}\n")
    
    ran = np.random.rand(pop, len(pm)).tolist()
    pos = np.random.randint(low=0, high=gene, size=(pop, len(pm))).tolist()
    
    for i in range(pop):
        bit = [j for j in range(gene) if sel[i][j] != 0]
            
        for j in range(len(pm)):
            if ran[i][j] < pm[j]:
                if 0 <= ran[i][j] < pm[j] * 0.5:
                    print(f"random 0-1 < 0.5 (pm) chromosome ที่ {i} กลายพันธุ์ ; -")
                    if sel[i][pos[i][j]] == 0:
                        if len(bit) == 1:
                            sel[i][bit[0]] = round(sel[i][bit[0]] - round(random.uniform(1.00, 20.00), 2), 2)
                            break
                        if not all(sel[i]) or (j > 0 and pos[i][j] == pos[i][j-1]):
                            continue
                            
                        pos[i][j] = int(np.random.randint(low=0, high=len(bit), size=1)[0])
                        while sel[i][bit[pos[i][j]]] == 0:
                            pos[i][j] = int(np.random.randint(low=0, high=len(bit), size=1)[0])
                        sel[i][bit[pos[i][j]]] = round(sel[i][bit[pos[i][j]]] - round(random.uniform(1.00, 20.00), 2), 2)
                    else:
                        sel[i][pos[i][j]] = round(sel[i][pos[i][j]] - round(random.uniform(1.00, 20.00), 2), 2)
                else:
                    print(f"random 0-1 > 0.5 (pm) chromosome ที่ {i} กลายพันธุ์ ; +")
                    sel[i][pos[i][j]] = round((sel[i][pos[i][j]] + round(random.uniform(1.00, 20.00), 2)) % cir, 2)

    # Keep the best parents data
    min_cost_pos = cost.index(min(cost))
    bestg.append(exam[min_cost_pos])
    bestc.append(cost[min_cost_pos])

    def find_consecutive_repeats(bestg, bestc):
        counter = 0
        previous = None
        for k, current in enumerate(bestc):
            if current == previous:
                counter += 1
                if counter == 300:
                    return bestg[k - 299], bestc[k - 299]
            else:
                counter = 1
            previous = current
        return None, None

    last_bestg, last_bestc = find_consecutive_repeats(bestg, bestc)

    if last_bestg is not None:
        time.sleep(2)

        print(f"\nlast bestg :  {last_bestg}")
        print(f"\nlast bestc :  {last_bestc}")

        time.sleep(2)

        obj = 'Gen'
        noo = 10 
        par = ['GenID', 'BusNum', 'GenMW']
        val = []
        cost.append(0)

        for j in range(gene):
            for k in [last_bestg[j]]:
                val.extend([str(gen[0][j]), int(gen[1][j]), k])
                
        check_error(simauto.ChangeParametersMultipleElementFlatInput(obj, par, noo, val), f'Create or Update {obj} Data')

        run_nr()

        print(f"\nGenMW of Bus 1,2,7,15,16,18,21,22,23 = {[last_bestg[idx] for idx in [0, 1, 2, 4, 5, 6, 7, 8, 9]]}")
        
        def play_notification_sound():
            duration = 3.0
            frequency = 440
            amplitude = 1
            
            # Generate tone signal
            t = np.linspace(0, duration, int(duration * 44100), False)
            signal = amplitude * np.sin(2 * np.pi * frequency * t)
            
            # Play tone
            sd.play(signal, 44100)
            sd.wait()

        play_notification_sound()

        iterations = range(1, iteration + 1)
        plt.plot(iterations, bestc, marker='', color='green')
        plt.xlabel('Iterations')
        plt.ylabel('Investment Cost (USD)')
        plt.grid(True)
        plt.show()

        break

    print(f"\n{'-' * 150}")
    
print("\n:::::Complete Genetic Algorithm:::::") 

time.sleep(3600)