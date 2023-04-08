import os
import mecano_graph
import sqlite3



def annual_view(con, cur):
    """
    Create an annual view for everyone
    :option con: SQLite3 connection
    :option cur: SQLite3 cursor
    """
    if not os.path.exists('vue_annuelle'): os.mkdir('vue_annuelle')
    # Retrieve every group name
    cur.execute('SELECT group_name FROM CLP')
    groups = cur.fetchall()
    for group in groups:
        full_name = group[0]
        name = full_name.split('-')[-1]
        directory = os.path.join('vue_annuelle', name)
        if not os.path.exists(directory): os.mkdir(directory)
        # Retrieve all users
        cur.execute(f"""SELECT Mecano.u_name,  Mecano.group_name_id FROM Mecano
    JOIN CLP ON CLP.id = Mecano.clp_id WHERE CLP.group_name='{full_name}'
    """)
        users = cur.fetchall()
        # Create a file for each user
        for mecano in users:
            if mecano[1]:
                mecano_graph.to_excel(mecano[0], directory, con, False)


if __name__ == '__main__':
    con = sqlite3.connect('zeitManagement.db')
    cur = con.cursor()
    annual_view(con, cur)
    con.close()
