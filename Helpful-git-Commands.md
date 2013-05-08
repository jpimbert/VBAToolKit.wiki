# return to a version :
1. Clone the project to local directory if he don't exist , ou if you have a problem with git GUI.
2. ##  cd.." project directory"
3.  choose the 'sha' commit that you wanna to delete it .
4.  tape this command ## `git revert sha -n `
5.  +- the update will be maded on local repository.
6. push code to server ## `git push` 
7.  commit change ## `git comit -m 'the message without space' -a`

***
git useful commands 

* 1. `git status` to get change maded
* 2. `git add *`  add change to index
* 3. `git commit -m 'message without space' -a` commit change
* 4. `git push` publish the new version


***
remove commit

* 1. `git reset --hard HEAD~1`
* 2. `git push -f`
